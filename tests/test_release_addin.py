from hashlib import sha256
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import call, patch

from scripts import release_addin as release


REPO = "example/abs-xlsx-turbo"
PREFIX = "repos/" + REPO
VERSION = "2026.12.8"
ASSET = "abs-xlsx-turbo-2026.12.8.xlam"
COMMIT = "a" * 40
DIGEST = "b" * 64
RUN_ID = "42"
NOTES = "- Ship the native add-in."
CHECK_URL = "https://github.com/example/abs-xlsx-turbo/actions/runs/1"
RELEASE_PATH = PREFIX + "/releases/7"
EVIDENCE = {
    "version": VERSION,
    "commit": COMMIT,
    "tag": "v" + VERSION,
    "asset": ASSET,
    "size": 119482,
    "sha256": DIGEST,
}


class FakeGitHub:
    def __init__(self):
        self.head = COMMIT
        self.validation = "success"
        self.tag = None
        self.draft = None
        self.assets = []
        self.writes = []
        self.upload_digest = DIGEST

    def api(self, path, *, method="GET", data=None, optional=False, pages=False):
        if method != "GET":
            self.writes.append((method, path))

        if path == PREFIX:
            return {"default_branch": "main", "html_url": "https://github.com/" + REPO}
        if path == PREFIX + "/git/ref/heads/main":
            return {"object": {"sha": self.head}}
        if path.startswith(PREFIX + "/actions/workflows/validate.yml/runs?"):
            return {"workflow_runs": [
                {
                    "run_number": 1, "head_sha": COMMIT, "head_branch": "main",
                    "event": "push", "status": "completed", "conclusion": "success",
                    "html_url": CHECK_URL,
                },
                {
                    "run_number": 1, "run_attempt": 2, "head_sha": COMMIT, "head_branch": "main",
                    "event": "push", "status": "completed", "conclusion": self.validation,
                    "html_url": CHECK_URL,
                },
            ]}
        if path == PREFIX + "/git/ref/tags/" + EVIDENCE["tag"]:
            return {"object": {"type": "commit", "sha": self.tag}} if self.tag else None
        if path == PREFIX + "/git/refs":
            if method != "POST" or self.tag:
                raise AssertionError("Attempted to overwrite an existing tag")
            self.tag = data["sha"]
            return {"object": {"type": "commit", "sha": self.tag}}
        if path == PREFIX + "/releases?per_page=100":
            return [[self.draft.copy()] if self.draft else []]
        if path == PREFIX + "/releases":
            if method != "POST" or self.draft:
                raise AssertionError("Attempted to overwrite an existing release")
            self.draft = {
                **data, "id": 7,
                "html_url": "https://github.com/" + REPO + "/releases/tag/" + data["tag_name"],
            }
            return self.draft.copy()
        if path == RELEASE_PATH + "/assets?per_page=100":
            return [self.assets.copy()]
        if path == RELEASE_PATH:
            if method == "PATCH":
                self.draft.update(data)
            return self.draft.copy()
        raise AssertionError(f"Unexpected {method} {path}")

    def upload(self, repo, tag, asset):
        self.writes.append(("UPLOAD", tag))
        if repo != REPO or tag != self.draft["tag_name"] or asset.name != ASSET or self.assets:
            raise AssertionError("Attempted to upload an invalid or duplicate asset")
        self.assets.append({
            "name": ASSET, "state": "uploaded", "size": EVIDENCE["size"],
            "digest": "sha256:" + self.upload_digest,
        })


class ReleaseTests(unittest.TestCase):
    def setUp(self):
        self.github = FakeGitHub()
        api = patch.object(release, "api", self.github.api)
        api.start()
        self.addCleanup(api.stop)
        upload = patch.object(release, "upload_asset", self.github.upload)
        upload.start()
        self.addCleanup(upload.stop)

    def check(self, run_id=RUN_ID):
        return release.check(REPO, EVIDENCE, NOTES, run_id)

    def publish(self):
        return release.publish(REPO, EVIDENCE, NOTES, Path(ASSET), RUN_ID, DIGEST)

    def test_prepare_builds_and_checks_the_versioned_candidate(self):
        native = b"candidate emitted by the native builder"
        changelog = f"# Changelog\n\n## {VERSION}\n\n{NOTES}\n".encode()

        def native_builder(command, **options):
            if command[2] == "--output":
                Path(command[3]).write_bytes(native)
            else:
                self.assertEqual(Path(command[3]).read_bytes(), native)
            return subprocess.CompletedProcess(command, 0, stdout="", stderr="")

        with (TemporaryDirectory() as folder,
              patch.object(release.subprocess, "check_output", side_effect=[COMMIT + "\n", "", COMMIT + "\n", ""]) as git,
              patch.object(release.subprocess, "run", side_effect=native_builder) as builder,
              patch.object(release, "git_show", return_value=changelog) as show):
            evidence, notes, asset = release.prepare(VERSION, COMMIT, Path(folder))
            self.assertEqual(asset, Path(folder) / ASSET)
            self.assertEqual(asset.read_bytes(), native)
            self.assertEqual(evidence["asset"], ASSET)
            self.assertEqual(evidence["size"], len(native))
            self.assertEqual(evidence["sha256"], sha256(native).hexdigest())
            self.assertEqual(notes, NOTES)
            show.assert_called_once_with(COMMIT, "CHANGELOG.md")
            command = [sys.executable, str(release.ROOT / "scripts" / "build_xlam.py")]
            kwargs = {"capture_output": True, "text": True, "cwd": release.ROOT, "check": False}
            self.assertEqual(builder.call_args_list, [
                call([*command, "--output", str(asset)], **kwargs),
                call([*command, "--template", str(asset), "--check"], **kwargs),
            ])
            self.assertEqual(git.call_args_list, [
                call(["git", "rev-parse", "HEAD"], cwd=release.ROOT, text=True),
                call(["git", "status", "--porcelain=v1", "--untracked-files=all", "--", *release.BUILD_INPUTS],
                     cwd=release.ROOT, text=True),
            ] * 2)

    def test_prepare_rejects_dirty_release_inputs_before_the_builder_runs(self):
        with (TemporaryDirectory() as folder,
              patch.object(release.subprocess, "check_output", side_effect=[
                  COMMIT + "\n", " M native/template.json\n",
              ]),
              patch.object(release.subprocess, "run") as builder):
            with self.assertRaisesRegex(release.ReleaseError, r"native/template\.json"):
                release.prepare(VERSION, COMMIT, Path(folder))
            builder.assert_not_called()

    def test_prepare_stops_when_the_native_builder_fails(self):
        changelog = f"## {VERSION}\n{NOTES}\n".encode()
        failed = subprocess.CompletedProcess([], 1, stdout="", stderr="Template SHA-256 does not match")
        with (TemporaryDirectory() as folder,
              patch.object(release.subprocess, "check_output", side_effect=[COMMIT + "\n", ""]),
              patch.object(release, "git_show", return_value=changelog),
              patch.object(release.subprocess, "run", return_value=failed) as builder):
            with self.assertRaisesRegex(release.ReleaseError, "native add-in build failed.*Template SHA-256"):
                release.prepare(VERSION, COMMIT, Path(folder))
            self.assertEqual(builder.call_count, 1)
            self.assertEqual(list(Path(folder).iterdir()), [])

    def test_prepare_stops_when_the_generated_candidate_fails_validation(self):
        changelog = f"## {VERSION}\n{NOTES}\n".encode()

        def native_builder(command, **options):
            if "--output" in command:
                Path(command[-1]).write_bytes(b"generated but invalid")
                return subprocess.CompletedProcess(command, 0, stdout="", stderr="")
            return subprocess.CompletedProcess(command, 1, stdout="", stderr="Missing native VBA project")

        with (TemporaryDirectory() as folder,
              patch.object(release.subprocess, "check_output", side_effect=[COMMIT + "\n", ""]),
              patch.object(release, "git_show", return_value=changelog),
              patch.object(release.subprocess, "run", side_effect=native_builder)):
            with self.assertRaisesRegex(release.ReleaseError, "failed the native package check.*Missing native VBA"):
                release.prepare(VERSION, COMMIT, Path(folder))
            self.assertEqual(self.github.writes, [])

    def test_reads_only_during_rehearsal_and_requires_latest_main_push_to_pass(self):
        self.assertEqual(self.check()["validation_url"], CHECK_URL)
        self.assertEqual(self.github.writes, [])
        self.github.validation = "failure"
        with self.assertRaisesRegex(release.ReleaseError, "latest main push validation"):
            self.check()
        self.github.validation = "success"
        self.github.head = "b" * 40
        with self.assertRaisesRegex(release.ReleaseError, "current main SHA"):
            self.check()
        self.assertEqual(self.github.writes, [])

    def test_publishes_the_digest_checked_asset_and_never_overwrites_published_release(self):
        evidence = self.publish()
        self.assertEqual(evidence["sha256"], DIGEST)
        self.assertEqual(self.github.draft["name"], "abs-xlsx-turbo-2026.12.8")
        self.assertIn(f"`{ASSET}` SHA-256", self.github.draft["body"])
        self.assertFalse(self.github.draft["draft"])
        self.assertEqual(self.github.writes, [
            ("POST", PREFIX + "/git/refs"),
            ("POST", PREFIX + "/releases"),
            ("UPLOAD", EVIDENCE["tag"]),
            ("PATCH", RELEASE_PATH),
        ])
        with self.assertRaisesRegex(release.ReleaseError, "already published"):
            self.publish()
        self.assertEqual(len(self.github.writes), 4)

    def test_wrong_uploaded_digest_preserves_draft_and_prevents_retry_overwrite(self):
        self.github.upload_digest = "c" * 64
        with self.assertRaisesRegex(release.ReleaseError, "does not match"):
            self.publish()
        self.assertTrue(self.github.draft["draft"])
        self.assertFalse(any(method == "PATCH" for method, path in self.github.writes))
        with self.assertRaisesRegex(release.ReleaseError, "does not match"):
            self.publish()
        self.assertEqual(len(self.github.writes), 3)

    def test_lost_publish_response_checks_the_same_release_without_republishing(self):
        def lose_response(path, **options):
            result = self.github.api(path, **options)
            if path == RELEASE_PATH and options.get("method") == "PATCH":
                raise release.ReleaseError("Response lost")
            return result

        with patch.object(release, "api", lose_response):
            self.assertEqual(self.publish()["sha256"], DIGEST)
        self.assertEqual(self.github.writes.count(("PATCH", RELEASE_PATH)), 1)

    def test_can_resume_a_matching_draft_and_asset_owned_by_the_same_run(self):
        metadata = self.check()["metadata"]
        self.github.tag = COMMIT
        self.github.api(PREFIX + "/releases", method="POST", data=metadata)
        self.github.upload(REPO, EVIDENCE["tag"], Path(ASSET))
        self.github.writes.clear()
        self.assertEqual(self.check()["draft_id"], 7)
        with self.assertRaisesRegex(release.ReleaseError, "metadata differs"):
            self.check("43")
        self.assertEqual(self.github.writes, [])
        self.publish()
        self.assertEqual(self.github.writes, [("PATCH", RELEASE_PATH)])

    def test_failed_upload_reports_incomplete_asset_without_deleting_it(self):
        def incomplete_upload(repo, tag, asset):
            self.github.assets.append({"name": ASSET, "state": "starter", "size": 0})
            raise subprocess.CalledProcessError(1, ["gh", "release", "upload"])

        with patch.object(release, "upload_asset", incomplete_upload):
            with self.assertRaisesRegex(release.ReleaseError, "remove only that incomplete " + re.escape(ASSET)):
                self.publish()
        self.assertTrue(self.github.draft["draft"])
        self.assertEqual(self.github.assets, [{"name": ASSET, "state": "starter", "size": 0}])
        self.assertEqual(self.github.writes, [
            ("POST", PREFIX + "/git/refs"),
            ("POST", PREFIX + "/releases"),
        ])

    def test_release_notes_use_only_the_latest_dated_section(self):
        notes = "# Changelog\n\n## Unreleased\n\n- Pending\n\n## 2026.12.8\n\n- Ship\n\n## 2026.12.7\n\n- Old\n"
        self.assertEqual(release.release_notes(notes, VERSION), "- Ship")
        with self.assertRaisesRegex(release.ReleaseError, "start its dated releases"):
            release.release_notes(notes, "2026.12.7")
        with self.assertRaisesRegex(release.ReleaseError, "exactly one"):
            release.release_notes(notes + "\n## 2026.12.8\n\n- Duplicate\n", VERSION)


if __name__ == "__main__":
    unittest.main()
