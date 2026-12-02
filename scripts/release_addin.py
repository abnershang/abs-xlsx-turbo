#!/usr/bin/env python3
"""Build, rehearse, or publish the native add-in for an exact Git commit."""

import argparse
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory


ROOT = Path(__file__).resolve().parents[1]
BUILD_INPUTS = ("scripts/release_addin.py", "scripts/build_xlam.py", "scripts/verify_vba.py", "native")
VERSION = re.compile(r"[1-9][0-9]{3}\.(?:[1-9]|1[0-2])\.(?:[1-9]|[12][0-9]|3[0-2])")
COMMIT = re.compile(r"[0-9a-f]{40}")
DIGEST = re.compile(r"[0-9a-f]{64}")
REPOSITORY = re.compile(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+")
RUN_ID = re.compile(r"[1-9][0-9]*")


class ReleaseError(RuntimeError):
    pass


def api(path, *, method="GET", data=None, optional=False, pages=False):
    command = ["gh", "api", "--method", method, path, "-H", "Accept: application/vnd.github+json"]
    if pages:
        command += ["--paginate", "--slurp"]
    if data is not None:
        command += ["--input", "-", "-H", "Content-Type: application/json"]
    result = subprocess.run(
        command, input=json.dumps(data) if data is not None else None,
        text=True, capture_output=True, cwd=ROOT, check=False,
    )
    if result.returncode:
        if optional and "(HTTP 404)" in result.stderr:
            return None
        status = re.search(r"\(HTTP \d+\)", result.stderr)
        detail = f" {status.group()}" if status else ""
        raise ReleaseError(f"GitHub {method} {path} failed{detail}. Inspect the run before retrying")
    return json.loads(result.stdout)


def release_notes(changelog, version):
    headings = list(re.finditer(r"^##[ \t]+([^\r\n]+?)[ \t]*$", changelog, flags=re.MULTILINE))
    dated = [match for match in headings if VERSION.fullmatch(match.group(1))]
    if not dated or dated[0].group(1) != version:
        raise ReleaseError(f"CHANGELOG.md must start its dated releases with {version}")
    if sum(match.group(1) == version for match in dated) != 1:
        raise ReleaseError(f"CHANGELOG.md must contain exactly one section for {version}")
    index = headings.index(dated[0])
    end = headings[index + 1].start() if index + 1 < len(headings) else len(changelog)
    notes = changelog[dated[0].end():end].strip()
    if not re.search(r"^[*-] +\S", notes, flags=re.MULTILINE):
        raise ReleaseError(f"CHANGELOG.md has no release notes for {version}")
    return notes


def git_show(commit, path):
    return subprocess.check_output(["git", "show", f"{commit}:{path}"], cwd=ROOT)


def require_checkout(commit):
    head = subprocess.check_output(["git", "rev-parse", "HEAD"], cwd=ROOT, text=True).strip()
    if head != commit:
        raise ReleaseError("The checkout must match the exact requested commit")
    status = subprocess.check_output(
        ["git", "status", "--porcelain=v1", "--untracked-files=all", "--", *BUILD_INPUTS],
        cwd=ROOT, text=True,
    ).strip()
    if status:
        raise ReleaseError(f"Use committed native release inputs. Git reports:\n{status}")


def prepare(version, commit, scratch):
    if not VERSION.fullmatch(version):
        raise ReleaseError("Expected a stable YYYY.M.PATCH version without v or zero-padding")
    if not COMMIT.fullmatch(commit):
        raise ReleaseError("Expected a full lowercase 40-character commit SHA")
    require_checkout(commit)

    notes = release_notes(git_show(commit, "CHANGELOG.md").decode("utf-8"), version)
    asset = scratch / f"abs-xlsx-turbo-{version}.xlam"
    builder = [sys.executable, str(ROOT / "scripts" / "build_xlam.py")]
    build = subprocess.run(
        [*builder, "--output", str(asset)], capture_output=True, text=True, cwd=ROOT, check=False,
    )
    if build.returncode:
        raise ReleaseError(f"The native add-in build failed. {build.stderr.strip() or build.stdout.strip()}")
    if not asset.is_file():
        raise ReleaseError(f"The native add-in build did not produce {asset.name}")
    validation = subprocess.run([
        *builder, "--template", str(asset), "--check",
    ], capture_output=True, text=True, cwd=ROOT, check=False)
    if validation.returncode:
        detail = validation.stderr.strip() or validation.stdout.strip()
        raise ReleaseError(f"{asset.name} failed the native package check. {detail}")
    require_checkout(commit)
    contents = asset.read_bytes()
    evidence = {
        "version": version,
        "commit": commit,
        "tag": "v" + version,
        "asset": asset.name,
        "size": len(contents),
        "sha256": sha256(contents).hexdigest(),
    }
    return evidence, notes, asset


def tag_commit(prefix, tag):
    ref = api(f"{prefix}/git/ref/tags/{tag}", optional=True)
    if ref is None:
        return None
    obj = ref["object"]
    for _ in range(8):
        if obj["type"] == "commit":
            return obj["sha"]
        if obj["type"] != "tag":
            break
        obj = api(f"{prefix}/git/tags/{obj['sha']}")["object"]
    raise ReleaseError(f"Tag {tag} does not resolve to a commit")


def latest_validation(prefix, commit):
    repository = api(prefix)
    if repository["default_branch"] != "main":
        raise ReleaseError("This release workflow expects main to be the default branch")
    if api(f"{prefix}/git/ref/heads/main")["object"]["sha"] != commit:
        raise ReleaseError("The requested commit must still be the current main SHA")
    workflows = api(
        f"{prefix}/actions/workflows/validate.yml/runs"
        f"?head_sha={commit}&event=push&branch=main&per_page=100"
    )["workflow_runs"]
    matches = [
        item for item in workflows
        if item["head_sha"] == commit and item["event"] == "push" and item["head_branch"] == "main"
    ]
    if not matches:
        raise ReleaseError("There is no main push validation for the requested commit")
    latest = max(matches, key=lambda item: (item["run_number"], item.get("run_attempt", 1)))
    if latest["status"] != "completed" or latest["conclusion"] != "success":
        raise ReleaseError("The latest main push validation for the requested commit has not succeeded")
    return latest["html_url"]


def expected_draft(evidence, notes, validation_url, run_id):
    body = (
        f"{notes}\n\n### Release verification\n\n"
        f"- Release commit `{evidence['commit']}`\n"
        f"- [Passing main validation]({validation_url})\n"
        f"- `{evidence['asset']}` SHA-256 `{evidence['sha256']}`\n"
    )
    if run_id:
        body += f"\n<!-- abs-xlsx-turbo-release-run: {run_id} -->\n"
    return {
        "tag_name": evidence["tag"],
        "target_commitish": evidence["commit"],
        "name": Path(evidence["asset"]).stem,
        "body": body,
        "draft": True,
        "prerelease": False,
        "generate_release_notes": False,
    }


def assert_release_metadata(actual, expected):
    fields = ("tag_name", "name", "body", "draft", "prerelease")
    if any(actual.get(field) != expected[field] for field in fields):
        raise ReleaseError("Release metadata differs from this workflow run. Existing release preserved")


def verified_asset(prefix, release_id, evidence, *, required=False):
    name = evidence["asset"]
    pages = api(f"{prefix}/releases/{release_id}/assets?per_page=100", pages=True)
    assets = [asset for page in pages for asset in page]
    if not assets and not required:
        return None
    if (len(assets) == 1 and assets[0].get("name") == name and
            assets[0].get("state") == "starter" and assets[0].get("size") == 0):
        raise ReleaseError(
            f"An incomplete 0-byte {name} upload was preserved. Inspect the draft, "
            f"remove only that incomplete {name} upload, then rerun the same workflow run"
        )
    if (len(assets) != 1 or assets[0].get("name") != name or
            assets[0].get("state") != "uploaded" or assets[0].get("size") != evidence["size"] or
            assets[0].get("digest") != "sha256:" + evidence["sha256"]):
        raise ReleaseError(f"The release asset does not match the verified {name}. Existing files preserved")
    return assets[0]


def check(repo, evidence, notes, run_id):
    if not REPOSITORY.fullmatch(repo) or any(part in {".", ".."} for part in repo.split("/")):
        raise ReleaseError("Expected a GitHub owner/repository")
    if run_id and not RUN_ID.fullmatch(run_id):
        raise ReleaseError("Expected a positive GitHub workflow run ID")
    prefix = "repos/" + repo
    commit, tag = evidence["commit"], evidence["tag"]
    validation_url = latest_validation(prefix, commit)
    expected = expected_draft(evidence, notes, validation_url, run_id)
    existing_tag = tag_commit(prefix, tag)
    if existing_tag and existing_tag != commit:
        raise ReleaseError(f"Tag {tag} already points at another commit")
    pages = api(f"{prefix}/releases?per_page=100", pages=True)
    releases = [release for page in pages for release in page]
    current = tuple(map(int, evidence["version"].split(".")))
    draft_id = None
    for release in releases:
        other_tag = release["tag_name"]
        if other_tag == tag:
            if not release["draft"]:
                raise ReleaseError(f"Release {tag} is already published")
            if draft_id or not run_id or existing_tag != commit:
                raise ReleaseError(f"An existing draft for {tag} cannot be resumed by this run")
            assert_release_metadata(release, expected)
            draft_id = release["id"]
            verified_asset(prefix, draft_id, evidence)
        elif not release["draft"] and not release["prerelease"] and other_tag.startswith("v"):
            other_version = other_tag[1:]
            if VERSION.fullmatch(other_version) and tuple(map(int, other_version.split("."))) >= current:
                raise ReleaseError(f"{tag} must be newer than published stable release {other_tag}")
    return {
        "validation_url": validation_url, "tag_present": existing_tag == commit,
        "draft_id": draft_id, "metadata": expected,
    }


def upload_asset(repo, tag, asset):
    subprocess.run(
        ["gh", "release", "upload", "--repo", repo, tag, str(asset)],
        cwd=ROOT, stdout=sys.stderr, check=True,
    )


def publish(repo, evidence, notes, asset, run_id, expected_sha):
    if not run_id or not RUN_ID.fullmatch(run_id):
        raise ReleaseError("Publication requires an owning GitHub workflow run ID")
    if not DIGEST.fullmatch(expected_sha) or evidence["sha256"] != expected_sha:
        raise ReleaseError("The rebuilt add-in bytes differ from the read-only rehearsal")
    gate = check(repo, evidence, notes, run_id)
    prefix = "repos/" + repo
    commit, tag = evidence["commit"], evidence["tag"]
    if not gate["tag_present"]:
        api(f"{prefix}/git/refs", method="POST", data={"ref": f"refs/tags/{tag}", "sha": commit})
    if tag_commit(prefix, tag) != commit:
        raise ReleaseError("The release tag did not resolve to the requested commit")

    metadata = gate["metadata"]
    release_id = gate["draft_id"]
    if release_id is None:
        release_id = api(f"{prefix}/releases", method="POST", data=metadata)["id"]
    release_path = f"{prefix}/releases/{release_id}"
    draft = api(release_path)
    assert_release_metadata(draft, metadata)
    if verified_asset(prefix, release_id, evidence) is None:
        try:
            upload_asset(repo, tag, asset)
        except subprocess.CalledProcessError as error:
            # An upload can succeed, fail cleanly, or leave a partial asset.
            if verified_asset(prefix, release_id, evidence) is None:
                raise ReleaseError(
                    f"Upload of {evidence['asset']} failed and the draft has no asset. Rerun the same workflow run"
                ) from error

    # Reapply remote gates after upload, before the only publish mutation.
    final_gate = check(repo, evidence, notes, run_id)
    if final_gate["draft_id"] != release_id:
        raise ReleaseError("The draft changed during preparation. Inspect the remote state before retrying")
    verified_asset(prefix, release_id, evidence, required=True)
    try:
        api(release_path, method="PATCH", data={"draft": False, "make_latest": "true"})
    except ReleaseError:
        # The server may have published the release before the response was lost.
        published = api(release_path)
        if published.get("draft") is not False:
            raise
    else:
        published = api(release_path)
    assert_release_metadata(published, {**metadata, "draft": False})
    verified_asset(prefix, release_id, evidence, required=True)
    if tag_commit(prefix, tag) != commit:
        raise ReleaseError("The published tag failed readback. Inspect the release before retrying")
    return {**evidence, "url": published["html_url"], "validation_url": final_gate["validation_url"]}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode", nargs="?", default="rehearse", choices=("package", "rehearse", "publish"))
    parser.add_argument("--repository", default=os.getenv("GITHUB_REPOSITORY"))
    parser.add_argument("--version", required=True)
    parser.add_argument("--commit", required=True)
    parser.add_argument("--sha256", default="")
    args = parser.parse_args()
    if args.mode != "package" and not args.repository:
        parser.error("--repository is required when GITHUB_REPOSITORY is unset")
    run_id = os.getenv("GITHUB_RUN_ID")
    with TemporaryDirectory(prefix="abs-release-") as temp:
        evidence, notes, asset = prepare(args.version, args.commit, Path(temp))
        if args.mode == "rehearse":
            gate = check(args.repository, evidence, notes, run_id)
            evidence.update(
                validation_url=gate["validation_url"], tag_present=gate["tag_present"], draft_id=gate["draft_id"],
            )
        if args.mode == "publish":
            evidence = publish(args.repository, evidence, notes, asset, run_id, args.sha256)
    print(json.dumps(evidence, indent=2))
    if args.mode == "rehearse" and os.getenv("GITHUB_OUTPUT"):
        with open(os.environ["GITHUB_OUTPUT"], "a", encoding="utf-8") as output:
            output.write(f"sha256={evidence['sha256']}\n")
    if args.mode != "package" and os.getenv("GITHUB_STEP_SUMMARY"):
        summary = f"Published {evidence['url']}" if args.mode == "publish" else "Read-only release rehearsal passed."
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as output:
            output.write(
                f"{summary}\n\n- Tag `{evidence['tag']}`\n- Commit `{evidence['commit']}`\n"
                f"- [Passing main validation]({evidence['validation_url']})\n"
                f"- `{evidence['asset']}` SHA-256 `{evidence['sha256']}`\n"
            )
            if args.mode == "rehearse":
                output.write("\nThe publish job checks draft ownership with its write-scoped token.\n")


if __name__ == "__main__":
    try:
        main()
    except (ReleaseError, OSError, ValueError, KeyError, subprocess.CalledProcessError) as error:
        print(f"Release stopped: {error}", file=sys.stderr)
        sys.exit(1)
