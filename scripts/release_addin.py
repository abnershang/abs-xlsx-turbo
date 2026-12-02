#!/usr/bin/env python3
"""Check and publish an abs_xlsx_turbo release.

Version numbers match abstack: YYYY.M.PATCH, no v prefix and no zero-padding.
The tag is vYYYY.M.PATCH. Release notes are the matching CHANGELOG.md section.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import zipfile


ROOT = Path(__file__).resolve().parents[1]
ADDIN = "abs_xlsx_turbo"
VERSION_RE = re.compile(r"[1-9][0-9]{3}\.(?:[1-9]|1[0-2])\.(?:[1-9]|[12][0-9]|3[0-2])")
NOTE_HEADINGS = ("Highlights", "Changes", "Fixes")


class ReleaseError(RuntimeError):
    pass


def api(path, *, method="GET", data=None, optional=False, pages=False):
    command = ["gh", "api", "--method", method, path]
    if pages:
        command += ["--paginate", "--slurp"]
    if data is not None:
        command += ["--input", "-"]
    result = subprocess.run(
        command,
        input=json.dumps(data) if data is not None else None,
        text=True,
        capture_output=True,
    )
    if result.returncode:
        if optional and "(HTTP 404)" in result.stderr:
            return None
        raise ReleaseError(f"GitHub {method} {path} failed; inspect the run before retrying")
    return json.loads(result.stdout)


def validate_version(version):
    if not VERSION_RE.fullmatch(version):
        raise ReleaseError(
            "Expected a regular stable YYYY.M.PATCH version without v "
            "(month 1-12, patch 1-32; no zero-padding)"
        )


def read_version(blob):
    try:
        manifest = json.loads(blob)
    except json.JSONDecodeError as exc:
        raise ReleaseError("version.json is not valid JSON") from exc
    if manifest.get("name") != ADDIN:
        raise ReleaseError(f"version.json name must be {ADDIN}")
    version = manifest.get("version")
    validate_version(version)
    return version


def release_notes_from(changelog, version):
    sections = re.split(r"^## ", changelog, flags=re.MULTILINE)[1:]
    matches = [section for section in sections if section.splitlines()[0].strip() == version]
    if len(matches) != 1:
        raise ReleaseError("CHANGELOG.md must contain exactly one section for the release version")
    notes = matches[0].partition("\n")[2].strip()
    headings = re.findall(r"^### (.+)$", notes, flags=re.MULTILINE)
    if (
        not headings
        or any(heading not in NOTE_HEADINGS for heading in headings)
        or headings != sorted(set(headings), key=NOTE_HEADINGS.index)
        or any(
            not re.search(r"^- \*\*.+?\*\*.+", section, flags=re.MULTILINE)
            for section in re.split(r"^### .+$", notes, flags=re.MULTILINE)[1:]
        )
    ):
        raise ReleaseError(
            "Release notes need nonempty Highlights, Changes or Fixes sections in that order"
        )
    return f"## {version}\n\n{notes}"


def show(commit, path):
    return subprocess.check_output(["git", "show", f"{commit}:{path}"], text=True)


def build_addin():
    subprocess.run([sys.executable, str(ROOT / "build_mac_xlam.py")], check=True, cwd=ROOT)


def validate_tree(root=ROOT):
    build_addin()
    version = read_version((root / "version.json").read_text(encoding="utf-8"))
    notes = release_notes_from((root / "CHANGELOG.md").read_text(encoding="utf-8"), version)
    archive = root / f"{ADDIN}.xlam"
    if not archive.is_file():
        raise ReleaseError(f"Missing {archive.name}")
    with zipfile.ZipFile(archive) as package:
        names = set(package.namelist())
        required = {"xl/vbaProject.bin", "customUI/customUI14.xml", "docProps/core.xml"}
        missing = required - names
        if missing:
            raise ReleaseError(f"{archive.name} is missing {', '.join(sorted(missing))}")
        if b"abs_xlsx_turbo" not in package.read("docProps/core.xml"):
            raise ReleaseError("Add-in title must be abs_xlsx_turbo")
    return {"version": version, "notes": notes, "archive": str(archive)}


def tag_commit(repo, tag):
    ref = api(f"repos/{repo}/git/ref/tags/{tag}", optional=True)
    if ref is None:
        return None
    obj = ref["object"]
    for _ in range(8):
        if obj["type"] == "commit":
            return obj["sha"]
        if obj["type"] != "tag":
            break
        obj = api(f"repos/{repo}/git/tags/{obj['sha']}")["object"]
    raise ReleaseError("Tag does not resolve to a commit")


def run_marker(run_id):
    return f"<!-- abs-xlsx-turbo-release-run: {run_id} -->"


def check(repo, version, commit, *, run_id=None):
    if not re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", repo):
        raise ReleaseError("Expected owner/repository")
    validate_version(version)
    if not re.fullmatch(r"[0-9a-f]{40}", commit):
        raise ReleaseError("Expected a full lowercase 40-character commit SHA")
    if run_id is not None and not re.fullmatch(r"[1-9][0-9]*", run_id):
        raise ReleaseError("Expected a positive GitHub workflow run ID")
    prefix = f"repos/{repo}"
    repository = api(prefix)
    if repository["default_branch"] != "main":
        raise ReleaseError("This workflow requires main as the default branch")
    if api(f"{prefix}/git/ref/heads/main")["object"]["sha"] != commit:
        raise ReleaseError("Target must be the current main commit; main may have advanced")
    if read_version(show(commit, "version.json")) != version:
        raise ReleaseError(f"version.json must declare the release version {version}")
    notes = release_notes_from(show(commit, "CHANGELOG.md"), version)
    runs = api(
        f"{prefix}/actions/workflows/validate.yml/runs"
        f"?head_sha={commit}&event=push&branch=main&per_page=100"
    )["workflow_runs"]
    matching = [
        run for run in runs
        if run["head_sha"] == commit and run["head_branch"] == "main" and run["event"] == "push"
    ]
    if not matching:
        raise ReleaseError("No main push validation for this exact commit")
    latest = max(matching, key=lambda run: (run["run_number"], run.get("run_attempt", 1)))
    if latest["status"] != "completed" or latest["conclusion"] != "success":
        raise ReleaseError("Latest validation for this commit has not succeeded")
    tag = f"v{version}"
    existing = tag_commit(repo, tag)
    if existing is not None and existing != commit:
        raise ReleaseError("Tag already points to a different commit")
    releases = [item for page in api(f"{prefix}/releases?per_page=100", pages=True) for item in page]
    matching_releases = [item for item in releases if item["tag_name"] == tag]
    draft_id = None
    if matching_releases:
        if len(matching_releases) != 1:
            raise ReleaseError("Multiple releases match the requested version")
        draft = matching_releases[0]
        if not draft["draft"]:
            raise ReleaseError("Release is already published")
        if (
            draft["prerelease"]
            or not run_id
            or existing != commit
            or run_marker(run_id) not in (draft.get("body") or "").splitlines()
        ):
            raise ReleaseError("Existing draft does not belong to this release workflow run")
        draft_id = draft["id"]
    current = tuple(map(int, version.split(".")))
    for release in releases:
        if release["draft"] or release["prerelease"]:
            continue
        match = re.fullmatch(rf"v({VERSION_RE.pattern})", release["tag_name"])
        if match and tuple(map(int, match[1].split("."))) >= current:
            raise ReleaseError("Version must exceed all published stable versions")
    return {
        "repository": repo,
        "version": version,
        "commit": commit,
        "tag": tag,
        "validation_url": latest["html_url"],
        "notes": notes,
        "draft_id": draft_id,
    }


def file_digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def publish(repo, version, commit, directory, *, run_id=None):
    evidence = check(repo, version, commit, run_id=run_id)
    archive = directory / f"{ADDIN}-{version}.xlam"
    receipt_path = directory / f"{ADDIN}-receipt.json"
    receipt = json.loads(receipt_path.read_text(encoding="utf-8"))
    digest = file_digest(archive)
    if receipt.get("sha256") != digest or receipt.get("version") != version or receipt.get("commit") != commit:
        raise ReleaseError("Build receipt does not match archive, version and commit")
    prefix = f"repos/{repo}"
    tag = evidence["tag"]
    release_id = evidence["draft_id"]
    if release_id is None and tag_commit(repo, tag) is None:
        api(f"{prefix}/git/refs", method="POST", data={"ref": f"refs/tags/{tag}", "sha": commit})
    if tag_commit(repo, tag) != commit:
        raise ReleaseError("Tag changed before draft preparation")
    body = (
        f"{evidence['notes']}\n\n### Release verification\n\n"
        f"- Release SHA: `{commit}`\n"
        f"- Package validation: {evidence['validation_url']}\n"
        f"- `{archive.name}` SHA-256: `{digest}`\n"
    )
    if run_id is not None:
        body += f"\n{run_marker(run_id)}\n"
    expected = {
        "tag_name": tag,
        "target_commitish": commit,
        "name": f"{ADDIN} {version}",
        "body": body,
        "draft": True,
        "prerelease": False,
        "generate_release_notes": False,
    }
    if release_id is None:
        release_id = api(f"{prefix}/releases", method="POST", data=expected)["id"]
    release_path = f"{prefix}/releases/{release_id}"
    draft = api(release_path)
    if any(draft.get(field) != expected[field] for field in (
        "tag_name", "name", "body", "draft", "prerelease"
    )):
        raise ReleaseError("Draft metadata does not match the verified release; draft retained")
    uploaded = {asset["name"] for asset in draft.get("assets") or []}
    if archive.name not in uploaded:
        subprocess.run(
            ["gh", "release", "upload", tag, str(archive), "--repo", repo],
            check=True,
            stdout=sys.stderr,
        )
    if tag_commit(repo, tag) != commit:
        raise ReleaseError("Tag changed before publication; draft retained")
    api(release_path, method="PATCH", data={"draft": False, "make_latest": "true"})
    published = api(release_path)
    if published["draft"] or published["prerelease"] or published["tag_name"] != tag:
        raise ReleaseError("Publication readback failed; inspect before retrying")
    return {"url": published["html_url"], "commit": commit, "archive": archive.name, "sha256": digest}


def prepare(version, commit, directory):
    validate_version(version)
    if not re.fullmatch(r"[0-9a-f]{40}", commit):
        raise ReleaseError("Expected a full lowercase 40-character commit SHA")
    build_addin()
    source = ROOT / f"{ADDIN}.xlam"
    if not source.is_file():
        raise ReleaseError(f"Build did not write {source.name}")
    directory.mkdir(parents=True, exist_ok=True)
    archive = directory / f"{ADDIN}-{version}.xlam"
    archive.write_bytes(source.read_bytes())
    receipt = {"version": version, "commit": commit, "sha256": file_digest(archive)}
    (directory / f"{ADDIN}-receipt.json").write_text(json.dumps(receipt, indent=2) + "\n", encoding="utf-8")
    return receipt


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("mode", choices=["validate", "check", "prepare", "publish"])
    parser.add_argument("--repository")
    parser.add_argument("--version")
    parser.add_argument("--commit")
    parser.add_argument("--directory", type=Path)
    args = parser.parse_args()
    run_id = os.getenv("GITHUB_RUN_ID")
    if args.mode == "validate":
        result = validate_tree()
    elif args.mode == "prepare":
        if not args.version or not args.commit or args.directory is None:
            parser.error("prepare requires --version, --commit and --directory")
        result = prepare(args.version, args.commit, args.directory)
    else:
        if not args.repository or not args.version or not args.commit:
            parser.error(f"{args.mode} requires --repository, --version and --commit")
        if args.mode == "check":
            result = check(args.repository, args.version, args.commit, run_id=run_id)
        else:
            if args.directory is None:
                parser.error("publish requires --directory")
            result = publish(
                args.repository, args.version, args.commit, args.directory, run_id=run_id
            )
    print(json.dumps(result, indent=2))
    if args.mode == "publish" and os.getenv("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as summary:
            summary.write(
                f"Released {result['url']}\n\nCommit: `{result['commit']}`\n\n"
                f"- `{result['archive']}` SHA-256: `{result['sha256']}`\n"
            )


if __name__ == "__main__":
    try:
        main()
    except (ReleaseError, subprocess.CalledProcessError, OSError, ValueError, KeyError) as exc:
        print(f"Release stopped: {exc}", file=sys.stderr)
        sys.exit(1)
