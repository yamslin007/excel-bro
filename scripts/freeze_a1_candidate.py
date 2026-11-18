"""Snapshot acceptance source bytes, Git differences and log hashes without changing Git.

Not a release/package builder. Scope excludes local SDK checkouts, editor helpers,
credentials, generated outputs and runtime data. Review excluded paths in manifest.
Use --verify MANIFEST before native runs; do not silently create a new candidate.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import subprocess
import zipfile
from datetime import datetime, timezone
from pathlib import Path

ROOTS = {"apps", "packages", "server", "config", "scripts", "docs", "packaging", "native", ".github"}
ROOT_FILES = {"AGENTS.md", "README.md", "package.json", "package-lock.json", ".gitignore",
              ".gitattributes", ".eslintrc.cjs", "pyproject.toml", "requirements.txt",
              "tsconfig.json", "eslint.config.js", ".eslintrc.json"}
SKIP_PARTS = {"node_modules", "dist", "__pycache__", ".venv", ".pytest_cache", ".pytest_tmp"}


def business(path: str) -> bool:
    p = Path(path)
    if not p.parts or (p.parts[0] not in ROOTS and path not in ROOT_FILES):
        return False
    return p.parts[:2] != ("server", "data") and not any(part in SKIP_PARTS or part.startswith((".tmp", ".pytest-tmp")) for part in p.parts) and not (
        (p.name.startswith(".env") and p.name != ".env.example") or p.name == "model-connections.json" or p.suffix.lower() in {".log", ".pyc", ".key", ".pem", ".sqlite3", ".db"})


def git(root: Path, *args: str) -> bytes:
    return subprocess.check_output(["git", "-c", "core.quotePath=false", *args], cwd=root)


def inventory(root: Path) -> tuple[list[dict], list[str]]:
    tracked = {p for p in git(root, "ls-files", "-z").decode("utf-8").split("\0") if p}
    untracked = {p for p in git(root, "ls-files", "--others", "--exclude-standard", "-z").decode("utf-8").split("\0") if p}
    entries = []
    for name in sorted(tracked | untracked):
        if not business(name):
            continue
        path = root / name
        if path.is_symlink():
            raise ValueError(f"Refusing source symlink: {name}")
        blob = path.read_bytes() if path.is_file() else None
        entries.append({"path": name, "tracked": name in tracked, "bytes": len(blob) if blob is not None else None,
                        "sha256": hashlib.sha256(blob).hexdigest() if blob is not None else None})
    return entries, sorted(p for p in tracked | untracked if not business(p))


def digest(entries: list[dict]) -> str:
    return hashlib.sha256(json.dumps(entries, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode()).hexdigest()


def verify(root: Path, manifest: Path) -> None:
    saved = json.loads(manifest.read_text(encoding="utf-8"))
    for name, expected in saved["artifacts"].items():
        if hashlib.sha256((manifest.parent / name).read_bytes()).hexdigest() != expected:
            raise ValueError("Candidate artifact changed: " + name)
    entries, _ = inventory(root)
    if git(root, "rev-parse", "HEAD").decode().strip() != saved["head"] or digest(entries) != saved["treeSha256"]:
        old = {e["path"]: e for e in saved["files"]}
        new = {e["path"]: e for e in entries}
        changed = sorted(p for p in old.keys() | new.keys() if old.get(p) != new.get(p))
        raise ValueError("Candidate changed (HEAD or source bytes): " + ", ".join(changed))


def freeze(root: Path, directory: Path, logs: list[Path]) -> dict:
    directory.mkdir(parents=True, exist_ok=False)
    head = git(root, "rev-parse", "HEAD").decode().strip()
    entries, excluded = inventory(root)
    # Pass only changed tracked paths, avoiding Windows' command-line size limit
    # when the repository contains thousands of unchanged business files.
    changed = git(root, "diff", "--name-only", "-z", "HEAD").decode("utf-8").split("\0")
    paths = [p for p in changed if p and business(p)]
    patch = b"".join(git(root, "diff", "--binary", "HEAD", "--", *paths[start:start + 40])
                     for start in range(0, len(paths), 40))
    (directory / "tracked.patch").write_bytes(patch)
    with zipfile.ZipFile(directory / "source.zip", "w", zipfile.ZIP_DEFLATED) as archive:
        for entry in entries:
            if entry["sha256"] is not None:
                archive.write(root / entry["path"], entry["path"])
    # A concurrent source edit must not produce a misleading pinned archive.
    after, _ = inventory(root)
    if entries != after or git(root, "rev-parse", "HEAD").decode().strip() != head:
        raise ValueError("Source changed during snapshot; partial output retained, use a new directory")
    with zipfile.ZipFile(directory / "source.zip") as archive:
        for entry in entries:
            if entry["sha256"] is not None and hashlib.sha256(archive.read(entry["path"])).hexdigest() != entry["sha256"]:
                raise ValueError("Archive bytes disagree with source: " + entry["path"])
    evidence = []
    for path in logs:
        data = path.read_bytes()
        evidence.append({"path": str(path), "sha256": hashlib.sha256(data).hexdigest(), "bytes": len(data),
                         "mtimeUtc": datetime.fromtimestamp(path.stat().st_mtime, timezone.utc).isoformat()})
    manifest = {"version": 1, "createdUtc": datetime.now(timezone.utc).isoformat(), "head": head,
                "branch": git(root, "branch", "--show-current").decode().strip(),
                "treeSha256": digest(entries), "files": entries,
                "dirtyBusinessPaths": git(root, "diff", "--name-only", "HEAD").decode().splitlines(),
                "excludedLocalPaths": excluded, "evidenceLogs": evidence,
                "artifacts": {name: hashlib.sha256((directory / name).read_bytes()).hexdigest()
                              for name in ("tracked.patch", "source.zip")}}
    (directory / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return manifest


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--out", type=Path)
    group.add_argument("--verify", type=Path)
    parser.add_argument("--log", type=Path, action="append", default=[])
    args = parser.parse_args()
    if args.verify:
        verify(args.root, args.verify)
        print("Candidate source and HEAD match.")
    else:
        result = freeze(args.root, args.out, args.log)
        print(json.dumps({k: result[k] for k in ("head", "branch", "treeSha256")}, ensure_ascii=False))
