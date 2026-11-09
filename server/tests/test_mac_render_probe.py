from __future__ import annotations

import os
from pathlib import Path
import shutil
import subprocess

import pytest

ROOT = Path(__file__).resolve().parents[2]
SCRIPT = ROOT / "packaging/mac/render-probe/render-probe.sh"
ORIGINAL = (b'<!doctype html>\r\n<html><head><title>Excel Bro for WPS</title>'
            b'<link rel="stylesheet" href="/assets/original.css"></head>\r\n'
            b'<body><div id="root"></div><script src="/assets/app.js"></script></body></html>')


def _bash() -> str:
    if os.name == "nt":
        git = shutil.which("git")
        candidate = Path(git).parents[1] / "bin/bash.exe" if git else None
        if candidate and candidate.is_file():
            return str(candidate)
    else:
        candidate = shutil.which("bash")
        if candidate:
            return candidate
    pytest.skip("Bash unavailable")


def _shell_path(path: Path) -> str:
    value = path.resolve().as_posix()
    return f"/{value[0].lower()}{value[2:]}" if os.name == "nt" else value


def _run(mode: str, folder: Path) -> subprocess.CompletedProcess[str]:
    return subprocess.run([_bash(), "--noprofile", "--norc", _shell_path(SCRIPT), mode,
                           _shell_path(folder)], capture_output=True, text=True,
                          encoding="utf-8", timeout=20)


@pytest.fixture
def frontend(tmp_path: Path) -> Path:
    folder = tmp_path / "wps-frontend"
    folder.mkdir()
    (folder / "index.html").write_bytes(ORIGINAL)
    assets = folder / "assets"
    assets.mkdir()
    (assets / "app.js").write_bytes(b"original application, not a probe")
    (assets / "original.css").write_bytes(b"original stylesheet")
    return folder


def test_apply_restore_is_byte_exact_and_never_changes_application(frontend: Path) -> None:
    before_assets = {p.name: p.read_bytes() for p in (frontend / "assets").iterdir()}
    status = _run("status", frontend)
    assert status.returncode == 0, status.stderr
    assert (frontend / "index.html").read_bytes() == ORIGINAL
    assert not (frontend / ".render-probe-20261106").exists()
    applied = _run("apply", frontend)
    assert applied.returncode == 0, applied.stderr
    entry = (frontend / "index.html").read_text(encoding="utf-8")
    assert entry.count('data-excel-bro-render-probe="20261106"') == 1
    assert '<script src="/assets/app.js"></script>' in entry
    assert '/assets/original.css' in entry
    assert (frontend / ".render-probe-20261106/index.html").read_bytes() == ORIGINAL
    assert {p.name: p.read_bytes() for p in (frontend / "assets").iterdir()} == before_assets
    second = _run("apply", frontend)
    assert second.returncode != 0
    restored = _run("restore", frontend)
    assert restored.returncode == 0, restored.stderr
    assert (frontend / "index.html").read_bytes() == ORIGINAL
    assert _run("restore", frontend).returncode == 0
    # A read-only desktop runtime can load files patched by an administrator.
    if os.name != "nt":
        assert (frontend / "excel-bro-render-probe-20261106.css").stat().st_mode & 0o044 == 0o044


def test_restore_refuses_to_overwrite_a_later_upgrade(frontend: Path) -> None:
    assert _run("apply", frontend).returncode == 0
    upgraded = ORIGINAL + b"<!-- later upgrade -->"
    (frontend / "index.html").write_bytes(upgraded)
    result = _run("restore", frontend)
    assert result.returncode != 0
    assert (frontend / "index.html").read_bytes() == upgraded


def test_restore_refuses_a_tampered_backup(frontend: Path) -> None:
    assert _run("apply", frontend).returncode == 0
    patched = (frontend / "index.html").read_bytes()
    (frontend / ".render-probe-20261106/index.html").write_bytes(b"tampered")
    assert _run("restore", frontend).returncode != 0
    assert (frontend / "index.html").read_bytes() == patched


@pytest.mark.parametrize("invalid", ["excel-frontend", "invalid-entry", "existing-css"])
def test_unknown_or_existing_files_are_never_overwritten(tmp_path: Path, invalid: str) -> None:
    folder = tmp_path / ("frontend" if invalid == "excel-frontend" else "wps-frontend")
    folder.mkdir()
    original = ORIGINAL if invalid != "invalid-entry" else b"unrelated HTML"
    (folder / "index.html").write_bytes(original)
    if invalid == "existing-css":
        (folder / "excel-bro-render-probe-20261106.css").write_bytes(b"not ours")
    before = {p.name: p.read_bytes() for p in folder.iterdir()}
    assert _run("apply", folder).returncode != 0
    assert {p.name: p.read_bytes() for p in folder.iterdir()} == before
