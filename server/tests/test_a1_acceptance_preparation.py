"""Offline preparation only: no application import, server or native workbook access."""
import subprocess
import zipfile

import pytest
from openpyxl import load_workbook

from scripts.freeze_a1_candidate import business, freeze, verify
from scripts.prepare_a1_acceptance import HOSTS, SCENARIOS, prepare


def test_pack_is_fresh_independent_and_native_pending(tmp_path):
    directory = tmp_path / "run"
    manifest = prepare(directory)
    assert len(manifest["files"]) == len(HOSTS) * len(SCENARIOS)
    assert manifest["nativeTestsExecuted"] is False
    for entry in manifest["files"]:
        assert entry["nativeStatus"] == "pending"
        assert entry["nativeWorksheetIdentities"] is None
        assert entry["observations"]["resumed"]["hostWriteCalls"] is None
    values = load_workbook(directory / "wps/R1-lost-receipt.xlsx")
    assert [values["汇总表"][f"B{i}"].value for i in (2, 3, 4)] == [-101, -202, -303]
    assert [values["综合票房"][f"B{i}"].value for i in (2, 3, 4)] == [111, 222, 333]
    formula = load_workbook(directory / "excel-windows/V2-refresh-discard.xlsx")
    assert [formula[f"结果{i}"]["B2"].value for i in (1, 2, 3)] == [None] * 3
    assert formula["来源"]["B5"].value == 5
    formats = load_workbook(directory / "wps/F1-number-format.xlsx")
    assert [formats["目标"][f"A{i}"].number_format for i in (1, 2, 3)] == ["General", "0", "0.00"]
    original = (directory / "manifest.json").read_bytes()
    with pytest.raises(FileExistsError):
        prepare(directory)
    assert (directory / "manifest.json").read_bytes() == original


def test_candidate_pins_dirty_and_untracked_source_and_detects_changes(tmp_path):
    root = tmp_path / "repo"
    root.mkdir()
    def git(*args):
        subprocess.run(["git", *args], cwd=root, check=True, capture_output=True)
    git("init")
    (root / "README.md").write_text("baseline\n")
    git("add", "README.md")
    git("-c", "user.email=test@example.invalid", "-c", "user.name=Fixture", "commit", "-m", "fixture")
    (root / "README.md").write_text("dirty\n")
    (root / "packages").mkdir()
    (root / "packages/new.ts").write_text("export const n = 1;\n")
    (root / ".tmp-helper.py").write_text("local helper")
    out = tmp_path / "candidate"
    manifest = freeze(root, out, [])
    assert {e["path"] for e in manifest["files"]} == {"README.md", "packages/new.ts"}
    assert ".tmp-helper.py" in manifest["excludedLocalPaths"]
    with zipfile.ZipFile(out / "source.zip") as archive:
        assert archive.read("README.md") == (root / "README.md").read_bytes()
        assert "packages/new.ts" in archive.namelist()
    assert b"baseline" in (out / "tracked.patch").read_bytes()
    verify(root, out / "manifest.json")
    patch = (out / "tracked.patch").read_bytes()
    (out / "tracked.patch").write_bytes(patch + b"tampered")
    with pytest.raises(ValueError, match="artifact changed"):
        verify(root, out / "manifest.json")
    (out / "tracked.patch").write_bytes(patch)
    (root / "packages/new.ts").write_text("export const n = 2;\n")
    with pytest.raises(ValueError, match="packages/new.ts"):
        verify(root, out / "manifest.json")
    with pytest.raises(FileExistsError):
        freeze(root, out, [])


def test_example_configuration_is_source_but_private_configuration_is_not():
    assert business("server/.env.example")
    assert not business("server/.env")
    assert not business("server/.env.local")


@pytest.mark.parametrize("path", [".claude/settings.json", ".tmp-edit.py", "server/data/state.db",
    "apps/excel-addin/.env", "packages/core/node_modules/test.ts", "docs/.tmp-notes.md",
    "claude-agent-sdk-python/src/main.py", "outputs/test.log"])
def test_candidate_does_not_package_local_runtime_or_helpers(path):
    assert not business(path)
