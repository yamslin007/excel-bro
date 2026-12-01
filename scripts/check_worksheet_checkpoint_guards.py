"""Reverse business assertions for fixed worksheet checkpoint safety. No live workbook access."""
import ast
from pathlib import Path
import hashlib
import os
import re
import shutil
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
FILE = ROOT / "server/app/worksheet_checkpoint.py"
SEEDS = [
    ("C1", None, 'if missing and backup_consent is None:', 'if False:', "test_scope_gap_does_not_even_archive_unselected_sheet"),
    ("C5", None, 'if backup_consent is not None and (names != record["expectedSheetNames"] or missing != backup_consent):', 'if False:', "test_sheet_catalog_change_while_waiting_for_consent_blocks_archive"),
    ("C2", None, 'if actual != names:', 'if False:', "test_archive_sheet_mismatch_zero_delete"),
    ("C3", None, 'shutil.copyfile(archive, path)', 'path = archive', "test_restoration_copy_is_byte_identical_and_original_archive_immutable"),
    ("C4", "WorksheetCheckpointService.open", 'if _validate_archive(archive, record["sheetNames"]) != record["sha256"]:', 'if False:', "test_corrupted_archive_cannot_be_opened"),
]


def _find_ast_scope(tree: ast.AST, dotted: str) -> ast.AST:
    current: ast.AST = tree
    for part in dotted.split("."):
        matches = [
            node for node in getattr(current, "body", [])
            if isinstance(node, (ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)) and node.name == part
        ]
        if len(matches) != 1:
            raise RuntimeError(f"Scope {dotted!r} missing or ambiguous at {part!r}")
        current = matches[0]
    return current


def _apply_seed(source: str, tree: ast.AST, seed: str, scope: str | None, before: str, after: str) -> str:
    if scope is None:
        if source.count(before) != 1:
            raise RuntimeError(f"{seed}: seed missing or ambiguous")
        return source.replace(before, after, 1)
    lines = source.splitlines(keepends=True)
    target_node = _find_ast_scope(tree, scope)
    start = target_node.lineno - 1
    end = target_node.end_lineno
    segment = "".join(lines[start:end])
    if segment.count(before) != 1:
        raise RuntimeError(f"{seed}: seed missing or ambiguous in {scope}")
    mutated = "".join(lines[:start]) + segment.replace(before, after, 1) + "".join(lines[end:])
    if scope == "WorksheetCheckpointService.open":
        restore_node = _find_ast_scope(tree, "WorksheetCheckpointService.restore")
        mutated_lines = mutated.splitlines(keepends=True)
        restore_segment = "".join(mutated_lines[restore_node.lineno - 1 : restore_node.end_lineno])
        if restore_segment.count(before) != 1:
            raise RuntimeError(f"{seed}: restore() archive guard was not preserved")
    return mutated


def main():
    original = FILE.read_bytes()
    digest = hashlib.sha256(original).hexdigest()
    source = original.decode("utf-8")
    tree = ast.parse(source, filename=str(FILE))
    failed = []
    for seed, scope, before, after, test in SEEDS:
        mutated = _apply_seed(source, tree, seed, scope, before, after)
        if "--check" in sys.argv:
            continue
        basetemp = ROOT / f"outputs/checkpoint-mutation-{seed}"
        try:
            FILE.write_bytes(mutated.encode("utf-8"))
            result = subprocess.run([sys.executable, "-m", "pytest", f"server/tests/test_worksheet_checkpoint.py::{test}", "-q", "-p", "no:cacheprovider", f"--basetemp=outputs/checkpoint-mutation-{seed}"], cwd=ROOT, capture_output=True, encoding="utf-8", errors="replace", env={**os.environ, "PYTHONUTF8": "1"})
            output = re.sub(r"\x1b\[[0-9;]*m", "", result.stdout + result.stderr)
            (ROOT / f"outputs/checkpoint-{seed}.log").write_text(output, encoding="utf-8")
            valid_red = result.returncode == 1 and "1 failed" in output and f"FAILED server/tests/test_worksheet_checkpoint.py::{test}" in output and ("AssertionError" in output or "Failed: DID NOT RAISE" in output) and "ERROR collecting" not in output
            print(f"{seed}: {'RED' if valid_red else 'INVALID'}", flush=True)
            if not valid_red:
                failed.append(seed)
        finally:
            FILE.write_bytes(original)
            assert hashlib.sha256(FILE.read_bytes()).hexdigest() == digest
            shutil.rmtree(basetemp, ignore_errors=True)
    print(f"{len(SEEDS)} seeds; restored SHA256 {digest}; invalid={failed}")
    return int(bool(failed))

if __name__ == "__main__": raise SystemExit(main())
