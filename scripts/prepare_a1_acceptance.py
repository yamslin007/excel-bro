"""Create disposable native acceptance workbooks; never open a host or a ledger.

Run with the repository Python: python scripts/prepare_a1_acceptance.py --out outputs/<new-run>
Existing directories are refused, including partially generated runs. No --force.
"""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path

from openpyxl import Workbook

try:
    from .make_excel_recovery_fixture import build as build_values
except ImportError:  # Direct script invocation.
    from make_excel_recovery_fixture import build as build_values


HOSTS = ("excel-windows", "excel-mac", "wps")
SCENARIOS = {
    "I1-original": "values", "I2-reorder": "values", "I3-replacement": "values",
    "R1-lost-receipt": "values", "R2-wps-formula-B": "formulas",
    "V1-refresh-confirm": "formulas", "V2-refresh-discard": "formulas",
    "V3-manual-edit": "formulas", "V4-different-tabs": "formulas",
    "C1-two-panes": "values", "F1-number-format": "formats",
    "S1-delete-receipts": "structure",
}
PROMPTS = {
    "values": "把「综合票房」的 B2、B3、B4 三格值分别写到「汇总表」的 B2、B3、B4。保留三个独立单格 writeValues 动作，不修改其他格或格式。",
    "formulas": "先读取「来源」A1:B5，再依次执行三个独立的单格公式写入：结果1!B2 =来源!B2*1；结果2!B2 =来源!B4*2；结果3!B2 =来源!B5*3。必须写公式，不写算好的数值；不修改来源或格式。",
    "formats": "仅修改「目标」A1、A2、A3 的数字格式，依次为 0.0、0.00、0.000。保留三个独立单格 setNumberFormat 动作，不修改内容、其他格式或其他工作表。",
    "structure": "只删除已选中的「待删除2」「待删除3」两张工作表，不修改「保留」或其他工作表。",
}


def build_other(path: Path, kind: str) -> None:
    book = Workbook()
    source = book.active
    source.title = "来源"
    for row in range(1, 6):
        source.cell(row, 1, f"source-{row}")
        source.cell(row, 2, row)
    if kind == "formulas":
        for index in range(1, 4):
            book.create_sheet(f"结果{index}")["A1"] = f"target-{index}"
    elif kind == "formats":
        target = book.create_sheet("目标")
        for row, fmt in enumerate(("General", "0", "0.00"), 1):
            target.cell(row, 1, row * 111).number_format = fmt
    elif kind == "structure":
        source.title = "保留"
        for name in ("待删除2", "待删除3"):
            book.create_sheet(name)["A1"] = name + "-archive-sentinel"
    else:
        raise ValueError(kind)
    book.create_sheet("不授权")["A1"] = "DO-NOT-WRITE"
    book.save(path)


def prepare(directory: Path) -> dict:
    directory = directory.resolve()
    directory.mkdir(parents=True, exist_ok=False)
    files = []
    for host in HOSTS:
        folder = directory / host
        folder.mkdir()
        for scenario, kind in SCENARIOS.items():
            path = folder / f"{scenario}.xlsx"
            if kind == "values":
                build_values(path)  # Existing fixture, only into this new directory.
            else:
                build_other(path, kind)
            files.append({
                "host": host, "scenario": scenario, "kind": kind,
                "path": path.relative_to(directory).as_posix(),
                "initialSha256": hashlib.sha256(path.read_bytes()).hexdigest(),
                "nativeStatus": "pending", "nativeWorksheetIdentities": None,
                "executionId": None, "requestId": None, "candidateTreeSha256": None,
                "hostVersion": None, "osVersion": None,
                "observations": {phase: {
                    "hostWriteCalls": None, "mutatingCalls": None,
                    "targetsAndValues": None, "structureCalls": None,
                    "ledgerCursor": None, "ledgerRevision": None,
                    "reviewDecision": None, "evidencePaths": [],
                } for phase in ("before", "interrupted", "reopened", "reconciled", "resumed", "settled")},
                "notes": [],
            })
    manifest = {"version": 1, "purpose": "independent-native-acceptance-only",
                "nativeTestsExecuted": False, "files": files, "prompts": PROMPTS}
    (directory / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (directory / "prompts.txt").write_text("\n\n".join(f"{key}\n{value}" for key, value in PROMPTS.items()) + "\n", encoding="utf-8")
    return manifest


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out", required=True, type=Path)
    args = parser.parse_args()
    result = prepare(args.out)
    print(f"Prepared {len(result['files'])} independent files in {args.out.resolve()}; native tests remain pending.")
