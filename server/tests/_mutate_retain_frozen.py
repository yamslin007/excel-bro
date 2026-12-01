"""反向变异：拆开之后每一条判据都要有用例挂住。

一次一个变异，跑完立刻还原，四判据：退出码、有效摘要、实跑预期用例、还原后 sha256 逐字节一致。
"""
from __future__ import annotations

import hashlib
import json
import re
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
TARGET = ROOT / "server/app/wps_native_session.py"
PYTHON = str(ROOT / ".venv/Scripts/python.exe")

MUTATIONS = [
    ("retention-needs-a-card",
     "        if not self.retain_frozen or not self.alive.is_set() or self.execution_id is None:",
     "        if self.recovery_card_factory is None or not self.alive.is_set() or self.execution_id is None:",
     ["test_two_of_three_is_retained_without_any_card_factory",
      "test_retained_frozen_task_blocks_a_second_authorize_for_the_same_book"]),
    ("disconnect-forgets-it-retained",
     "            if self._retains_frozen_task():\n                self._retained = True\n                return True",
     "            if self._retains_frozen_task():\n                return True",
     ["test_two_of_three_is_retained_without_any_card_factory"]),
    ("hold-skips-document-verification",
     "        elif time.monotonic() >= self._hold_deadline:\n            raise NativeSessionError('SESSION_RECOVERY_CARD_EXPIRED')\n        self._verify_frozen_recovery(session)",
     "        elif time.monotonic() >= self._hold_deadline:\n            raise NativeSessionError('SESSION_RECOVERY_CARD_EXPIRED')\n        return",
     ["test_retention_keeps_checking_the_original_window_and_authorized_sheets"]),
    # `resumeEntryAvailable` 是对面板说的一句真话，去掉"没卡就没入口"这一条，
    # 无卡冻结时又会把用户指去点一张不存在的卡。
    ("resume-entry-ignores-the-card",
     "        if self.recovery_card_factory is None or not self.alive.is_set():\n            return False",
     "        if not self.alive.is_set():\n            return False",
     ["test_two_of_three_is_retained_without_any_card_factory"]),
    # 入口失效只改 state、不收 `resumeEntryAvailable`，同一份状态就自相矛盾。
    ("unavailable-keeps-the-entry",
     "        return {**status, 'state': 'unavailable', 'resumeEntryAvailable': False}",
     "        return {**status, 'state': 'unavailable'}",
     ["test_a_card_entry_is_withdrawn_from_the_same_status_when_it_expires"]),
]


def digest(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def main() -> int:
    original = TARGET.read_bytes()
    before = digest(TARGET)
    log = []
    try:
        for name, old, new, expected in MUTATIONS:
            text = original.decode("utf-8")
            assert text.count(old) == 1, f"anchor not unique/found for {name}"
            TARGET.write_text(text.replace(old, new), encoding="utf-8", newline="")
            assert digest(TARGET) != before, f"{name} did not change the file"
            run = subprocess.run([PYTHON, "-m", "pytest",
                                  "server/tests/test_wps_native_retain_frozen.py", "-q",
                                  "-p", "no:cacheprovider",
                                  "--basetemp", str(ROOT / ".tmp-pytest" / f"mut-{name}")],
                                 cwd=str(ROOT), capture_output=True, text=True,
                                 encoding="utf-8", errors="replace")
            output = (run.stdout or "") + (run.stderr or "")
            tail = [line for line in output.splitlines() if re.search(r"\d+ (passed|failed)", line)]
            failed = re.findall(r"FAILED [^:]+::(\w+)", output)
            ok = (run.returncode != 0 and set(expected) <= set(failed))
            log.append({"mutation": name, "exit": run.returncode, "summary": tail[-1] if tail else None,
                        "failed": sorted(set(failed)), "expected": expected, "red": ok})
            TARGET.write_bytes(original)
            assert digest(TARGET) == before, f"{name} restore mismatch"
            if not ok:
                print(json.dumps(log[-1], ensure_ascii=False, indent=1))
                return 1
    finally:
        TARGET.write_bytes(original)
    print(json.dumps({"restoredSha256": digest(TARGET), "matches": digest(TARGET) == before,
                      "mutations": log}, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
