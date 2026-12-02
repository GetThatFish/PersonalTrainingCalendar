"""Objective P1 verification suite covering TC-P1-01 to TC-P1-03."""

import hashlib
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import openpyxl

ROOT = Path(__file__).parent
SYNC_SCRIPT = ROOT / "sync_clipboard.py"
INIT_SCRIPT = ROOT / "init_workbook.py"


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def run_sync(log_text: str, wb_path: Path, extra_args=None, stdin_text=None):
    with tempfile.NamedTemporaryFile("w", suffix=".txt", delete=False, encoding="utf-8") as tf:
        tf.write(log_text)
        tf_path = Path(tf.name)
    try:
        cmd = [sys.executable, str(SYNC_SCRIPT), "--file", str(tf_path), "--workbook", str(wb_path)]
        if extra_args:
            cmd.extend(extra_args)
        return subprocess.run(cmd, input=stdin_text, capture_output=True, text=True, encoding="utf-8")
    finally:
        tf_path.unlink(missing_ok=True)


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        wb_path = tmp_dir / "训练追踪_2026_12月版.xlsx"
        subprocess.run([sys.executable, str(INIT_SCRIPT)], check=True, stdout=subprocess.DEVNULL)
        shutil.copy2(ROOT / "训练追踪_2026_12月版.xlsx", wb_path)

        # TC-P1-01: Alternative exercises
        tc_alt = """# WORKOUT_LOG v1
DATE: 2026-12-05
DAY: Day2
- 引体向上 | 0x10, 0x9
- 保加利亚分腿蹲 | 20x10, 20x10
- 髋外展 | 35x15, 35x15
- 反向山羊转体 | 5x20, 5x20
"""
        r1 = run_sync(tc_alt, wb_path)
        assert r1.returncode == 0, f"TC-P1-01 failed: {r1.stderr}"
        wb = openpyxl.load_workbook(wb_path)
        ws_sum = wb["每日动作汇总"]
        exs = {ws_sum.cell(r, 4).value for r in range(2, ws_sum.max_row + 1)}
        assert {"引体向上", "保加利亚分腿蹲", "髋外展", "反向山羊转体"}.issubset(exs), exs
        print("[PASS] TC-P1-01")

        # TC-P1-02: Overwrite prompt declined (n)
        h_before = sha256(wb_path)
        r2 = run_sync(tc_alt, wb_path, stdin_text="n\n")
        assert r2.returncode == 0 and "[ABORTED]" in r2.stdout and sha256(wb_path) == h_before
        print("[PASS] TC-P1-02")

        # TC-P1-03: Overwrite prompt accepted (y)
        r3 = run_sync("# WORKOUT_LOG v1\nDATE: 2026-12-05\nDAY: Day2\n- 髋外展 | 40x15\n", wb_path, stdin_text="y\n")
        assert r3.returncode == 0 and "[OK]" in r3.stdout
        print("[PASS] TC-P1-03")

    print("\nALL P1 TESTS PASSED (3/3)!")


if __name__ == "__main__":
    main()
