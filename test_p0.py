"""Objective P0 verification suite covering TC-01 to TC-10 and tracker.html static checks."""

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
TRACKER_HTML = ROOT / "tracker.html"


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def run_sync(log_text: str, wb_path: Path, extra_args=None):
    with tempfile.NamedTemporaryFile("w", suffix=".txt", delete=False, encoding="utf-8") as tf:
        tf.write(log_text)
        tf_path = Path(tf.name)
    try:
        cmd = [sys.executable, str(SYNC_SCRIPT), "--file", str(tf_path), "--workbook", str(wb_path)]
        if extra_args:
            cmd.extend(extra_args)
        return subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
    finally:
        tf_path.unlink(missing_ok=True)


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        wb_path = tmp_dir / "训练追踪_2026_12月版.xlsx"
        subprocess.run([sys.executable, str(INIT_SCRIPT)], check=True, stdout=subprocess.DEVNULL)
        shutil.copy2(ROOT / "训练追踪_2026_12月版.xlsx", wb_path)

        # TC-01: Standard Day1 write
        tc01 = """# WORKOUT_LOG v1
DATE: 2026-12-01
DAY: Day1
- 高位下拉 | 37.5x12, 37.5x11, 37.5x10, 37.5x10
- 宽距划船 | 37.5x12, 37.5x12, 40x10, 40x10
- 绳索面拉 | 17.5x15, 17.5x15, 17.5x15, 17.5x15
- 上斜哑铃弯举 | 8x12, 8x12, 8x10
- 负重卷腹 | 5x20, 5x20, 5x20
"""
        r1 = run_sync(tc01, wb_path)
        assert r1.returncode == 0, f"TC-01 failed: {r1.stderr}"
        wb = openpyxl.load_workbook(wb_path)
        assert wb.sheetnames == ["每日动作汇总", "三大项趋势", "训练明细", "使用说明"]
        assert wb["每日动作汇总"].max_row == 6
        print("[PASS] TC-01")

        # TC-02: Varying weights & sets on Big3
        tc02 = """# WORKOUT_LOG v1
DATE: 2026-12-03
DAY: Day3
- 平板杠铃卧推 | 50x12, 55x11, 55x10, 55x8, 52.5x9
"""
        r2 = run_sync(tc02, wb_path)
        assert r2.returncode == 0, f"TC-02 failed: {r2.stderr}"
        wb = openpyxl.load_workbook(wb_path)
        ws_sum = wb["每日动作汇总"]
        row_bench = [ws_sum.cell(r, c).value for r in range(2, ws_sum.max_row + 1) if ws_sum.cell(r, 4).value == "平板杠铃卧推" for c in range(1, 11)]
        assert row_bench[4] == 5 and row_bench[5] == 55 and row_bench[6] == 53.5 and row_bench[7] == 50 and row_bench[8] == 2667.5, row_bench
        print("[PASS] TC-02")

        # TC-03: Drop-set Scheme B
        tc03 = """# WORKOUT_LOG v1
DATE: 2026-12-02
DAY: Day2
- 哑铃侧平举 | 10x12, 10x12, 10x12, 10x10+6x8
"""
        r3 = run_sync(tc03, wb_path)
        assert r3.returncode == 0, f"TC-03 failed: {r3.stderr}"
        wb = openpyxl.load_workbook(wb_path)
        ws_sum = wb["每日动作汇总"]
        lat_row = [[ws_sum.cell(r, c).value for c in range(1, 11)] for r in range(2, ws_sum.max_row + 1) if ws_sum.cell(r, 4).value == "哑铃侧平举"][0]
        assert lat_row[4] == 4 and lat_row[8] == 508, lat_row
        ws_det = wb["训练明细"]
        set_ids = [ws_det.cell(r, 5).value for r in range(2, ws_det.max_row + 1) if ws_det.cell(r, 4).value == "哑铃侧平举"]
        assert set_ids == ["1", "2", "3", "4.1", "4.2"], set_ids
        print("[PASS] TC-03")

        # TC-04: 0 bodyweight & negative assisted weight
        tc04 = """# WORKOUT_LOG v1
DATE: 2026-12-04
DAY: Day3
- 助力双杠臂屈伸 | -26x12, -26x10
- 负重卷腹 | 0x20, 0x20
"""
        r4 = run_sync(tc04, wb_path)
        assert r4.returncode == 0, f"TC-04 failed: {r4.stderr}"
        wb = openpyxl.load_workbook(wb_path)
        ws_sum = wb["每日动作汇总"]
        dips_row = [[ws_sum.cell(r, c).value for c in range(1, 11)] for r in range(2, ws_sum.max_row + 1) if str(ws_sum.cell(r, 1).value) == "2026-12-04" and ws_sum.cell(r, 4).value == "助力双杠臂屈伸"][0]
        assert dips_row[4] == 2 and dips_row[5] == -26 and dips_row[8] == 0, dips_row
        print("[PASS] TC-04")

        # TC-05: Same-date overwrite + backup
        tc05 = """# WORKOUT_LOG v1
DATE: 2026-12-04
DAY: Day3
- 平板杠铃卧推 | 57.5x10
"""
        r5 = run_sync(tc05, wb_path, extra_args=["--force"])
        assert r5.returncode == 0, f"TC-05 failed: {r5.stderr}"
        assert (tmp_dir / "backup").exists() and len(list((tmp_dir / "backup").glob("*.xlsx"))) >= 1
        wb = openpyxl.load_workbook(wb_path)
        ws_sum = wb["每日动作汇总"]
        dec4_rows = [ws_sum.cell(r, 4).value for r in range(2, ws_sum.max_row + 1) if str(ws_sum.cell(r, 1).value) == "2026-12-04"]
        assert dec4_rows == ["平板杠铃卧推"], dec4_rows
        print("[PASS] TC-05")

        h_before = sha256(wb_path)

        # TC-06: Missing header
        r6 = run_sync("DATE: 2026-12-05\nDAY: Day1\n- 高位下拉 | 35x10\n", wb_path)
        assert r6.returncode == 1 and sha256(wb_path) == h_before
        print("[PASS] TC-06")

        # TC-07: Duplicate exercise
        r7 = run_sync("# WORKOUT_LOG v1\nDATE: 2026-12-05\nDAY: Day1\n- 高位下拉 | 35x10\n- 高位下拉 | 40x10\n", wb_path)
        assert r7.returncode == 2 and sha256(wb_path) == h_before
        print("[PASS] TC-07")

        # TC-08: Unknown exercise
        r8 = run_sync("# WORKOUT_LOG v1\nDATE: 2026-12-05\nDAY: Day1\n- 未知动作 | 35x10\n", wb_path)
        assert r8.returncode == 2 and sha256(wb_path) == h_before
        print("[PASS] TC-08")

        # TC-09: Invalid weight/reps
        r9 = run_sync("# WORKOUT_LOG v1\nDATE: 2026-12-05\nDAY: Day1\n- 高位下拉 | 500x10\n", wb_path)
        assert r9.returncode == 1 and sha256(wb_path) == h_before
        print("[PASS] TC-09")

        # TC-10: Missing workbook
        r10 = run_sync(tc01, tmp_dir / "nonexistent.xlsx")
        assert r10.returncode == 3
        print("[PASS] TC-10")

    # Static check on tracker.html
    html = TRACKER_HTML.read_text(encoding="utf-8")
    assert "box-shadow" not in html, "Nothing Design violation: box-shadow found"
    assert "linear-gradient" not in html, "Nothing Design violation: gradient found"
    assert "# WORKOUT_LOG v1" in html
    assert "#D71921" in html
    print("[PASS] tracker.html static Nothing Design & protocol checks")
    print("\nALL P0 TESTS PASSED (10/10 + UI static check)!")


if __name__ == "__main__":
    main()
