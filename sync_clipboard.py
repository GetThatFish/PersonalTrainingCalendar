"""Sync # WORKOUT_LOG v1 from Windows clipboard (or --file) into 训练追踪_2026_12月版.xlsx."""

import argparse
from collections import defaultdict
from datetime import datetime
from pathlib import Path
import re
import shutil
import subprocess
import sys

import openpyxl
from openpyxl.styles import Alignment

from init_workbook import (
    BG_SURFACE,
    BORDER_GRID,
    FONT_BODY,
    add_big3_charts,
)

DEFAULT_WORKBOOK = Path(__file__).parent / "训练追踪_2026_12月版.xlsx"
REQUIRED_SHEETS = ["每日动作汇总", "三大项趋势", "训练明细", "使用说明"]
BIG3_EXERCISES = ["杠铃深蹲", "平板杠铃卧推", "罗马尼亚硬拉"]

# P0 Standard Exercise Dictionary: name -> (default_day, body_part)
P0_EXERCISES = {
    "高位下拉": ("Day1", "背"),
    "宽距划船": ("Day1", "背"),
    "绳索面拉": ("Day1", "肩后束"),
    "上斜哑铃弯举": ("Day1", "臂"),
    "负重卷腹": ("Day1", "腹"),
    "平板杠铃卧推": ("Day2", "胸"),
    "上斜哑铃卧推": ("Day2", "胸"),
    "助力双杠臂屈伸": ("Day2", "胸"),
    "蝴蝶机夹胸": ("Day2", "胸"),
    "蝴蝶机反向飞鸟": ("Day2", "肩后束"),
    "绳索过顶臂屈伸": ("Day2", "臂"),
    "杠铃深蹲": ("Day3", "腿"),
    "罗马尼亚硬拉": ("Day3", "腿"),
    "倒蹬腿举": ("Day3", "腿"),
    "髋内收": ("Day3", "腿"),
    "哑铃侧平举": ("Day3", "肩中束"),
    "绳索锤式弯举": ("Day3", "臂"),
    # P1 Alternative Exercises
    "引体向上": ("Day1", "背"),
    "反向山羊转体": ("Day1", "腹"),
    "保加利亚分腿蹲": ("Day3", "腿"),
    "髋外展": ("Day3", "腿"),
}


def read_clipboard() -> str:
    cmd = [
        "powershell",
        "-NoProfile",
        "-Command",
        "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; Get-Clipboard -Raw",
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
    if res.returncode != 0:
        return ""
    return res.stdout or ""


def fmt_num(val: float) -> str:
    if float(val).is_integer():
        return str(int(val))
    return f"{val:.2f}".rstrip("0").rstrip(".")


def parse_weight(raw: str) -> float:
    if not re.fullmatch(r"-?\d+(\.\d{1,2})?", raw):
        raise ValueError(f"非法负重格式: '{raw}'（仅允许纯数字，最多2位小数）")
    w = float(raw)
    if w < -100 or w > 300:
        raise ValueError(f"负重超出范围 [-100, 300]: {raw}")
    return w


def parse_reps(raw: str) -> int:
    if not re.fullmatch(r"\d+", raw):
        raise ValueError(f"非法次数格式: '{raw}'（仅允许正整数）")
    r = int(raw)
    if r < 1 or r > 100:
        raise ValueError(f"次数超出范围 [1, 100]: {raw}")
    return r


def parse_workout_log(text: str, exercise_dict: dict):
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    if not lines or lines[0] != "# WORKOUT_LOG v1":
        print("[ERROR] 剪贴板为空或首行不是 '# WORKOUT_LOG v1'", file=sys.stderr)
        sys.exit(1)

    date_str = None
    day_type = None
    entries = []
    seen_exercises = set()

    for idx, line in enumerate(lines[1:], start=2):
        if line.startswith("DATE:"):
            date_str = line.split(":", 1)[1].strip()
            try:
                datetime.strptime(date_str, "%Y-%m-%d")
            except ValueError:
                print(f"[ERROR] 第 {idx} 行日期格式非法: '{date_str}'（需 YYYY-MM-DD）", file=sys.stderr)
                sys.exit(1)
        elif line.startswith("DAY:"):
            day_type = line.split(":", 1)[1].strip()
            if day_type not in {"Day1", "Day2", "Day3"}:
                print(f"[ERROR] 第 {idx} 行训练日非法: '{day_type}'（仅支持 Day1/Day2/Day3）", file=sys.stderr)
                sys.exit(1)
        elif line.startswith("- "):
            body = line[2:].strip()
            if "|" not in body:
                print(f"[ERROR] 第 {idx} 行缺少 '|' 分隔符: '{line}'", file=sys.stderr)
                sys.exit(1)
            ex_name, sets_raw = [p.strip() for p in body.split("|", 1)]
            if not ex_name or not sets_raw:
                print(f"[ERROR] 第 {idx} 行动作名或组次为空: '{line}'", file=sys.stderr)
                sys.exit(1)
            if ex_name in seen_exercises:
                print(f"[ERROR] 第 {idx} 行存在重复动作冲突: '{ex_name}'", file=sys.stderr)
                sys.exit(2)
            if ex_name not in exercise_dict:
                valid_list = ", ".join(sorted(exercise_dict.keys()))
                print(f"[ERROR] 第 {idx} 行未知动作名: '{ex_name}'。合法动作: {valid_list}", file=sys.stderr)
                sys.exit(2)

            seen_exercises.add(ex_name)
            raw_groups = [g.strip() for g in sets_raw.split(",") if g.strip()]
            if not raw_groups:
                print(f"[ERROR] 第 {idx} 行无有效组次: '{line}'", file=sys.stderr)
                sys.exit(1)

            parsed_groups = []
            for g_str in raw_groups:
                segs = [s.strip() for s in g_str.split("+") if s.strip()]
                if not segs:
                    print(f"[ERROR] 第 {idx} 行空分段: '{g_str}'", file=sys.stderr)
                    sys.exit(1)
                parsed_segs = []
                for seg in segs:
                    parts = re.split(r"[xX×*]", seg)
                    if len(parts) != 2:
                        print(f"[ERROR] 第 {idx} 行组次格式错误: '{seg}'", file=sys.stderr)
                        sys.exit(1)
                    try:
                        w = parse_weight(parts[0].strip())
                        r = parse_reps(parts[1].strip())
                    except ValueError as exc:
                        print(f"[ERROR] 第 {idx} 行数值错误: {exc}", file=sys.stderr)
                        sys.exit(1)
                    parsed_segs.append((w, r))
                parsed_groups.append(parsed_segs)

            entries.append((ex_name, parsed_groups))
        else:
            print(f"[ERROR] 第 {idx} 行无法识别: '{line}'", file=sys.stderr)
            sys.exit(1)

    if not date_str or not day_type or not entries:
        print("[ERROR] 缺少 DATE、DAY 或有效动作记录", file=sys.stderr)
        sys.exit(1)

    # Cross-day warning check
    for ex_name, _ in entries:
        expected_day, _ = exercise_dict[ex_name]
        if ex_name != "负重卷腹" and expected_day != day_type:
            print(f"[WARNING] 动作 '{ex_name}' 通常归属 {expected_day}，当前记录在 {day_type}，已按动作自身部位写入。")

    return date_str, day_type, entries


def apply_row_style(ws, row_idx: int, col_count: int, num_formats=None):
    ws.row_dimensions[row_idx].height = 20
    for c_idx in range(1, col_count + 1):
        cell = ws.cell(row_idx, c_idx)
        cell.fill = BG_SURFACE
        cell.font = FONT_BODY
        cell.border = BORDER_GRID
        cell.alignment = Alignment(horizontal="center" if c_idx != col_count else "left", vertical="center")
        if num_formats and c_idx in num_formats:
            cell.number_format = num_formats[c_idx]


def sync_to_workbook(wb_path: Path, date_str: str, day_type: str, entries: list, exercise_dict: dict, force: bool = False):
    if not wb_path.exists():
        print(f"[ERROR] 目标工作簿不存在: {wb_path}", file=sys.stderr)
        sys.exit(3)

    try:
        wb = openpyxl.load_workbook(wb_path)
    except Exception as exc:
        print(f"[ERROR] 无法打开工作簿（可能被占用或损坏）: {exc}", file=sys.stderr)
        sys.exit(3)

    for sheet_name in REQUIRED_SHEETS:
        if sheet_name not in wb.sheetnames:
            print(f"[ERROR] 工作簿缺少必需工作表: {sheet_name}", file=sys.stderr)
            sys.exit(3)

    ws_det = wb["训练明细"]
    existing_date_exercises = []
    for r in range(2, ws_det.max_row + 1):
        d_val = ws_det.cell(r, 1).value
        if d_val is not None and str(d_val) == date_str:
            ex_v = ws_det.cell(r, 4).value
            if ex_v and ex_v not in existing_date_exercises:
                existing_date_exercises.append(ex_v)

    if existing_date_exercises and not force:
        print(f"[CONFIRM] {date_str} 已有记录（{', '.join(existing_date_exercises)}）。")
        ans = input("确认覆写该日全部记录? [y/N]: ").strip().lower()
        if ans not in {"y", "yes"}:
            print("[ABORTED] 已取消覆写，原表未修改。")
            sys.exit(0)

    # Test write permission before modifying
    backup_dir = wb_path.parent / "backup"
    backup_dir.mkdir(exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = backup_dir / f"{wb_path.stem}_{ts}{wb_path.suffix}"
    try:
        shutil.copy2(wb_path, backup_path)
    except Exception as exc:
        print(f"[ERROR] 备份失败: {exc}", file=sys.stderr)
        sys.exit(3)

    ws_det = wb["训练明细"]
    existing_rows = []
    for r in range(2, ws_det.max_row + 1):
        row_vals = [ws_det.cell(r, c).value for c in range(1, 10)]
        if row_vals[0] is not None and str(row_vals[0]) != date_str:
            existing_rows.append(row_vals)

    new_rows = []
    for ex_name, groups in entries:
        _, body_part = exercise_dict[ex_name]
        for main_idx, segs in enumerate(groups, start=1):
            if len(segs) == 1:
                w, reps = segs[0]
                tonnage = round(w * reps, 2) if w > 0 else 0
                new_rows.append([date_str, day_type, body_part, ex_name, str(main_idx), main_idx, w, reps, tonnage])
            else:
                for sub_idx, (w, reps) in enumerate(segs, start=1):
                    tonnage = round(w * reps, 2) if w > 0 else 0
                    new_rows.append([date_str, day_type, body_part, ex_name, f"{main_idx}.{sub_idx}", main_idx, w, reps, tonnage])

    all_rows = existing_rows + new_rows
    all_rows.sort(key=lambda x: str(x[0]))

    # Rewrite 训练明细
    if ws_det.max_row > 1:
        ws_det.delete_rows(2, ws_det.max_row - 1)
    for idx, row_vals in enumerate(all_rows, start=2):
        for c_idx, val in enumerate(row_vals, start=1):
            ws_det.cell(idx, c_idx, val)
        apply_row_style(ws_det, idx, 9, {7: "0.##", 8: "0", 9: "#,##0.#"})

    # Rebuild 每日动作汇总
    grouped = defaultdict(list)
    order_keys = []
    for row_vals in all_rows:
        key = (str(row_vals[0]), str(row_vals[1]), str(row_vals[2]), str(row_vals[3]))
        if key not in grouped:
            order_keys.append(key)
        grouped[key].append(row_vals)

    ws_sum = wb["每日动作汇总"]
    if ws_sum.max_row > 1:
        ws_sum.delete_rows(2, ws_sum.max_row - 1)

    for idx, key in enumerate(order_keys, start=2):
        d_str, d_type, b_part, ex_name = key
        rows = grouped[key]
        main_groups = defaultdict(list)
        for rv in rows:
            main_groups[int(rv[5])].append((float(rv[6]), int(rv[7]), float(rv[8])))

        eff_sets = len(main_groups)
        all_weights = [float(rv[6]) for rv in rows]
        max_w = max(all_weights)
        avg_w = round(sum(all_weights) / len(all_weights), 1)
        tot_reps = sum(int(rv[7]) for rv in rows)
        tot_ton = round(sum(float(rv[8]) for rv in rows), 1)
        detail_str = ", ".join(
            "+".join(f"{fmt_num(w)}x{r}" for w, r, _ in main_groups[mg])
            for mg in sorted(main_groups.keys())
        )

        sum_vals = [d_str, d_type, b_part, ex_name, eff_sets, max_w, avg_w, tot_reps, tot_ton, detail_str]
        for c_idx, val in enumerate(sum_vals, start=1):
            ws_sum.cell(idx, c_idx, val)
        apply_row_style(ws_sum, idx, 10, {5: "0", 6: "0.##", 7: "0.#", 8: "0", 9: "#,##0.#"})

    # Rebuild 三大项趋势
    dates_sorted = sorted({str(k[0]) for k in order_keys})
    big3_lookup = {(str(k[0]), str(k[3])): grouped[k] for k in order_keys if k[3] in BIG3_EXERCISES}

    ws_big3 = wb["三大项趋势"]
    if ws_big3.max_row > 1:
        ws_big3.delete_rows(2, ws_big3.max_row - 1)

    for idx, d_str in enumerate(dates_sorted, start=2):
        peaks = []
        vols = []
        for ex in BIG3_EXERCISES:
            if (d_str, ex) in big3_lookup:
                rows = big3_lookup[(d_str, ex)]
                peaks.append(max(float(rv[6]) for rv in rows))
                vols.append(round(sum(float(rv[8]) for rv in rows), 1))
            else:
                peaks.append("=NA()")
                vols.append("=NA()")
        row_vals = [d_str] + peaks + vols
        for c_idx, val in enumerate(row_vals, start=1):
            ws_big3.cell(idx, c_idx, val)
        apply_row_style(ws_big3, idx, 7, {2: "0.##", 3: "0.##", 4: "0.##", 5: "#,##0.#", 6: "#,##0.#", 7: "#,##0.#"})

    add_big3_charts(ws_big3, max(len(dates_sorted) + 1, 2))

    try:
        wb.save(wb_path)
    except Exception as exc:
        print(f"[ERROR] 保存工作簿失败（文件可能被 Excel/WPS 占用）: {exc}", file=sys.stderr)
        sys.exit(3)

    big3_hits = [ex for ex in BIG3_EXERCISES if any(e[0] == ex for e in entries)]
    print(
        f"[OK] DATE={date_str} | DAY={day_type} | 写入动作={len(entries)} | "
        f"明细行数={len(new_rows)} | 三大项更新={','.join(big3_hits) or '无'} | 备份={backup_path.name}"
    )


def main():
    parser = argparse.ArgumentParser(description="Sync workout log to Excel.")
    parser.add_argument("--file", type=Path, help="Read workout log from file instead of clipboard")
    parser.add_argument("--workbook", type=Path, default=DEFAULT_WORKBOOK, help="Target .xlsx path")
    parser.add_argument("--force", action="store_true", help="Skip overwrite confirmation")
    args = parser.parse_args()

    raw_text = args.file.read_text(encoding="utf-8") if args.file else read_clipboard()
    date_str, day_type, entries = parse_workout_log(raw_text, P0_EXERCISES)
    sync_to_workbook(args.workbook, date_str, day_type, entries, P0_EXERCISES, force=args.force)


if __name__ == "__main__":
    main()
