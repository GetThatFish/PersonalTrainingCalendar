"""Initialize 训练追踪_2026_12月版.xlsx with Nothing Design dark theme and 4-sheet architecture."""

from pathlib import Path
import openpyxl
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

WORKBOOK_NAME = "训练追踪_2026_12月版.xlsx"

# Nothing Design dark palette
BG_CANVAS = PatternFill("solid", fgColor="000000")
BG_SURFACE = PatternFill("solid", fgColor="111111")
BG_HEADER = PatternFill("solid", fgColor="1A1A1A")
BG_ACCENT = PatternFill("solid", fgColor="26080A")

FONT_HEADER = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
FONT_BODY = Font(name="Microsoft YaHei", size=10, color="E5E5E5")
FONT_MUTED = Font(name="Microsoft YaHei", size=9, color="999999")
FONT_RED = Font(name="Microsoft YaHei", size=10, bold=True, color="D71921")

THIN_SIDE = Side(style="thin", color="2B2B2B")
BORDER_GRID = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)


def style_header_row(ws, headers, widths):
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 26
    for col_idx, (title, width) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(1, col_idx, title)
        cell.fill = BG_HEADER
        cell.font = FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER_GRID
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def add_big3_charts(ws, max_row: int):
    ws._charts.clear()
    end_row = max(max_row, 2)
    cats = Reference(ws, min_col=1, min_row=2, max_row=end_row)

    # Chart 1: Peak Weight (kg)
    c1 = LineChart()
    c1.title = "三大项峰值重量趋势 (kg)"
    c1.style = 13
    c1.y_axis.title = "kg"
    c1.x_axis.title = "日期"
    c1.width = 18
    c1.height = 10
    data1 = Reference(ws, min_col=2, max_col=4, min_row=1, max_row=end_row)
    c1.add_data(data1, titles_from_data=True)
    c1.set_categories(cats)
    colors = ["D71921", "FFFFFF", "888888"]
    for idx, s in enumerate(c1.series):
        s.graphicalProperties.line.solidFill = colors[idx]
        s.graphicalProperties.line.width = 25000
    ws.add_chart(c1, "I2")

    # Chart 2: Total Volume / Tonnage (kg)
    c2 = LineChart()
    c2.title = "三大项总吨位容量趋势 (kg)"
    c2.style = 13
    c2.y_axis.title = "kg"
    c2.x_axis.title = "日期"
    c2.width = 18
    c2.height = 10
    data2 = Reference(ws, min_col=5, max_col=7, min_row=1, max_row=end_row)
    c2.add_data(data2, titles_from_data=True)
    c2.set_categories(cats)
    for idx, s in enumerate(c2.series):
        s.graphicalProperties.line.solidFill = colors[idx]
        s.graphicalProperties.line.width = 25000
    ws.add_chart(c2, "I22")


def create_workbook(path: Path):
    wb = openpyxl.Workbook()

    # 1. 每日动作汇总 (Primary view)
    ws_sum = wb.active
    ws_sum.title = "每日动作汇总"
    style_header_row(
        ws_sum,
        ["日期", "训练日", "部位", "动作", "有效组数", "最高重量(kg)", "平均重量(kg)", "总次数", "总吨位(kg)", "组次明细"],
        [13, 9, 10, 18, 10, 13, 13, 10, 13, 36],
    )

    # 2. 三大项趋势 (Charts)
    ws_big3 = wb.create_sheet("三大项趋势")
    style_header_row(
        ws_big3,
        [
            "日期",
            "杠铃深蹲_峰值(kg)",
            "平板杠铃卧推_峰值(kg)",
            "罗马尼亚硬拉_峰值(kg)",
            "杠铃深蹲_容量(kg)",
            "平板杠铃卧推_容量(kg)",
            "罗马尼亚硬拉_容量(kg)",
        ],
        [13, 18, 20, 20, 18, 20, 20],
    )
    add_big3_charts(ws_big3, 2)

    # 3. 训练明细 (Detailed fact table)
    ws_det = wb.create_sheet("训练明细")
    style_header_row(
        ws_det,
        ["日期", "训练日", "部位", "动作", "组序号", "主组号", "负重(kg)", "次数", "单组吨位(kg)"],
        [13, 9, 10, 18, 9, 9, 11, 9, 14],
    )

    # 4. 使用说明
    ws_doc = wb.create_sheet("使用说明")
    ws_doc.column_dimensions["A"].width = 90
    notes = [
        "训练追踪_2026_12月版 · 使用说明（Nothing Design 暗黑工业版）",
        "",
        "【1. 4表结构】",
        "· 每日动作汇总（主表）：一行 = 某日某动作，方便直接查阅组数、最高/平均重量、总次数、总吨位及组次明细。",
        "· 三大项趋势：自动追踪 杠铃深蹲 / 平板杠铃卧推 / 罗马尼亚硬拉 的峰值重量与总吨位容量，未练日填 =NA() 断线不画 0。",
        "· 训练明细（详表）：一行 = 一组（或递减组的一段，组序号如 4.1 / 4.2），支持同动作每组不同重量与任意组数。",
        "· 使用说明：本页。",
        "",
        "【2. 负重与递减组编码】",
        "· 正数（如 55）：外加负重 kg；0：自重；负数（如 -26）：助力 kg（0 与负数不计负吨位，吨位记 0）。",
        "· 递减分段（如 10x10+6x8）：同组内多段负重，汇总时按主组号去重，有效组数精确不变。",
        "",
        "【3. 自动同步】",
        "· 在 tracker.html 填写训练后点 COPY LOG，回到电脑运行 python sync_clipboard.py 即可自动备份并覆写当日记录。",
    ]
    for r_idx, line in enumerate(notes, start=1):
        c = ws_doc.cell(r_idx, 1, line)
        c.fill = BG_SURFACE if r_idx > 1 else BG_HEADER
        c.font = FONT_RED if r_idx == 1 else FONT_BODY
        c.alignment = Alignment(vertical="center")

    wb.save(path)
    print(f"[OK] Initialized {path}")


if __name__ == "__main__":
    create_workbook(Path(__file__).parent / WORKBOOK_NAME)
