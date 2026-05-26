import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "黄金克减成本计算"

# ── Color palette ──────────────────────────────────────────────
GOLD_BG   = "FFD700"
GOLD_DARK = "B8860B"
INPUT_BG  = "FFFDE7"
RESULT_BG = "FFF3E0"
HEADER_BG = "F57F17"
WHITE     = "FFFFFF"
GRAY_BG   = "F5F5F5"
RED_BG    = "FFEBEE"

def border(style="thin"):
    s = Side(style=style, color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def bold_border(style="medium"):
    s = Side(style=style, color="B8860B")
    return Border(left=s, right=s, top=s, bottom=s)

# ── Column widths ──────────────────────────────────────────────
ws.column_dimensions["A"].width = 4
ws.column_dimensions["B"].width = 22
ws.column_dimensions["C"].width = 18
ws.column_dimensions["D"].width = 10
ws.column_dimensions["E"].width = 14
ws.column_dimensions["F"].width = 18

# ── Row 1: Title ───────────────────────────────────────────────
ws.merge_cells("B1:F1")
c = ws["B1"]
c.value = "🏅 黄金克减成本计算器"
c.font = Font(name="微软雅黑", size=16, bold=True, color=WHITE)
c.fill = PatternFill("solid", fgColor=GOLD_DARK)
c.alignment = Alignment(horizontal="center", vertical="center")
c.border = bold_border()
ws.row_dimensions[1].height = 36

# ── Row 2: Formula display ─────────────────────────────────────
ws.merge_cells("B2:F2")
c = ws["B2"]
c.value = "公式：D_max = ( M  −  r × P₀  −  r × F/W ) ÷ ( 1 − r )"
c.font = Font(name="Consolas", size=11, italic=True, color=GOLD_DARK)
c.fill = PatternFill("solid", fgColor="FFF8E1")
c.alignment = Alignment(horizontal="center", vertical="center")
c.border = border()
ws.row_dimensions[2].height = 22

# ── Row 3: blank gap ──────────────────────────────────────────
ws.row_dimensions[3].height = 8

# ── Row 4: Section header — 输入条件 ──────────────────────────
ws.merge_cells("B4:F4")
c = ws["B4"]
c.value = "▶  输入条件"
c.font = Font(name="微软雅黑", size=11, bold=True, color=WHITE)
c.fill = PatternFill("solid", fgColor=HEADER_BG)
c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
c.border = border()
ws.row_dimensions[4].height = 22

# ── Column headers row 5 ───────────────────────────────────────
headers = ["变量", "含义", "请在此输入", "单位", "说明"]
for col, h in enumerate(headers, start=2):
    c = ws.cell(row=5, column=col, value=h)
    c.font = Font(name="微软雅黑", size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor="795548")
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border()
ws.row_dimensions[5].height = 20

# ── Input rows 6‑10 ────────────────────────────────────────────
inputs = [
    ("M",   "每克黄金差价（卖价－金料进货价）", 260,    "元/克", "您实际每克赚到的差价"),
    ("P₀",  "每克黄金标价（不含工费）",           1393,   "元/克", "黄金裸价标价"),
    ("W",   "黄金克重",                            13.5,   "克",   "该件首饰的克重"),
    ("F",   "代收工费（工费成本）",                1380,   "元",   "代收的全部工费"),
    ("r",   "平台手续费率",                        0.016,  "小数", "默认 1.6% → 输入 0.016"),
]

INPUT_CELLS = {}   # var -> cell address
for i, (var, meaning, example, unit, note) in enumerate(inputs, start=6):
    row = i
    # B: 变量
    c = ws.cell(row=row, column=2, value=var)
    c.font = Font(name="Consolas", size=11, bold=True, color=GOLD_DARK)
    c.fill = PatternFill("solid", fgColor=GRAY_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border()

    # C: 含义
    c = ws.cell(row=row, column=3, value=meaning)
    c.font = Font(name="微软雅黑", size=10)
    c.fill = PatternFill("solid", fgColor=GRAY_BG)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c.border = border()

    # D: 输入值  ← yellow editable cell
    addr = f"D{row}"
    INPUT_CELLS[var] = addr
    c = ws.cell(row=row, column=4, value=example)
    if var == "r":
        c.number_format = "0.000%"
    else:
        c.number_format = '#,##0.00'
    c.font = Font(name="微软雅黑", size=11, bold=True, color="1A237E")
    c.fill = PatternFill("solid", fgColor=INPUT_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = bold_border("thin")

    # E: 单位
    c = ws.cell(row=row, column=5, value=unit)
    c.font = Font(name="微软雅黑", size=10, color="666666")
    c.fill = PatternFill("solid", fgColor=GRAY_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = border()

    # F: 说明
    c = ws.cell(row=row, column=6, value=note)
    c.font = Font(name="微软雅黑", size=9, color="888888", italic=True)
    c.fill = PatternFill("solid", fgColor=GRAY_BG)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.border = border()

    ws.row_dimensions[row].height = 28

# ── Row 11: blank gap ─────────────────────────────────────────
ws.row_dimensions[11].height = 8

# ── Row 12: Section header — 计算结果 ─────────────────────────
ws.merge_cells("B12:F12")
c = ws["B12"]
c.value = "▶  计算结果"
c.font = Font(name="微软雅黑", size=11, bold=True, color=WHITE)
c.fill = PatternFill("solid", fgColor="E65100")
c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
c.border = border()
ws.row_dimensions[12].height = 22

# ── Row 13: D_max result ──────────────────────────────────────
# D6=M, D7=P0, D8=W, D9=F, D10=r
formula = "=(D6 - D10*D7 - D10*D9/D8) / (1 - D10)"

ws.cell(row=13, column=2, value="D_max").font = Font(name="Consolas", size=13, bold=True, color=WHITE)
ws.cell(row=13, column=2).fill = PatternFill("solid", fgColor="BF360C")
ws.cell(row=13, column=2).alignment = Alignment(horizontal="center", vertical="center")
ws.cell(row=13, column=2).border = border()

ws.merge_cells("C13:C13")
ws.cell(row=13, column=3, value="最大安全克减（超过会亏损）").font = Font(name="微软雅黑", size=10, bold=True, color="BF360C")
ws.cell(row=13, column=3).fill = PatternFill("solid", fgColor=RED_BG)
ws.cell(row=13, column=3).alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws.cell(row=13, column=3).border = border()

c = ws.cell(row=13, column=4, value=formula)
c.number_format = '#,##0.00'
c.font = Font(name="微软雅黑", size=14, bold=True, color="B71C1C")
c.fill = PatternFill("solid", fgColor=RED_BG)
c.alignment = Alignment(horizontal="center", vertical="center")
c.border = bold_border()

ws.cell(row=13, column=5, value="元/克").font = Font(name="微软雅黑", size=10, bold=True, color="BF360C")
ws.cell(row=13, column=5).fill = PatternFill("solid", fgColor=RED_BG)
ws.cell(row=13, column=5).alignment = Alignment(horizontal="center", vertical="center")
ws.cell(row=13, column=5).border = border()

ws.merge_cells("F13:F13")
ws.cell(row=13, column=6, value="若 D_max < 0，说明当前条件已亏损").font = Font(name="微软雅黑", size=9, italic=True, color="BF360C")
ws.cell(row=13, column=6).fill = PatternFill("solid", fgColor=RED_BG)
ws.cell(row=13, column=6).alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws.cell(row=13, column=6).border = border()

ws.row_dimensions[13].height = 32

# ── Row 14: blank ─────────────────────────────────────────────
ws.row_dimensions[14].height = 8

# ── Row 15‑16: variable legend ────────────────────────────────
ws.merge_cells("B15:F15")
c = ws["B15"]
c.value = "📖  变量说明"
c.font = Font(name="微软雅黑", size=10, bold=True, color="4E342E")
c.fill = PatternFill("solid", fgColor="EFEBE9")
c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
c.border = border()
ws.row_dimensions[15].height = 18

legend = (
    "M = 您每克实际赚到的毛利差 │ "
    "P₀ = 黄金裸价标价（不含工费）│ "
    "W = 克重 │ "
    "F = 代收工费 │ "
    "r = 平台手续费率（1.6% → 0.016）│ "
    "D_max = 最大允许克减，超过即亏损"
)
ws.merge_cells("B16:F16")
c = ws["B16"]
c.value = legend
c.font = Font(name="微软雅黑", size=9, color="5D4037")
c.fill = PatternFill("solid", fgColor="EFEBE9")
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
c.border = border()
ws.row_dimensions[16].height = 30

# ── Freeze panes so headers stay visible ──────────────────────
ws.freeze_panes = "B6"

# ── Print area ────────────────────────────────────────────────
ws.print_area = "A1:G17"
ws.page_setup.orientation = "portrait"
ws.page_setup.fitToPage = True

out = "/home/user/-/黄金克减成本计算.xlsx"
wb.save(out)
print(f"Saved: {out}")
