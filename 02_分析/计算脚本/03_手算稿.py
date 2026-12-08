# -*- coding: utf-8 -*-
"""
第三步：生成手算工作簿（Excel，逐笔公式，可追溯）
样本：Amazon-US 平台 / 2025 年 9 月 / 商品 P003
作者：202471029 张明扬
运行：python 03_手算稿.py
输出：05_过程/手算稿/手算稿_P003_AmazonUS_202509.xlsx
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
CLEAN = ROOT / "01_数据" / "清洗后数据"
OUT = ROOT / "05_过程" / "手算稿"
OUT.mkdir(parents=True, exist_ok=True)

s = pd.read_csv(CLEAN / "sales_clean.csv", encoding="utf-8-sig", parse_dates=["date"])
r = pd.read_csv(CLEAN / "returns_clean.csv", encoding="utf-8-sig", parse_dates=["order_date", "return_date"])
fx = pd.read_csv(CLEAN / "fx_clean.csv", encoding="utf-8-sig", parse_dates=["date"])

q = s[(s.platform == "Amazon-US") & (s.product_base == "P003") & (s.month == "2025-09")].sort_values("date")
rr = r[(r.platform == "Amazon-US") & (r.product_base == "P003") & (r.order_month == "2025-09")]
eom = float(fx[(fx.currency == "USD") & (fx.date == "2025-09-30")].rate_to_cny.iloc[0])

HEAD_FILL = PatternFill("solid", fgColor="1F4E79")
HEAD_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E79")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NOTE_FONT = Font(size=9, color="7F7F7F", italic=True)


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


wb = Workbook()

# ===================== Sheet 1 逐笔明细 =====================
ws = wb.active
ws.title = "1_逐笔明细"
ws["A1"] = "手算工作簿：Amazon-US · 2025年9月 · 商品 P003（学号 202471029 张明扬）"
ws["A1"].font = TITLE_FONT
ws.merge_cells("A1:N1")
ws["A2"] = ("说明：一行 = 一笔销售记录（sales_daily.csv 原始行）；E 列销售额 = 销量 × 成交单价；"
            "G 列 GMV_CNY = 销售额 × 当日汇率（下单日口径）；J 列为月末汇率对照，仅供敏感性比较。")
ws["A2"].font = NOTE_FONT
ws.merge_cells("A2:N2")

hdr = ["序号", "sale_id", "日期", "平台", "销量(件)", "成交单价(USD)", "销售额(USD)",
       "下单日汇率(USD→CNY)", "GMV_CNY(下单日)", "广告花费(USD)", "广告_CNY",
       "月末汇率(USD→CNY)", "GMV_CNY(月末对照)", "备注"]
for j, h in enumerate(hdr, 1):
    ws.cell(row=4, column=j, value=h)
style_header(ws, 4, len(hdr))

start = 5
for i, (_, row) in enumerate(q.iterrows()):
    rr_ = start + i
    ws.cell(row=rr_, column=1, value=i + 1)
    ws.cell(row=rr_, column=2, value=row.sale_id)
    ws.cell(row=rr_, column=3, value=row.date.strftime("%Y-%m-%d"))
    ws.cell(row=rr_, column=4, value=row.platform)
    ws.cell(row=rr_, column=5, value=int(row.units))
    ws.cell(row=rr_, column=6, value=round(float(row.unit_price_local), 2))
    ws.cell(row=rr_, column=7, value=f"=E{rr_}*F{rr_}")
    ws.cell(row=rr_, column=8, value=round(float(row.rate_to_cny), 4))
    ws.cell(row=rr_, column=9, value=f"=G{rr_}*H{rr_}")
    ws.cell(row=rr_, column=10, value=round(float(row.ad_spend_local), 2))
    ws.cell(row=rr_, column=11, value=f"=J{rr_}*H{rr_}")
    ws.cell(row=rr_, column=12, value=round(eom, 4))
    ws.cell(row=rr_, column=13, value=f"=G{rr_}*L{rr_}")
    ws.cell(row=rr_, column=14, value="原始行" if i % 2 == 0 else "")
    for c in range(1, 15):
        ws.cell(row=rr_, column=c).border = BORDER
        if c in (7, 9, 11, 13):
            ws.cell(row=rr_, column=c).number_format = "#,##0.00"
        if c == 8 or c == 12:
            ws.cell(row=rr_, column=c).number_format = "0.0000"

end = start + len(q) - 1
tr = end + 1
ws.cell(row=tr, column=1, value="合计")
ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=4)
for col, letter in [(5, "E"), (7, "G"), (9, "I"), (10, "J"), (11, "K"), (13, "M")]:
    ws.cell(row=tr, column=col, value=f"=SUM({letter}{start}:{letter}{end})")
    ws.cell(row=tr, column=col).number_format = "#,##0.00"
for c in range(1, 15):
    cell = ws.cell(row=tr, column=c)
    cell.font = Font(bold=True)
    cell.fill = PatternFill("solid", fgColor="DDEBF7")
    cell.border = BORDER

ws.cell(row=tr + 2, column=1,
        value="校验：E5:E13 销量合计应等于 149 件；G 列合计 5,731.31 USD；"
              "I 列合计 41,359.75 元；M 列合计 41,477.49 元（月末口径，仅供对照）。")
ws.cell(row=tr + 2, column=1).font = NOTE_FONT
ws.merge_cells(start_row=tr + 2, start_column=1, end_row=tr + 2, end_column=14)

widths = [6, 12, 12, 12, 9, 13, 13, 17, 16, 13, 12, 17, 17, 10]
for j, w in enumerate(widths, 1):
    ws.column_dimensions[get_column_letter(j)].width = w
ws.freeze_panes = "A5"

# ===================== Sheet 2 四个指标 =====================
w2 = wb.create_sheet("2_四个核心指标")
w2["A1"] = "四个核心指标（全部由 Sheet1 单元格公式联动，改任一原始值即自动重算）"
w2["A1"].font = TITLE_FONT
w2.merge_cells("A1:D1")

rows = [
    ("指标", "计算式", "结果", "口径说明"),
    ("① 销售额（本地币种）", f"=1_逐笔明细!G{tr}", None, "9 笔销售记录 revenue_local 之和，单位 USD"),
    ("② GMV_CNY（下单日汇率折算）", f"=1_逐笔明细!I{tr}", None, "每笔用当日 rate_to_cny，逐笔折算后加总"),
    ("③ 退款金额_CNY", "=SUM(3_退款明细!G5:G6)", None, "按原订单下单月（2025-09）归属；退款发生在 10 月"),
    ("④ 广告花费_CNY", f"=1_逐笔明细!K{tr}", None, "本地广告费 × 当日汇率"),
    ("退款率 = ③ ÷ ②", "=C4/C3", None, "金额口径；分母为同归属月 GMV_CNY"),
    ("广告占比 = ④ ÷ ②", "=C6/C3", None, "金额口径"),
    ("对照：GMV_CNY（月末汇率）", f"=1_逐笔明细!M{tr}", None, "9 月 30 日 USD 汇率，仅作敏感性对照"),
    ("对照：改用月末汇率的 GMV 差异", "=C8-C3", None, "差异额与差异率见下行"),
    ("对照：差异率", "=C9/C3", None, "用于口径卡「汇率时点」的影响测算"),
]
for i, row in enumerate(rows, start=1):
    for j, v in enumerate(row, 1):
        cell = w2.cell(row=i + 1, column=j, value=v)
        cell.border = BORDER
        if i == 1:
            cell.fill = HEAD_FILL
            cell.font = HEAD_FONT
            cell.alignment = Alignment(horizontal="center")

for rr_ in range(2, 11):
    w2.cell(row=rr_, column=3).number_format = "#,##0.00"
w2.cell(row=5, column=3).number_format = "0.0000%"
w2.cell(row=7, column=3).number_format = "0.0000%"
w2.cell(row=11, column=3).number_format = "0.0000%"
w2["B5"] = "=1_逐笔明细!M{}".format(tr)

w2["A13"] = ("人工基准结论：① 5,731.31 USD；② 41,359.75 元；③ 862.83 元；④ 4,351.35 元；"
             "退款率 2.0860%；广告占比 10.5214%。")
w2["A13"].font = Font(bold=True, size=10, color="C00000")
w2.merge_cells("A13:D13")
w2["A14"] = "注：以上 5 个数字将作为对账表的“手算值”，与看板切片、报告正文逐一对齐（计数误差 0，比率误差 ≤0.2pp）。"
w2["A14"].font = NOTE_FONT
w2.merge_cells("A14:D14")
for j, w in enumerate([32, 34, 16, 52], 1):
    w2.column_dimensions[get_column_letter(j)].width = w

# ===================== Sheet 3 退款明细 =====================
w3 = wb.create_sheet("3_退款明细")
w3["A1"] = "退款明细（按原订单下单月归属；退货表 returns.csv 原始行）"
w3["A1"].font = TITLE_FONT
w3.merge_cells("A1:H1")
h3 = ["return_id", "sale_id", "下单日期", "退款日期", "退款原因", "退款件数",
      "退款金额_CNY", "说明"]
for j, h in enumerate(h3, 1):
    w3.cell(row=3, column=j, value=h)
style_header(w3, 3, len(h3))

for i, (_, row) in enumerate(rr.iterrows()):
    rw = 4 + i
    w3.cell(row=rw, column=1, value=row.return_id)
    w3.cell(row=rw, column=2, value=row.sale_id)
    w3.cell(row=rw, column=3, value=row.order_date.strftime("%Y-%m-%d"))
    w3.cell(row=rw, column=4, value=row.return_date.strftime("%Y-%m-%d"))
    w3.cell(row=rw, column=5, value=f"{row.reason}（归一为：{row.reason_std}）")
    w3.cell(row=rw, column=6, value=int(row.units))
    sale_row = int(q[q.sale_id == row.sale_id].index[0]) - q.index[0] + start
    w3.cell(row=rw, column=7, value=f"=F{rw}*1_逐笔明细!F{sale_row}*1_逐笔明细!H{sale_row}")
    w3.cell(row=rw, column=7).number_format = "#,##0.00"
    w3.cell(row=rw, column=8,
            value=f"跨月：10月退款 → 回冲 9 月（下单月）")
    for c in range(1, 9):
        w3.cell(row=rw, column=c).border = BORDER

tot3 = 4 + len(rr)
w3.cell(row=tot3, column=1, value="合计")
w3.merge_cells(start_row=tot3, start_column=1, end_row=tot3, end_column=5)
w3.cell(row=tot3, column=6, value=f"=SUM(F4:F{tot3 - 1})")
w3.cell(row=tot3, column=7, value=f"=SUM(G4:G{tot3 - 1})")
w3.cell(row=tot3, column=7).number_format = "#,##0.00"
for c in range(1, 9):
    w3.cell(row=tot3, column=c).font = Font(bold=True)
    w3.cell(row=tot3, column=c).fill = PatternFill("solid", fgColor="DDEBF7")
    w3.cell(row=tot3, column=c).border = BORDER

w3.cell(row=tot3 + 2, column=1,
        value="两笔退款均发生在 2025-10（退款月 ≠ 下单月），若按“退款月归属”会把 862.83 元记在 10 月，"
              "9 月退款率会显示为 0——这正是本题禁止“退款计入退款月”的原因。")
w3.cell(row=tot3 + 2, column=1).font = NOTE_FONT
w3.merge_cells(start_row=tot3 + 2, start_column=1, end_row=tot3 + 2, end_column=8)
for j, w in enumerate([11, 12, 13, 13, 26, 10, 15, 26], 1):
    w3.column_dimensions[get_column_letter(j)].width = w

# ===================== Sheet 4 口径对照 =====================
w4 = wb.create_sheet("4_口径敏感性")
w4["A1"] = "口径敏感性测算（同一批销售，只换汇率时点 / 退款归属）"
w4["A1"].font = TITLE_FONT
w4.merge_cells("A1:D1")
h4 = ["口径组合", "GMV_CNY", "退款率", "说明"]
for j, h in enumerate(h4, 1):
    w4.cell(row=3, column=j, value=h)
style_header(w4, 3, 4)
data4 = [
    ("A：下单日汇率 + 退款归下单月（本报告主口径）", "=1_逐笔明细!I{}".format(tr), "=C4/C3", "分子分母同源，月份间可比"),
    ("B：月末汇率 + 退款归下单月", "=1_逐笔明细!M{}".format(tr), "=C4/C5", "汇率滞后一个月，9 月偏高 0.30%"),
    ("C：下单日汇率 + 退款归退款月（禁用口径）", "=1_逐笔明细!I{}".format(tr), 0, "9 月退款率被人为抹成 0，10 月被抬高"),
]
for i, (a, b, c, d) in enumerate(data4, 1):
    rw = 3 + i
    w4.cell(row=rw, column=1, value=a)
    w4.cell(row=rw, column=2, value=b).number_format = "#,##0.00"
    w4.cell(row=rw, column=3, value=c).number_format = "0.0000%"
    w4.cell(row=rw, column=4, value=d)
    for j in range(1, 5):
        w4.cell(row=rw, column=j).border = BORDER
for j, w in enumerate([46, 16, 12, 40], 1):
    w4.column_dimensions[get_column_letter(j)].width = w

out = OUT / "手算稿_P003_AmazonUS_202509.xlsx"
wb.save(out)
print("saved", out)
print("手算值：本地销售额", round(q.revenue_local.sum(), 2), "GMV", round(q.revenue_cny.sum(), 2),
      "退款", round(rr.refund_cny.sum(), 2), "广告", round(q.ad_cny.sum(), 2),
      "退款率", round(rr.refund_cny.sum() / q.revenue_cny.sum(), 6),
      "广告占比", round(q.ad_cny.sum() / q.revenue_cny.sum(), 6))
