# -*- coding: utf-8 -*-
"""生成一页纸摘要 PDF。作者：202471029 张明扬"""
import os
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
OUT = os.path.join(ROOT, "04_报告")
SONG, HEI = "宋体", "黑体"


def run_font(r, name=SONG, size=10.5, bold=False):
    r.font.name = name; r.font.size = Pt(size); r.bold = bold
    rpr = r._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia"):
        rf.set(qn(a), name)


def P(doc, text, size=10.5, name=SONG, bold=False, align=None, space=2, indent=0, ls=1.25):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(space); pf.space_after = Pt(space); pf.line_spacing = ls
    if indent:
        pf.first_line_indent = Pt(size * 2)
    if align is not None:
        p.alignment = align
    r = p.add_run(text); run_font(r, name, size, bold)
    return p


doc = Document()
sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
sec.top_margin = Cm(1.6); sec.bottom_margin = Cm(1.4)
sec.left_margin = Cm(2.0); sec.right_margin = Cm(2.0)
doc.styles["Normal"].font.name = SONG
doc.styles["Normal"].element.rPr.rFonts.set(qn("w:eastAsia"), SONG)

P(doc, "跨境电商选品与商品生命周期分析助手｜一页纸摘要", 14, HEI, True,
  WD_ALIGN_PARAGRAPH.CENTER, 2)
P(doc, "202471029 张明扬　24 级电子商务（商务智能方向）班　题目 G", 9, SONG, False,
  WD_ALIGN_PARAGRAPH.CENTER, 4)

P(doc, "问题：三个平台 GMV 几乎持平，利润却没跟上；哪些商品该加码、哪些该清仓，有限广告预算投到哪个平台和品类？", 9.2, SONG, False, None, 2)
P(doc, "一句话结论：三个平台 GMV 几乎持平但利润分层；该做的不是“多投广告”，而是“按生命周期调结构、按库存清尾货”。",
  10.4, HEI, True, None, 3, indent=0)

P(doc, "一、方法：口径三件事（决定结论对错）", 9.8, HEI, True, None, 2)
P(doc, "· 数据：三平台 18 个月共 6,725 条订单（+953 条增量）、402 条退货、2,367 行日汇率、720 行库存快照，清洗未删任何一行。", 9.4)
P(doc, "· 汇率用下单日逐笔折算（不用月末、更不用最新）：全期 1,338.63 万元，改月末差 −0.30%；2027-01 单月差 5.34%。", 9.4)
P(doc, "· 退款归原订单下单月：402 条中 67.16% 跨月、平均滞后 22.4 天，按退款月记账单月最大偏 2.97pp（全期只差 0.13pp，最易被忽略）。", 9.4)
P(doc, "· P005 与 P005B 四项主数据全同、单价差 0.38%，判定同款异码并合并，否则一个中游 SKU 会被当滞销品清掉（差 19.9 万元净 GMV）。", 9.4)
P(doc, "· 在途库存不计入可用：计入会让周转中位数 64→86 天，并把 P026（在手 2 件/在途 35 件）从“断货”误判为“充足”。", 9.4)

P(doc, "二、关键发现 1：全期画像（2025-06—2026-11，v1）", 9.8, HEI, True, None, 2)
P(doc, "GMV 1,338.63 万元｜净 GMV 1,289.51 万元｜退款率 3.67%｜广告占比 6.19%｜销量 74,338 件｜毛利率 59.60%。", 9.4)
P(doc, "平台：GMV 446.71 / 442.95 / 448.97 万元（极差 1.4%），但扣广告净利率 53.21% / 54.58% / 51.75%，广告占比 6.17% / 4.69% / 7.68%。", 9.4)
P(doc, "生命周期：成长期 23、成熟期 13、衰退期 24、导入期 0；衰退期贡献 39.8% GMV，近 3 月销量环比 −33.3%。", 9.4)
P(doc, "决策（180 个平台×商品）：加码 10、收割 5、维持 34、观察 55、清仓 76；周转 >90 天 11 个 SKU、占用成本 19.46 万元。", 9.4)

P(doc, "三、关键发现 2：五条洞察（均附证伪条件）", 9.8, HEI, True, None, 2)
P(doc, "I1 平台效率分层：分层到品类后 TikTok 广告占比仍全部最高（6.64%—9.11%），压到 Shopee 水平可释放约 13.4 万元。", 9.4)
P(doc, "I2 商品管道断档：60 个 SKU 无导入期（最晚上架已 18.6 个月），按 −10%/季 外推，一年缺口约 183 万元。", 9.4)
P(doc, "I3 退款跨期：必须归下单月；v2 退款率“降至”2.92% 是截断假象（分子未变、分母 +344 万元）。", 9.4)
P(doc, "I4 广告不是杠杆：corr(广告额环比, 下月 GMV 环比)=−0.179（同期 +0.593），假设被推翻；改为把宠物用品 30% 预算迁至户外露营（ROI 13.25→17.57，增量上限 21.2 万元）。", 9.4)
P(doc, "I5 同款异码：合并后名次 47—56→30—32；P005 在 TikTok 广告占比仍 16.1%，应降投而非清仓。", 9.4)

P(doc, "四、变更响应（第三步）", 9.8, HEI, True, None, 2)
P(doc, "增量期 953 条（仅 TikTok）：GMV 1,682.68 万元、结构判断减弱但品类结论不变；GBP 单月 +11.0% 使 2027-01 高估 5.34%，排名最大变动 2 名、无跨档；退款口径调整对主口径无影响。六条结论：3 条加强、2 条减弱不反转、1 条不变。", 9.4)

P(doc, "五、建议：九十天动作", 9.8, HEI, True, None, 2)
P(doc, "清仓 9 个高周转 SKU（释放约 15 万元）→ 广告迁移 30% → TikTok 广告压至 5% 内（释放 13.4 万元）→ 建编码映射表 → 上新 6 个新品（户外、健身）。", 9.4)

P(doc, "六、限制", 9.8, HEI, True, None, 2)
P(doc, "成本仅含 CIF，毛利率偏高；20 个 SKU 无库存快照；平台采集受 robots.txt 限制改用欧洲站样本；生命周期阈值为经验值。", 9.4)
P(doc, "交付：01_数据 / 02_分析 / 03_应用（看板）/ 04_报告 / 05_演示 / 06_过程，根目录 README 与 AI使用记录；六步命令可一键复现。", 9, SONG, False, None, 6)

doc.save(os.path.join(OUT, "一页纸摘要.docx"))
print("saved")
