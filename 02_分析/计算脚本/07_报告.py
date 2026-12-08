# -*- coding: utf-8 -*-
"""
生成期末大作业分析报告（docx）。作者：202471029 张明扬
用法：python3 07_报告.py            # 生成 docx（目录页码留占位）
      改 TOC_PAGES 后重跑，得到带正确页码的版本
"""
import json, os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
FIG = os.path.join(ROOT, "图表")
OUT = os.path.join(ROOT, "04_报告")
os.makedirs(OUT, exist_ok=True)

SONG, HEI = "宋体", "黑体"

# 目录页码（第二轮由外部传入；缺省为占位）
TOC_PAGES = {}
_p = os.path.join(ROOT, "02_分析", "计算脚本", "toc_pages.json")
if os.path.exists(_p):
    TOC_PAGES = json.load(open(_p, encoding="utf-8"))


def set_font(run, name=SONG, size=12, bold=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts"); rpr.append(rf)
    rf.set(qn("w:ascii"), name); rf.set(qn("w:hAnsi"), name); rf.set(qn("w:eastAsia"), name)
    if color:
        run.font.color.rgb = RGBColor(*color)


def para(doc, text="", size=12, name=SONG, bold=False, indent=True, align=None,
         spacing=1.36, before=0, after=0, first_line=2):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = spacing
    pf.space_before = Pt(before); pf.space_after = Pt(after)
    if indent and first_line:
        pf.first_line_indent = Pt(size * first_line)
    if align is not None:
        p.alignment = align
    if text:
        r = p.add_run(text); set_font(r, name, size, bold)
    return p


def h1(doc, text, num=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(9); pf.space_after = Pt(3); pf.line_spacing = 1.36
    pf.keep_with_next = True
    r = p.add_run((num + "　" if num else "") + text)
    set_font(r, HEI, 14, True)
    return p


def h2(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(5); pf.space_after = Pt(2); pf.line_spacing = 1.36
    pf.keep_with_next = True
    r = p.add_run(text); set_font(r, HEI, 12, True)
    return p


def h3(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(3); pf.space_after = Pt(1); pf.line_spacing = 1.36
    pf.first_line_indent = Pt(24); pf.keep_with_next = True
    r = p.add_run(text); set_font(r, SONG, 12, True)
    return p


def figure(doc, path, caption, width=9.4):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4); p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(path, width=Cm(width))
    c = doc.add_paragraph(); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.paragraph_format.space_after = Pt(6); c.paragraph_format.line_spacing = 1.1
    r = c.add_run(caption); set_font(r, SONG, 10.5)


def _border(cell, edge, sz=8):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders"); tcPr.append(borders)
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), "single"); el.set(qn("w:sz"), str(sz))
    el.set(qn("w:space"), "0"); el.set(qn("w:color"), "000000")
    borders.append(el)


def table(doc, header, rows, caption=None, widths=None, size=9.5, align_right_cols=()):
    if caption:
        c = doc.add_paragraph(); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
        c.paragraph_format.space_before = Pt(6); c.paragraph_format.space_after = Pt(2)
        c.paragraph_format.keep_with_next = True
        r = c.add_run(caption); set_font(r, SONG, 10.5)
    t = doc.add_table(rows=1, cols=len(header))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = True
    hdr = t.rows[0].cells
    for i, h in enumerate(header):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        r = p.add_run(h); set_font(r, HEI, size, True)
        _border(hdr[i], "bottom", 10)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(1); p.paragraph_format.space_after = Pt(1)
            if i in align_right_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r = p.add_run(str(v)); set_font(r, SONG, size)
    # 三线：主表上下框线
    first, last = t.rows[0], t.rows[-1]
    for c in first.cells:
        _border(c, "top", 12)
    for c in last.cells:
        _border(c, "bottom", 12)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(); set_font(r, SONG, 9)
    fld = OxmlElement("w:fldSimple"); fld.set(qn("w:instr"), "PAGE")
    r._r.addnext(fld)


doc = Document()
sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
sec.top_margin = Cm(2.3); sec.bottom_margin = Cm(2.3)
sec.left_margin = Cm(3.0); sec.right_margin = Cm(3.0)
style = doc.styles["Normal"]
style.font.name = SONG; style.font.size = Pt(12)
style.element.rPr.rFonts.set(qn("w:eastAsia"), SONG)
add_page_number_footer(sec)

# ================= 封面（大连财经学院标准封面） =================
LOGO = os.path.join(OUT, "assets", "校名.jpeg")
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(0); p.paragraph_format.space_after = Pt(16)
p.add_run().add_picture(LOGO, width=Cm(10.16))

para(doc, "2026— 2027学年（1）学期", 14, HEI, False, indent=False,
     align=WD_ALIGN_PARAGRAPH.CENTER, spacing=1.3, after=10)

para(doc, "大作业名称：题目G　跨境电商选品与商品生命周期分析助手", 14, HEI, True, indent=False,
     align=WD_ALIGN_PARAGRAPH.CENTER, spacing=1.3, after=16)

# 信息栏：下划线对齐（制表位 + 下划线空格）
info = [("姓　　名", "张明扬"), ("年　　级", "24级"), ("专业班级", "24级电商（商务智能方向）班"),
        ("学　　号", "202471029"), ("指导教师", "孙智广")]
for k, v in info:
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.8
    r = p.add_run(f"{k}："); set_font(r, HEI, 14)
    r2 = p.add_run(v if v else "　　　　　　　　　")
    set_font(r2, HEI, 14)
    r2.underline = True

# 评分表（封面，按老师模板：评分标准/各项标准满分/学生得分/总分）
tbl = doc.add_table(rows=1, cols=4)
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
tbl.autofit = False
for i, w in enumerate([7.6, 2.8, 2.7, 1.9]):
    tbl.columns[i].width = Cm(w)

hdr = ["评分标准", "各项标准满分", "学生得分", "总分"]
for i, h in enumerate(hdr):
    c = tbl.rows[0].cells[i]; c.text = ""; c.width = Cm([7.6, 2.8, 2.7, 1.9][i])
    pp = c.paragraphs[0]; pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pp.paragraph_format.line_spacing = 1.0
    pp.paragraph_format.space_before = Pt(3); pp.paragraph_format.space_after = Pt(3)
    rr = pp.add_run(h[:5] if h == "各项标准满分" else h); set_font(rr, HEI, 10.5, True)
    if h == "各项标准满分":
        rr.add_break(); r2 = pp.add_run("分"); set_font(r2, HEI, 10.5, True)
    _border(c, "top", 12); _border(c, "bottom", 8); _border(c, "left", 8); _border(c, "right", 8)

rows = [("数据/文档预处理", "15"), ("规则/口径设计", "15"), ("应用实现与调优", "25"),
        ("评测与分析", "20"), ("报告结构与表达", "15"), ("创新性与业务价值", "10")]
for name, full in rows:
    cells = tbl.add_row().cells
    for i, v in enumerate([name, full, "", ""]):
        cells[i].text = ""; cells[i].width = Cm([7.6, 2.8, 2.7, 1.9][i])
        pp = cells[i].paragraphs[0]; pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pp.paragraph_format.line_spacing = 1.0
        pp.paragraph_format.space_before = Pt(3); pp.paragraph_format.space_after = Pt(3)
        rr = pp.add_run(v); set_font(rr, SONG, 10.5)
        _border(cells[i], "bottom", 8); _border(cells[i], "left", 8); _border(cells[i], "right", 8)

# 备注行：备注 | 同一说明（占两列）| 总分列
cells = tbl.add_row().cells
for i, v in enumerate(["备注", "如有大段抄袭或雷同文章均为不合格", "如有大段抄袭或雷同文章均为不合格", ""]):
    cells[i].text = ""; cells[i].width = Cm([6.4, 3.1, 3.1, 2.4][i])
    pp = cells[i].paragraphs[0]; pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pp.paragraph_format.line_spacing = 1.0
    rr = pp.add_run(v); set_font(rr, SONG, 8)
    _border(cells[i], "left", 8); _border(cells[i], "right", 8)
cells[0].paragraphs[0].runs[0].font.size = Pt(10.5)
tbl.rows[-1].height = Cm(2.6)
for c in tbl.rows[-1].cells:
    _border(c, "bottom", 12); _border(c, "left", 8); _border(c, "right", 8)

p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(8)
r = p.add_run("注：评分标准和各项标准满分仅供教师参考"); set_font(r, SONG, 9)

doc.add_page_break()

# ================= 目录 =================
para(doc, "目　　录", 16, HEI, True, indent=False, align=WD_ALIGN_PARAGRAPH.CENTER,
     spacing=1.5, after=10)
TOC = [
    ("一、总体介绍", 0),
    ("（一）本次项目背景及目的", 1),
    ("（二）数据介绍", 1),
    ("（三）技术说明", 1),
    ("二、数据分析", 0),
    ("（一）数据观察", 1),
    ("1. 准备数据分析环境", 2),
    ("2. 读入销售、商品、汇率、库存与退货五张表", 2),
    ("3. 检查数据（Amazon-US、2025 年 9 月、P003 人工基准）", 2),
    ("（二）数据清洗", 1),
    ("1. 重复数据处理（sale_id 唯一性校验）", 2),
    ("2. 空值与断货处理（销量为 0 的核对）", 2),
    ("3. 异常值处理与同款异码合并", 2),
    ("（三）数据分析", 1),
    ("1. 汇率折算、退款归属与广告占比", 2),
    ("2. 选品看板与 5 条洞察", 2),
    ("三、数据可视化", 0),
    ("（一）配置可视化环境", 1),
    ("（二）绘图设置与图表输出", 1),
    ("四、运行结果及总结分析", 0),
    ("（一）三个管理问题的回答", 1),
    ("（二）5 条洞察与证据链", 1),
    ("（三）变更响应与结论稳定性", 1),
    ("（四）局限与后续", 1),
    ("五、感想及体会", 0),
    ("附录　交付清单与复现方式", 0),
]
for title, lvl in TOC:
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(0); pf.space_after = Pt(0)
    pf.tab_stops.add_tab_stop(Cm(14.0), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    if lvl:
        pf.left_indent = Cm(0.7 * lvl)
    size = 11 if lvl == 0 else (10 if lvl == 1 else 9.5)
    r = p.add_run(title); set_font(r, SONG, size, False)
    pg = TOC_PAGES.get(title, "")
    r2 = p.add_run("\t" + str(pg)); set_font(r2, SONG, size, False)

doc.add_page_break()

# ================= 正文标题 =================
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(4)
r = p.add_run("题目G：跨境电商选品与商品生命周期分析助手"); set_font(r, HEI, 16, True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(10)
r = p.add_run("——基于三平台 18 个月订单数据的口径设计、选品评分与决策落地"); set_font(r, SONG, 12)

# ================= 一、总体介绍 =================
h1(doc, "总体介绍", "一")

h2(doc, "（一）本次项目背景及目的")
para(doc, "澜途出海是一家做家居与户外用品的跨境电商，商品销往 Amazon-US、Shopee-SG、TikTokShop-UK 三个平台，"
          "以本地币种（美元、新加坡元、英镑）结算。管理层的焦虑很具体：报表上销售额一直在涨，利润没跟上；"
          "有的商品刚上架就冲进爆款榜，两个月后又迅速消失；同一款商品在不同平台的名字和编码都不一样，"
          "没人说得清到底哪个 SKU 真正赚钱。三个平台各报各的数：Amazon 说自己是销量主力，TikTok 说增长最快，Shopee 说利润最高——"
          "谁都没错，但没人说清钱该往哪里放。")
para(doc, "作为企业的数据分析师，本项目的目标是把“卖了多少”变成“该怎么做”，回答三个管理问题：哪些商品值得继续加码、"
          "哪些该清仓；有限的广告预算应投向哪个平台与品类；三个平台到底是“均衡”还是“有人在补贴谁”。"
          "按题目要求分三步推进：S1 取 Amazon-US、2025 年 9 月、P003 手算四个基准数字，固化 8 张口径卡 v1，"
          "并在平台公开页面采集不少于 5 个同类商品的价格与评分；S2 完成清洗与选品看板，输出 5 条带证伪条件的洞察，"
          "并检验 3 条假设；S3 响应变更单（补充 TikTok 新时段数据、汇率单月波动超 8%、退款归属调整），输出结论稳定性表。")
para(doc, "题目划了五条红线（汇率时点、退款归属、同款异码、证据链、过程留痕），本报告的结构即按这五道防线安排。")

h2(doc, "（二）数据介绍")
para(doc, "数据来自材料包 01_题目素材包/题目G_…/90_原始数据，共五张表；第三步另附 TikTok 增量销售与增量汇率两张表。"
          "销售区间为 2025-06-01 至 2026-11-30（18 个月），增量期覆盖 2026-12-01 至 2027-02-28。")

table(doc,
      ["数据表", "行数", "粒度", "主要字段与用途"],
      [["products.csv", "61", "一 SKU 一行", "cost_cny 算毛利；list_price_cny 判同款异码；launch_date 算月龄"],
       ["sales_daily.csv", "5,772", "一行一笔销售", "date 定汇率与归属月；revenue_local 为平台口径；units 可能为 0"],
       ["fx_rates.csv", "2,097", "一日一币种", "三币种中间价，2025-01-01 起，缺失 0 天"],
       ["inventory.csv", "720", "一月一 SKU", "on_hand 在手、in_transit 在途；仅覆盖 P001—P040"],
       ["returns.csv", "402", "一行一笔退货", "经 sale_id 关联销售；return_date 晚 1—45 天"],
       ["sales_daily_tiktok_ext.csv", "953", "增量期销售", "2026-12—2027-02，仅 TikTokShop-UK"],
       ["fx_rates_ext.csv", "270", "增量期汇率", "同期三币种，与销售日逐日匹配"]],
      caption="表 1　数据清单（行数不含表头）", size=9)

h2(doc, "（三）技术说明")
para(doc, "核心思路对应课程第 5 课表格清洗、第 6 课自然语言数据分析、第 7 课 BI 口径卡与经营报告、第 13 课 AI IDE 生成单文件应用。"
          "实现工具为 Python 3.12（pandas 2.2.3 做清洗与计算、matplotlib 3.11 出图）、原生 HTML+SVG+JS 生成单文件看板、"
          "openpyxl 生成手算工作簿、python-docx 生成报告；图表与看板均用脚本一键复现，不手改图。"
          "按题目允许，也可用 Excel/WPS 或 BI 工具等价实现，本方案选择脚本化是为了“可复现、可追溯”：任一数字都能追到具体字段与口径。"
          "以历史数据分析与决策支持为主，不做实时接入与线上部署；平台采集合规进行，不采集需登录的付费数据、不记录个人信息。")

# ================= 二、数据分析 =================
h1(doc, "数据分析", "二")

h2(doc, "（一）数据观察")
h3(doc, "1. 准备数据分析环境")
para(doc, "环境准备要求“一次读取、可重复、多币种可分组”。方案：以脚本目录为根，用相对路径读七张表（原五张 + 增量两张），"
          "统一解析日期与金额、保留原币种；读后打印行数与日期区间并与《数据说明》核对——本次为 61 / 5,772 / 2,097 / 720 / 402 / 953 / 270 行，"
          "全部一致，重跑两次结果相同。三平台分别对应 USD、SGD、GBP，无混币记录。")

h3(doc, "2. 读入销售、商品、汇率、库存与退货五张表")
para(doc, "关联校验做了三件事。第一，主键唯一性：sale_id 共 6,725 条（5,772 + 953），重复 0 条，全字段重复同样为 0。"
          "第二，退货可回溯：402 条退货全部能通过 sale_id 找到原销售记录，关联成功率 100%；其中 270 条（67.16%）"
          "退款月与下单月不同，104 条（25.87%）跨季，平均滞后 22.4 天、最长 45 天——这说明“退款归属”不是细节而是主口径。"
          "第三，汇率覆盖：2025-01-01 至 2027-02-28 共 789 天，三币种各 789 条，缺失 0 天；销售日全部落在覆盖区间内，"
          "因此不存在“按最近汇率填充”的隐式处理。")

h3(doc, "3. 检查数据（Amazon-US、2025 年 9 月、P003 人工基准）")
para(doc, "3.1 统计重复数据与销量为 0 的记录。重复记录为 0；但存在 126 组“同日、同平台、同商品、多行”的记录，"
          "核对后单价不同且可分别退货，判定为当日拆单予以保留（按去重会抹掉 1.9% 销售额）。"
          "销量为 0 的记录共 62 条，逐条与库存快照核对后分三类：①投放未转化，P012 在 2026-03-01/16/17 三条，"
          "最近快照在手 180 件、当日有广告花费（8.80/17.67/21.58 本币）却零收入，且前后一周均有正常成交，排除断货；"
          "②上架未起量，增量期 59 条，广告费为 0、库存充足，集中于 2026-12 铺货首月；③漏记，S002882 零销量却发生 1 件退货"
          "（R0226），说明该条实际有成交，只是销量被记成了 0。")
para(doc, "3.2 核对币种与汇率覆盖、同款异码。币种覆盖表显示三平台币种固定、无跨币种混记，汇率逐日覆盖、无缺失。"
          "同款异码候选按“名称 + 品类 + 成本 + 售价”四项一致性筛选，得到 1 组：P005 与 P005B。"
          "四项全部一致（商品户外露营-5、户外露营、47.77 元、86.09 元），另做两项分布检验：折算单价均值 87.30 对 86.97"
          "（相对差 0.38%）、中位数 87.44 对 86.81；退款率 3.1% 对 2.9%。判定为同一款货的两个编码，"
          "判定依据写入映射表，不凭感觉合并。")

h2(doc, "（二）数据清洗")
h3(doc, "1. 重复数据处理（sale_id 唯一性校验）")
para(doc, "按 sale_id 校验唯一性，删除条数为 0，因此各平台销量与 GMV 在去重前后完全一致（差额可复算为 0）。"
          "为防“看似重复”的拆单被误删，脚本额外输出 126 组同日同商品多行的明细（单价、件数、广告费），供人工确认；"
          "确认结论是“独立成交、分别可退”，保留而不合并。")

h3(doc, "2. 空值与断货处理（销量为 0 的核对）")
para(doc, "空值只出现在非必需字段（如退货原因个别为空），金额与数量字段无空值。销量为 0 的 62 条按上一节分三类打标："
          "zero_type 取“投放未转化 / 上架未起量 / 漏记”。处理原则是**不删行、不填值**：这三类都保留在分母里，"
          "但在生命周期判断中区别对待——投放未转化计入“真实需求为零”，上架未起量在计算月龄与增长率时按“未满月”剔除，"
          "漏记则按原单单价补记退款（见下节），避免把记录错误当成需求消失。")

h3(doc, "3. 异常值处理与同款异码合并")
para(doc, "异常值处理有两处。其一，退货件数大于原单件数：R0226 关联的 S002882 原单 units = 0，若“封顶为原单件数”，这笔真实退款会变成 0 元被抹掉；"
          "本方案改为按原单单价计入并打 `ex_flag = 件数超原单`，全表仅此 1 条。其二，“七天无理由”“质量问题”两条异形表述分别归入“不喜欢”“质量”。"
          "同款异码合并按 3.2 的判定执行：P005B 的全部销售与退货记录映射到 P005，商品数 61→60，"
          "**不丢失任一编码的记录**（原编码字段保留，可回溯）；未发现其他候选，故无“未合并但需说明”的编码。"
          "清洗后各表行数：销售 6,725、退货 402、商品 60（主编码）、汇率 2,367、库存 720，与原始一致。")

h2(doc, "（三）数据分析")
h3(doc, "1. 汇率折算、退款归属与广告占比")
para(doc, "三个口径决定所有数字。汇率用**下单日逐笔折算**：交易发生在哪天，人民币价值就由那天汇率决定；月末汇率会让 9 月 5 日的订单承担 25 天"
          "与交易无关的汇兑。改月末口径后全期 GMV 由 1,338.63 万元变为 1,334.57 万元（−0.30%），P003 2025-09 由 41,359.75 元变为 41,477.49 元（+0.28%）。退款归**原订单下单月**：退款是原销售的减项，"
          "且 67.16% 的退款跨月；若按退款月记账，2026 年 10 月的退款率会比真实水平高 2.97 个百分点（全期只差 0.13pp，"
          "因为跨月退款在长窗口里前后抵消，这正是最容易忽略的地方）。广告占比 = 广告费_CNY ÷ GMV_CNY，同口径同时点。")
para(doc, "8 张口径卡以“备选—选择—理由—代价—影响幅度”固化在 02_分析/指标口径卡.csv，表 2 摘出四条关键口径。")

table(doc,
      ["口径", "备选", "选择", "量化影响"],
      [["汇率时点", "下单日 / 月末 / 最新", "下单日逐笔", "全期 −0.30%；单月最大 5.34%"],
       ["退款归属", "退款月 / 下单月", "下单月", "全期 −0.13pp；单月最大 2.97pp"],
       ["同款异码", "独立 / 合并", "合并 P005B→P005", "名次 47—56→30—32；保住 19.9 万元"],
       ["在途库存", "计入 / 不计入", "不计入可用", "周转中位数 64→86 天（+34.5%）"]],
      caption="表 2　四条关键口径及其影响（完整 8 张见指标口径卡.csv、决策日志 D01—D08）", size=9)

para(doc, "人工基准与三方对账：P003 / Amazon-US / 2025-09 共 9 笔订单（S005764—S005772），逐笔乘当日汇率加总得"
          "本地销售额 5,731.31 美元、GMV 41,359.75 元；两笔退款（R0401 两件、R0402 一件）均在 10 月发生、按规则归 9 月，"
          "退款 862.83 元、退款率 2.0860%；广告 4,351.35 元、占比 10.5214%。手算（Excel 逐笔公式）、看板（Python 聚合）、"
          "报告三处差异均为 0.00，比率差 0.0000pp（要求 ≤0.2pp）。")

table(doc,
      ["指标", "手算值", "看板值", "报告值", "差异"],
      [["本地销售额（USD）", "5,731.31", "5,731.31", "5,731.31", "0.00"],
       ["GMV_CNY（元）", "41,359.75", "41,359.75", "41,359.75", "0.00"],
       ["退款金额（元）", "862.83", "862.83", "862.83", "0.00"],
       ["退款率", "2.0860%", "2.0860%", "2.09%", "0.0000pp"],
       ["广告花费（元）", "4,351.35", "4,351.35", "4,351.35", "0.00"],
       ["广告占比", "10.5207%", "10.5207%", "10.52%", "0.0000pp"]],
      caption="表 3　P003 切片三方对账（计数误差 0、比率误差 ≤0.2pp）", size=9, align_right_cols=(1, 2, 3, 4))

h3(doc, "2. 选品看板与 5 条洞察")
para(doc, "看板为单文件 HTML（252 KB，无 CDN、无框架），内嵌 2,878 行“月度×平台×SKU”唯一事实表，因此看板、图表与报告同源。"
          "四类筛选（平台 / 品类 / 时间 / 生命周期阶段）可任意组合联动，6 图 + 1 表随筛选实时重算，并可导出当前切片 CSV。"
          "生命周期用 CF 组合法：g = 近 3 月月均销量 ÷ 前 3 月月均销量 − 1，p = 近 3 月均销量 ÷ 峰值 3 月均销量；"
          "月龄 < 9 个月为导入期，g ≥ 10% 且 p ≥ 40% 为成长期，g ≤ −10% 或 p < 30% 为衰退期，其余成熟期。"
          "之所以不用“月龄法”，是因为全部 SKU 上架均已超 18.6 个月，按月龄会把 43 个 SKU 一律判成衰退期。")
para(doc, "看板自检：Chromium 无头渲染，pageerror 计数为 0，各图容器无 NaN；任选切片（Shopee-SG × 宠物用品）"
          "得 GMV 73.3 万元、退款率 2.18%、广告占比 5.41%、销量 4,668 件，与 Python 切片逐项一致。"
          "5 条洞察在第四部分逐条展开，均附证伪条件，其中 2 条非显而易见（商品管道断档、同款异码误清仓），"
          "1 条假设（广告是增长杠杆）被数据推翻并如实保留。")
para(doc, "评分卡权重做过多方案对比：现行 25/25/20/15/15 之外，另算等权、利润优先（15/40/20/15/10）、"
          "增长优先（15/20/40/15/10）三套方案，180 个组合的排名 Spearman 为 0.989、0.927、0.877，加码名单重合 14/15、13/15、"
          "10/15，清仓重合 46/49、40/49、39/49（见 06_过程/权重敏感性_方案清单.csv）；加码与清仓的主体判断不随权重漂移，故沿用现行权重。")
para(doc, "全期画像（2025-06—2026-11，v1）：GMV 1,338.63 万元、净 GMV 1,289.51 万元、退款 49.12 万元（3.67%）、"
          "广告 82.83 万元（6.19%）、销量 74,338 件、毛利 768.57 万元（59.60%）。")

# ================= 三、数据可视化 =================
h1(doc, "数据可视化", "三")

h2(doc, "（一）配置可视化环境")
para(doc, "可视化用 matplotlib（静态图）与原生 SVG（看板）两套。中文显示通过 font_manager 显式注册 "
          "NotoSansCJK-Regular.ttc，并设置 `axes.unicode_minus=False` 保证负号不乱码；金额统一为人民币、"
          "百分比保留一位小数、时间范围为 2025-06—2026-11（v1），所有图注注明汇率时点为“下单日汇率”。"
          "输入为折算后的汇总表（汇总_平台.csv、汇总_品类.csv、生命周期阶段.csv、选品评分卡.csv），"
          "输出为 6 张 PNG（160 dpi、宽 1,800—2,100 px）与看板内联 SVG。")

h2(doc, "（二）绘图设置与图表输出")
para(doc, "题目 13 条图表要求逐条落地如下（表 4），6 张图按出现顺序编号，与文件、报告图注一一对应。")

table(doc,
      ["#", "要求", "本方案做法"],
      [["1", "内容：三平台 GMV、生命周期分布、退款率与广告占比", "图 1—图 6，三张必含图分别为图 1、图 2、图 4"],
       ["2", "口径一致、图注写汇率时点", "全部为下单日汇率折算的人民币，图注首句即注明"],
       ["3", "坐标轴与单位清晰", "纵轴统一“万元 / % / 件”，右轴单独标注百分比"],
       ["4", "标题与口径、时间范围", "每图有标题，图注写“2025-06—2026-11，下单日汇率”"],
       ["5", "数据与结果表一致、可回溯", "图源为中间结果 CSV，任一点可回到明细行"],
       ["6", "中文与符号不乱码", "注册中文字体、关闭 unicode_minus，逐张目视校验"],
       ["7", "PNG/SVG、≥150 dpi、宽 ≥1200 px", "PNG 160 dpi、宽 1,800—2,100 px"],
       ["8", "配色统一、关键结论标注", "平台用固定三色；图 1 标净 GMV、图 2 标“本期无导入期样本”"],
       ["9", "文件按“图N_图名”命名", "图表/ 下 6 个文件，报告内按出现顺序编号"],
       ["10", "脚本生成、可复现", "04_图表.py 一键重跑，结果一致"],
       ["11", "图注 1—2 句、说明支持哪条结论", "每条图注末尾标“支持结论 I1/I2/I3…”"],
       ["12", "局限标注", "图 4 注“增量期退款率中断因无回传”，图 6 注“20 个 SKU 无库存快照”"],
       ["13", "不得复制他人成品图", "全部由本项目脚本从原始数据生成"]],
      caption="表 4　图表 13 条要求的落实情况", size=8.5)

figure(doc, os.path.join(FIG, "三平台GMV与净GMV对比.png"),
       "图 1　三平台 GMV 与净 GMV（2025-06—2026-11，下单日汇率；顶部浅色为退款）。支持结论 I1：规模几乎持平，差异在退款与广告")

figure(doc, os.path.join(FIG, "商品生命周期阶段分布.png"),
       "图 2　五品类的生命周期阶段分布（左）与各阶段净 GMV 占比（右）。支持结论 I2：无导入期样本，衰退期贡献 39.8% GMV")

figure(doc, os.path.join(FIG, "选品决策矩阵.png"),
       "图 3　选品决策矩阵（横轴评分、纵轴增长率、气泡为净 GMV）。支持结论：高分但衰退的商品应“收割”而非“加码”")

figure(doc, os.path.join(FIG, "月度GMV与退款率走势.png"),
       "图 4　月度净 GMV 与退款率（退款率在增量期中断，因该期无退货回传）。支持结论 I3：口径不统一时月度比较无意义")

figure(doc, os.path.join(FIG, "平台品类GMV热力图.png"),
       "图 5　平台×品类 GMV 热力图（万元）。支持结论 I1（TikTok 单位流量最贵）与 I4（品类间效率差大于平台间差异）")

figure(doc, os.path.join(FIG, "退款率与广告占比对比.png"),
       "图 6　各品类×平台退款率（左）与广告占比（右），双面板独立纵轴。支持结论：同一品类的退款率与广告强度随站点大幅变化")

# ================= 四、运行结果及总结分析 =================
h1(doc, "运行结果及总结分析", "四")

h2(doc, "（一）三个管理问题的回答")
para(doc, "把评分（规模、盈利、增长、退款质量、广告效率，权重 25/25/20/15/15）、生命周期与库存三者叠加，"
          "对 180 个“平台×商品”组合给出决策：加码 10、收割 5、维持 34、观察 55、清仓 76。"
          "若只用“评分 ≥ 75 即加码”，加码会变成 15 个，其中 5 个是衰退期商品（P031、P034、P014、P004×2），方向与数据相反。"
          "库存只看 40 个有快照的 SKU：周转超 90 天 11 个、占用成本 18.86 万元，最长 P029 240.3 天。")
para(doc, "第一问“哪些加码、哪些清仓”：加码集中在成长期且广告效率高的组合（Shopee 的 P059、P002、P046 等）；清仓集中在衰退期且周转 >120 天的 9 个 SKU"
          "（P029、P036、P013、P018 等），释放成本约 15 万元。"
          "第二问“广告投向”：不是加总额，而是调结构——TikTok 广告占比 7.68%（最贵）、Shopee 4.69%（最优），"
          "把 TikTok 压到 Shopee 水平可释放约 13.4 万元；品类上将宠物用品 30% 预算（约 4.91 万元）迁至户外露营，"
          "按当前 ROI（13.25→17.57）线性估算净 GMV 增量上限约 21.2 万元。"
          "第三问“是否均衡”：GMV 极差仅 1.4%，但扣广告净利率 53.21% / 54.58% / 51.75%、ROI 15.60 / 20.63 / 12.49，"
          "分层真实存在，差异全在流量成本而非价格（三平台毛利率均在 59.5% 左右）。")

h2(doc, "（二）5 条洞察与证据链")
para(doc, "I1 平台“表面均衡、实则效率分层”。证据：GMV 446.71/442.95/448.97 万元，净利率差 2.83pp，广告占比 6.17%/4.69%/7.68%；"
          "分层到品类后，TikTok 广告占比在 5 个品类中全部最高（6.64%—9.11%）、Shopee 全部最低（4.19%—5.41%），"
          "排除“品类结构导致差异”。行动：压 TikTok 广告强度、预算回归 Shopee 与 Amazon。"
          "证伪条件：若分品类后 TikTok 不再最高，则结论反转为“平台无效率差”——已检验，结论加强。")
para(doc, "I2 商品管道断档（非显而易见）。60 个 SKU 无导入期，最晚上架 P024 已 18.6 个月，增量期 953 条无新编码；"
          "衰退期 24 个贡献 39.8% GMV（532.6 万元），近 3 月销量环比 −33.3%（成长期 +53.8%、成熟期 −0.7%）。"
          "按 −10%/季 保守外推，一年后降至约 349 万元、缺口 183 万元。行动：Q1 上新 6 个，优先复制户外与健身。"
          "证伪条件：launch_date 非全量或增量期出现新编码则不成立——已核查无新编码，但模拟数据只能说明“本窗口无新品样本”。")
para(doc, "I3 退款必须归下单月。证据：67.16% 跨月、平均滞后 22.4 天；按退款月记账，2026-10 偏高 2.97pp、2026-04 偏高 2.91pp、"
          "2026-09 偏低 1.67pp；全期只差 0.13pp 是因为互相抵消。它还能识破假改善：v2 全量退款率 2.92%（低于 v1 的 3.67%），"
          "实为增量期 0 条退货回传、分母多 344 万元的算术假象；同窗口三个月比，下单月口径 4.29%、退款月口径 4.60%，方向相反。"
          "证伪条件：若退款平均滞后 <7 天，影响可忽略——已检验（22.4 天），成立。")
para(doc, "I4 广告不是增长杠杆（假设被推翻）。原假设“加大广告→次月 GMV 上升”，用 240 个面板点检验得 corr(广告额环比_t, GMV 环比_t+1) = −0.179，"
          "同期相关 +0.593：广告跟随销量、不领先销量。过程中还踩过一个坑——用“广告占比”与“GMV 环比”求相关得 −0.31，"
          "那是分母含 GMV 的伪相关。修正后的建议是调结构（见第一问）。证伪条件：加投后 ROI 下降超 20% 则迁移无效，需“加投后”数据，本数据无法提供。")
para(doc, "I5 同款异码不合并会误清仓（非显而易见）。分开看 P005 与 P005B 各排 47—56 名（共 61），属尾部；合并后净 GMV 19.94 万元、"
          "名次 30—32 名，属“中游、降广告后可留”。判定依据是四项一致性 + 两项分布检验（单价差 0.38%、退款率差 0.2pp）。"
          "合并还暴露管理问题：两套编码对应两套广告计划互相抬价，P005 在 TikTok 的广告占比仍达 16.1%。"
          "证伪条件：两码若在退货率、评分或价格弹性上有系统差异则应视为独立 SKU——已检验，不成立。")

h2(doc, "（三）变更响应与结论稳定性")
para(doc, "变更一，补 TikTok 2026-12—2027-02 共 953 条：GMV 升至 1,682.68 万元、TikTok 占比 47.1%（该期仅它有数据，不是抢份额）；"
          "品类占比变动均 <1pp，“户外最优、宠物最差”不变；该期 59 条零成交（6.2%）、广告占比 9.58%，是“先铺货后起量”。"
          "变更二，GBP 2027-01 由 9.1000 升至 10.1010（+11.0%）：该月 TikTok GMV 下单日口径 114.98 万元、月末口径 121.12 万元"
          "（高估 5.34%），但品类名次完全一致、60 个 SKU 排名最大变动 2 名、无跨档。"
          "变更三，退款归属调整：本方案 v1 起即用下单月，主口径不动；对照测算全期差 0.13pp、单月最大 2.97pp、平台排序不变。")

table(doc,
      ["编号", "v1 结论", "v2 判定", "原因"],
      [["I1", "GMV 持平、净利率差 2.83pp", "结构减弱/效率加强", "增量期仅 TikTok，结构被拉偏"],
       ["I2", "无导入期、衰退占 39.8% GMV", "加强", "953 条无新编码，只铺老品"],
       ["I3", "必须用下单月归属", "加强", "v2 的 2.92% 演示了口径不可比"],
       ["I4", "广告不是杠杆，应调结构", "加强", "新站点广告 9.58% 仍无增长对应"],
       ["I5", "同款异码必须合并", "不变", "增量期无新异码，合并只改规模"],
       ["汇率", "−0.30%，不改排序", "幅度减弱/排序不反转", "波动集中单一平台，差 5.34%"]],
      caption="表 5　结论稳定性表（结构化版本见 06_过程/结论稳定性表.csv）", size=9)

para(doc, "六条并看，最稳的是 I2、I3——不依赖汇率与平台结构；最脆弱的是 I1 的“结构判断”，它依赖“三平台都有数据”这一前提。"
          "方法论上的提醒：结构类结论必须标注数据覆盖前提，效率类结论才具跨期稳健性。")

h2(doc, "（四）局限与后续")
para(doc, "数据上：模拟数据只覆盖 2025-05 之后，“无导入期”只能解释为窗口内无新品；成本仅 CIF，缺物流、仓储、佣金与退货处理费，"
          "毛利率偏高（59.60%）、净利率只扣广告；20 个 SKU 无库存快照；平台采集受 robots.txt 限制，改用欧洲站 6 条记录并标注局限，不入计算口径。"
          "方法上：生命周期阈值（10%/30%/40%）为经验值，边缘 SKU 会随阈值移动，未做全网格敏感性；“广告迁移”按当前 ROI 线性外推，"
          "未建模块替代效应，只能作方向性上限。后续可做三件事：把退款滞后分布做成月度滚动估计，解决最后 45 天右截断；"
          "用价格弹性与库存成本建简化报童模型，把清仓折扣从经验值变成可算量；把看板升级为接库版本，支持每天看而不是每月看。")

# ================= 五、感想 =================
h1(doc, "感想及体会", "五")
para(doc, "这次作业最大的收获不是学会 pandas，而是理解“口径”两个字的分量。刚开始以为难点是代码，写完第一版汇总才发现代码从不是问题："
          "同样一份数据，汇率用月末还是下单日、退款归哪个月，结果能差出十几个百分点，而每种都能找到理由。真正要判断的是——"
          "哪个口径能被逐笔复算、哪个是业务事实。")
para(doc, "第二个体会是“AI 很快，但快不等于对”。这次 AI 写了大部分代码，也确实在六处出错：把三种货币直接相加、用最新汇率折算全期、"
          "把零销量当断货删掉、用广告占比去和 GMV 求相关。它们都发生在“看起来合理”的默认假设上，一旦进入汇总层就会被所有图表继承。"
          "于是后来养成一个习惯：拿到数字先问“分子分母是什么、单位是什么、时点是什么”，再去相信它。")
para(doc, "第三个体会关于“证伪”。我最初“加广告能带来增长”的假设被数据推翻（r=−0.179），承认这一点比硬凑漂亮结论难，"
          "但正是这次推翻让建议从“多投广告”变成“调结构”，反而更接近真实经营。给每条结论写上“它在什么条件下不成立”，"
          "是我这次学到最有用的写作习惯——它逼着我把话说清楚，也逼着我先想明白。")

# ================= 附录 =================
h1(doc, "交付清单与复现方式", "附录")
para(doc, "交付包按 01_数据/02_分析/03_应用/04_报告/05_演示/06_过程 六层组织，根目录含 README.md 与 AI使用记录.md。"
          "复现六步：①01_清洗.py ②02_指标计算.py ③03_手算稿.py ④04_图表.py ⑤05_看板.py ⑥06_附表生成.py"
          "（均在对应目录下用 python3 运行）。代码文件头部均含“作者：202471029 张明扬”注释作为个性化标识；"
          "程序源码已发布在 GitHub 公开仓库：https://github.com/yingjiangkaifeiji/cross-border-selection-assistant ，"
          "克隆后按 README 六步即可复现；如网络受限，交付包内源码与仓库内容完全一致。")

h3(doc, "附　数据来源与参考资料")
para(doc, "数据：课程材料包 01_题目素材包/题目G_.../90_原始数据 五张表；增量取自 02_教师分阶段发放；模板取自 91_模板。")
para(doc, "平台页面：2026-12-07 采集同类商品 6 条的价格与评分，未登录、不含个人信息，"
          "记录见 06_过程/平台采集记录.csv。amazon.com 的 robots.txt 拒绝自动访问，未绕过，改用可公开访问页面并逐条标注可比性；"
          "仅作外部对标，不入计算口径。")
para(doc, "工具 Python 3.12/pandas 2.2.3/matplotlib 3.11/LibreOffice/Chromium；未引外部文献，结论均由材料包复算。演示视频稿见 05_演示/演示脚本与录制说明.md（4 分 10 秒台本、六镜）。")

doc.save(os.path.join(OUT, "202471029-张明扬-跨境电商选品与商品生命周期分析助手.docx"))
print("saved docx")
