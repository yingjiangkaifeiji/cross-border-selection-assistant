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
         spacing=1.5, before=0, after=0, first_line=2):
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
    pf.space_before = Pt(12); pf.space_after = Pt(6); pf.line_spacing = 1.5
    pf.keep_with_next = True
    r = p.add_run((num + "　" if num else "") + text)
    set_font(r, HEI, 14, True)
    return p


def h2(doc, text):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(8); pf.space_after = Pt(4); pf.line_spacing = 1.5
    pf.keep_with_next = True
    r = p.add_run(text); set_font(r, HEI, 12, True)
    return p


def figure(doc, path, caption, width=12.8):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6); p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(path, width=Cm(width))
    c = doc.add_paragraph(); c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    c.paragraph_format.space_after = Pt(8); c.paragraph_format.line_spacing = 1.2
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
        ("学　　号", "202471029"), ("指导教师", "")]
for k, v in info:
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.6
    r = p.add_run(f"{k}："); set_font(r, HEI, 14)
    r2 = p.add_run(v if v else "　　　　　　　　　")
    set_font(r2, HEI, 14)
    r2.underline = True

# 评分表（封面）
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(2)
r = p.add_run("评分标准（教师填写）"); set_font(r, HEI, 12, True)

tbl = doc.add_table(rows=1, cols=4)
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr = ["评分标准", "各项标准满分", "学生得分", "总分"]
for i, h in enumerate(hdr):
    c = tbl.rows[0].cells[i]; c.text = ""
    pp = c.paragraphs[0]; pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pp.paragraph_format.line_spacing = 1.0
    rr = pp.add_run(h); set_font(rr, HEI, 10, True)
    _border(c, "top", 12); _border(c, "bottom", 8)
rows = [("数据/文档预处理", "15"), ("规则/口径设计", "15"), ("应用实现与调优", "25"),
        ("评测与分析", "20"), ("报告结构与表达", "15"), ("创新性与业务价值", "10")]
for name, full in rows:
    cells = tbl.add_row().cells
    for i, v in enumerate([name, full, "", ""]):
        cells[i].text = ""
        pp = cells[i].paragraphs[0]
        pp.alignment = WD_ALIGN_PARAGRAPH.CENTER if i else WD_ALIGN_PARAGRAPH.LEFT
        pp.paragraph_format.line_spacing = 1.0
        rr = pp.add_run(v); set_font(rr, SONG, 10)
# 备注行
cells = tbl.add_row().cells
cells[0].merge(cells[1]).merge(cells[2]).merge(cells[3])
cells[0].text = ""
pp = cells[0].paragraphs[0]; pp.paragraph_format.line_spacing = 1.0
rr = pp.add_run("备注：如有大段抄袭或雷同文章均为不合格"); set_font(rr, SONG, 10)
for c in tbl.rows[-1].cells:
    _border(c, "bottom", 12)

p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(8)
r = p.add_run("注：评分标准和各项标准满分仅供教师参考"); set_font(r, SONG, 9)

doc.add_page_break()

# ================= 目录 =================
para(doc, "目　　录", 16, HEI, True, indent=False, align=WD_ALIGN_PARAGRAPH.CENTER,
     spacing=1.5, after=10)
TOC = [
    ("一、背景与目标", 0),
    ("1.1 业务场景与三个管理问题", 1),
    ("1.2 任务边界与交付要求", 1),
    ("1.3 本报告的判断标准", 1),
    ("二、数据与方法", 0),
    ("2.1 数据构成与质量控制", 1),
    ("2.2 指标体系与计算链条", 1),
    ("2.3 生命周期、评分与决策规则", 1),
    ("三、口径决策与对账", 0),
    ("3.1 四个必须回答的口径问题", 1),
    ("3.2 口径卡与影响幅度", 1),
    ("3.3 手算基准与三方对账", 1),
    ("3.4 平台采集与合规边界", 1),
    ("四、选品评分与生命周期判断", 0),
    ("4.1 生命周期：60 个 SKU 的阶段画像", 1),
    ("4.2 评分卡与权重敏感性", 1),
    ("4.3 决策分布与库存约束", 1),
    ("五、洞察与建议", 0),
    ("5.1 平台效率分层：GMV 持平、利润分层", 1),
    ("5.2 商品管道断档：没有导入期", 1),
    ("5.3 退款跨期：为什么必须归下单月", 1),
    ("5.4 广告不是杠杆：一条被数据推翻的假设", 1),
    ("5.5 同款异码：一个差点被清仓的 SKU", 1),
    ("5.6 九十天行动清单", 1),
    ("六、变更响应与结论稳定性", 0),
    ("七、局限与后续", 0),
    ("感想与体会", 0),
    ("附录　交付清单与复现方式", 0),
]
for title, lvl in TOC:
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(0); pf.space_after = Pt(0)
    pf.tab_stops.add_tab_stop(Cm(14.0), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    if lvl:
        pf.left_indent = Cm(0.75)
    r = p.add_run(title); set_font(r, SONG, 9.5 if lvl else 11, False)
    pg = TOC_PAGES.get(title, "")
    r2 = p.add_run("\t" + str(pg)); set_font(r2, SONG, 9.5 if lvl else 11, False)

doc.add_page_break()

# 正文起始页（用于页码校正：正文不重新编号，封面=1）
# ================= 正文标题 =================
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(14)
r = p.add_run("跨境电商选品与商品生命周期分析助手"); set_font(r, HEI, 16, True)
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_after = Pt(10)
r = p.add_run("——基于三平台 18 个月订单数据的口径设计、选品评分与决策落地"); set_font(r, SONG, 12)

# ================= 一、背景与目标 =================
h1(doc, "背景与目标", "一")

h2(doc, "1.1　业务场景与三个管理问题")
para(doc, "澜途出海是中型跨境家居与户外用品企业，同时在 Amazon-US、Shopee-SG、TikTokShop-UK 三个平台经营，"
          "本地币种分别为美元、新加坡元与英镑。三个平台各报各的数、各有各的说法：Amazon 说自己是销量主力，"
          "TikTok 说自己是增长引擎，Shopee 说自己利润最高。谁都没错，但没人说清一件事——钱该往哪里放。")
para(doc, "管理层的问题收敛成三句：哪些商品加码、哪些清仓；广告预算投向哪个平台与品类；三个平台到底“均衡”还是“有人在补贴谁”。"
          "这三个问题靠“多算几个指标”答不了，得先统一口径，再让数据说话。")

h2(doc, "1.2　任务边界与交付要求")
para(doc, "作业按三步推进。S1 建人工基准：取 Amazon-US、2025 年 9 月、P003 一个切片，手算本地销售额、折算 GMV、退款率、"
          "广告占比四个数字，同时交付 8 张口径卡 v1、平台同类商品价格与评分采集记录、3 条待检验假设。S2 做清洗、看板与对账："
          "清洗全量数据，建支持平台、品类、时间、生命周期四类筛选联动的看板，给出 5 条带证伪条件的洞察并逐一检验假设。"
          "S3 响应变更单：在新数据、汇率波动、口径调整三种冲击下判断结论稳定性，完成 8—12 页报告与一页纸摘要。")
para(doc, "题目划了五条红线：不得用最新汇率换算全期、不得把退款计入退款月销售额、同款异码须先做同一性判定、"
          "不得用行业经验替代证据、不得只交最终报告——分别对应汇率时点、退款归属、主数据治理、证据链与过程留痕五个陷阱。")

h2(doc, "1.3　本报告的判断标准")
para(doc, "我把“做完”定义为三条可检验标准：可复算——任何人按 README 六步命令重跑，能得到同样的 1,338.63 万元 GMV 与 3.67% 退款率；"
          "可解释——每个数字都能追到具体字段与口径；可执行——结论落到“谁、何时、做什么”，并写明它在什么条件下会被推翻。")

# ================= 二、数据与方法 =================
h1(doc, "数据与方法", "二")

h2(doc, "2.1　数据构成与质量控制")
para(doc, "原始数据共 7 张表：商品主数据 61 行、日销售 5,772 行、日汇率 2,097 行、月库存快照 720 行、退货 402 行，"
          "另有增量期销售 953 行与汇率 270 行。清洗环节处理了五类问题，全部记入《清洗日志》，未删除任何一行销售记录。")
para(doc, "其一，sale_id 无重复、全字段亦无重复。其二，126 组“同日同平台同商品多行”初看像重复上报，但单价不同且可分别退货，"
          "判定为当日拆单予以保留——若按“去重”处理会抹掉约 1.9% 的销售额。其三，P005 与 P005B 的名称、品类、成本 47.77、"
          "标准售价 86.09 四项全同，折算单价均值差 0.38%，判为同款异码，合并后商品数 61→60。其四，62 条零销量逐条与库存核对，"
          "分为投放未转化（P012 三条，在手 180 件、有广告零收入）、上架未起量（增量期 59 条）、漏记（S002882 零销量却有退货 R0226）三类。"
          "其五，退货原因中“七天无理由”“质量问题”两条异形表述分别并入“不喜欢”“质量”。")

h2(doc, "2.2　指标体系与计算链条")
para(doc, "全部指标从一张唯一事实表派生：月度×平台×SKU 指标表（2,878 行）。平台、品类、月度与交叉汇总，以及看板的每个切片，"
          "都从它聚合，因此报告、看板、Excel 手算稿三处同一数字必然一致。八个指标为：本地销售额（不重算）、GMV_CNY（本地额×下单日汇率，"
          "逐笔折算）、退款金额（归下单月，件数超原单按原单单价）、退款率（退款÷同期 GMV）、广告占比、净 GMV 与毛利率（净 GMV=GMV−退款；"
          "毛利=净 GMV−销量×cost_cny）、库存周转天数（在手库存÷近 3 月日均销量）、生命周期阶段。")

h2(doc, "2.3　生命周期、评分与决策规则")
para(doc, "生命周期用 CF 组合法：g=近 3 月月均销量÷前 3 月月均销量−1，看“还在不在长”；p=近 3 月均销量÷峰值 3 月均销量，看“还剩多少势能”。"
          "判定顺序：月龄<9 为导入期；g≥10% 且 p≥40% 为成长期；g≤−10% 或 p<30% 为衰退期；其余成熟期。"
          "评分卡五维——规模、盈利、增长、退款质量、广告效率，权重 25/25/20/15/15，各维先取百分位再加权。"
          "决策不看分数单打独斗，而是“评分×生命周期×库存”三维：高分成长期→加码，高分衰退期→收割，中分维持或观察，低分且积压→清仓。")

# ================= 三、口径决策与对账 =================
h1(doc, "口径决策与对账", "三")

h2(doc, "3.1　四个必须回答的口径问题")
para(doc, "同一份数据，汇率取下单日还是月末、退款归退款月还是下单月、同款异码合不合并、在途库存算不算可用，"
          "四个选择能组合出十六种结果，每种都能自圆其说。我的原则是：选“可逐笔复算且与业务事实一致”的口径，"
          "再把替代口径的影响幅度算出来写在明处。")
para(doc, "汇率用下单日逐笔折算——交易发生在哪天，人民币价值就由那天汇率决定；月末会让 9 月 5 日的订单承担 25 天与交易无关的汇兑。"
          "全期 GMV 1,338.63 万元，月末口径 1,334.57 万元，差 −0.30%；P003 2025-09 由 41,359.75 元变 41,477.49 元（+0.28%）。"
          "退款归原订单下单月：402 条退货中 270 条（67.16%）跨月、104 条跨季，平均滞后 22.4 天、最长 45 天；若按退款月记账，"
          "2026 年 10 月退款率会比真实水平高 2.97 个百分点。但全期两口径只差 0.13pp——因为跨月退款在 18 个月窗口里前后抵消，"
          "这正是它最容易被忽略的原因：全期看不出问题，逐月全是问题。")

h2(doc, "3.2　口径卡与影响幅度")
para(doc, "8 张口径卡以“备选—选择—理由—代价—影响幅度”五行结构固化在 02_分析 目录，任何人事后都能查到“当时为什么这么定”。表 1 摘出四条关键口径。")

table(doc,
      ["口径", "备选", "选择", "量化影响"],
      [["汇率时点", "下单日 / 月末 / 最新", "下单日逐笔", "全期 −0.30%；单月最大 5.34%"],
       ["退款归属", "退款月 / 下单月", "下单月", "全期 −0.13pp；单月最大 2.97pp"],
       ["同款异码", "独立 / 合并", "合并 P005B→P005", "名次 47—56→30—32；保住 19.9 万元"],
       ["在途库存", "计入 / 不计入", "不计入可用", "周转中位数 64→86 天（+34.5%）"]],
      caption="表 1　四条关键口径及其影响（完整版见决策日志 D01—D08）", size=9)

h2(doc, "3.3　手算基准与三方对账")
para(doc, "S1 要求先手算，目的是在动代码前就知道每个数字“该长什么样”。P003/Amazon-US/2025-09 共 9 笔订单（S005764—S005772），"
          "逐笔乘当日汇率加总：本地销售额 5,731.31 美元、GMV 41,359.75 元；两笔退款（R0401 两件、R0402 一件）均在 10 月发生、"
          "按规则归 9 月，退款 862.83 元、退款率 2.0860%；广告 4,351.35 元、占比 10.5214%。这五个数字在看板与报告中重复出现，三方差异 0.00。")

table(doc,
      ["指标", "手算值", "看板值", "报告值", "差异"],
      [["本地销售额（USD）", "5,731.31", "5,731.31", "5,731.31", "0.00"],
       ["GMV_CNY（元）", "41,359.75", "41,359.75", "41,359.75", "0.00"],
       ["退款金额（元）", "862.83", "862.83", "862.83", "0.00"],
       ["退款率", "2.0860%", "2.0860%", "2.09%", "0.00pp"],
       ["广告占比", "10.5207%", "10.5207%", "10.52%", "0.00pp"]],
      caption="表 2　P003 切片三方对账（全量对账表 7 行，比率误差 ≤0.2pp）", size=9, align_right_cols=(1, 2, 3, 4))

para(doc, "对账的意义不止“对得上”：手算走 Excel 逐笔公式，看板走 Python 聚合，若退款归属或汇率匹配有任何一处不一致，"
          "2.0860% 这个四位小数立刻会对不上。对账通过，说明从原始表到看板中间没有隐式变换。")

h2(doc, "3.4　平台采集与合规边界")
para(doc, "采集同类商品价格与评分时，Amazon-US 返回 robots.txt 拒绝自动访问。我没有绕过限制，改采 amazon.com.be 真实商品页与公开比价页共 6 条，"
          "每条标注 URL、采集时间与“可比性”局限（站点、币种、评分体系不同）。这 6 条只用于回答“定价在同品类中的位置”，不进入任何计算口径。")

# ================= 四、选品评分与生命周期 =================
h1(doc, "选品评分与生命周期判断", "四")

h2(doc, "4.1　生命周期：60 个 SKU 的阶段画像")
para(doc, "CF 法结果是成长期 23、成熟期 13、衰退期 24、导入期 0。三群体势能完全分化：成长期近 3 月销量环比 +53.8%，"
          "成熟期 −0.7%，衰退期 −33.3%。导入期为 0 本身即最重要发现——全部 SKU 上架已超 18.6 个月（最晚 P024），"
          "增量期 953 条记录里也没有一个新编码。")
para(doc, "这也解释了月龄法为何失效：按月龄，60 个 SKU 中 43 个一律判为衰退期、17 个判为成熟期，导入期与成长期永远为空。"
          "月龄只回答“上市多久”，答不了“还在不在长”：P014 上市 19 个月但已连续三季下滑，P024 上市 18.6 个月仍在 +50% 以上。")

figure(doc, os.path.join(FIG, "商品生命周期阶段分布.png"),
       "图 1　五品类阶段分布（左）与各阶段净 GMV 占比（右）。支持结论 I2：无导入期样本，衰退期贡献 39.8% GMV")

h2(doc, "4.2　评分卡与权重敏感性")
para(doc, "评分卡覆盖 180 个“平台×商品”组合，最高 91.0（Shopee-SG/P059，成长期）。Top10 中成长期 7 个、衰退期 3 个："
          "Shopee 的 P031（90.4）与 P034（89.2）分数极高却处于衰退期，只看分数就加码，等于给退潮商品加预算——这正是要叠加生命周期的原因。"
          "权重换成完全等权后 Top10 重合 9/10、Spearman 0.989；但只用净 GMV 排序只重合 4/10。结论对“权重”不敏感，对“维度”高度敏感。")

h2(doc, "4.3　决策分布与库存约束")
para(doc, "三维规则给出：加码 10、收割 5、维持 34、观察 55、清仓 76。若只用“评分≥75 即加码”，加码变 15 个，其中 5 个是衰退期商品"
          "（P031、P034、P014、P004×2），方向与数据完全相反。库存仅覆盖 40 个 SKU，另 20 个标注“库存数据缺失”、不估算；"
          "可算的 40 个中周转超 90 天有 11 个、占用成本 18.86 万元，最长 P029 240.3 天，其后 P036 199.7、P013 154.1、P018 147.5 天。")

figure(doc, os.path.join(FIG, "选品决策矩阵.png"),
       "图 2　选品决策矩阵（横轴评分、纵轴增长率、气泡为净 GMV）。支持结论：高分但衰退的商品应“收割”而非“加码”")

# ================= 五、洞察与建议 =================
h1(doc, "洞察与建议", "五")
para(doc, "五条洞察均按“现象—证据—原因—行动—影响—证伪条件”组织。I2、I5 属反直觉结论，I4 包含一条被数据推翻的假设，"
          "我把推翻过程完整保留——“知道自己错了”比“结论好看”更有价值。")

h2(doc, "5.1　平台效率分层：GMV 持平、利润分层")
para(doc, "三平台 GMV 为 446.71、442.95、448.97 万元，极差仅 1.4%，像精心设计的“均衡”。但扣广告后净利率 53.21%、54.58%、51.75%，"
          "差 2.83pp。差异不在价格（毛利率均在 59.5% 左右），而在流量成本：广告占比 6.17%、4.69%、7.68%，"
          "每元广告换回的净 GMV 为 15.60、20.63、12.49 元。")
para(doc, "为排除品类结构干扰，做了分层检验：在 5 个品类内部，TikTok 广告占比全部最高（6.64%—9.11%），Shopee 全部最低（4.19%—5.41%）——"
          "不是 TikTok 恰好卖了广告贵的品类，而是同一品类在 TikTok 就更贵。建议把 TikTok 广告占比压到 4.69% 水平，"
          "可释放约 13.43 万元，相当于其净 GMV 的 3.12%。证伪条件：若分层后差异消失则结论反转；已检验，结论加强。")

figure(doc, os.path.join(FIG, "三平台GMV与净GMV对比.png"),
       "图 3　三平台 GMV 与净 GMV（顶部浅色为退款）。支持结论 I1：规模几乎持平，差异在退款与广告")

h2(doc, "5.2　商品管道断档：没有导入期的公司")
para(doc, "衰退期 24 个 SKU 贡献 39.8% 的 GMV（532.6 万元），近 3 月销量较前 3 月平均下滑 33.3%。按保守的 −10%/季 外推，"
          "一年后这 532.6 万元降至约 349 万元，缺口 183 万元——这是“不补新品”的机会成本下限。增长来自存量 SKU 的广告挤压，"
          "而非新品带来的增量毛利，于是出现“销售额在涨、净利率没跟上”。建议 Q1 至少上 6 个新 SKU，优先复制 p 值最高的户外露营与健身器材；"
          "衰退期分两批清库，先清周转超 120 天的 9 个。证伪条件：若 launch_date 非全量记录或增量期出现新编码则不成立；"
          "已核查无新编码，但模拟数据只能说明“本窗口内无新品样本”，不能断言企业真实管道。")

h2(doc, "5.3　退款跨期：为什么必须归下单月")
para(doc, "退款逾期是结构性的：平均滞后 22.4 天、最长 45 天、67.16% 跨月。按退款月记账，2026 年 10 月退款率会比真实高 2.97pp、"
          "4 月高 2.91pp，而 9 月低 1.67pp；全期只差 0.13pp，正因为“少算”与“多算”互相抵消。只看全期会得出“口径无所谓”的错误结论。")
para(doc, "这个口径还有隐藏价值：识破假改善。v2 全量退款率 2.92%，比 v1 的 3.67% 低 0.75pp，看似质量大幅提升——但增量期 0 条退货回传，"
          "分子没变、分母多了 344 万元，纯属算术假象。用同窗口三个月（2026-09—11）比，下单月口径 4.29%、退款月口径 4.60%，方向甚至相反。")

figure(doc, os.path.join(FIG, "月度GMV与退款率走势.png"),
       "图 4　月度净 GMV 与退款率（退款率在增量期中断，因该期无退货回传）。支持结论 I3：口径不统一时月度比较无意义")

h2(doc, "5.4　广告不是杠杆：一条被数据推翻的假设")
para(doc, "最初假设很朴素：加大广告，下月 GMV 应上升。用 240 个面板点检验，corr(广告额环比_t, GMV 环比_t+1)=−0.179，假设被推翻；"
          "同期相关为 +0.593。两个数放在一起含义清楚：广告是跟随销量的固定比例投放（占比长期稳定在 6.5%±2.2%），不是增长杠杆。")
para(doc, "这里踩过一个坑：用“广告占比”与“GMV 环比”求相关得 −0.31，像是“广告越多销量越差”，但广告占比的分母就是 GMV，属恒等式伪相关；"
          "改为广告额对下月 GMV 后结论才站得住（见纠错记录 C05）。推翻之后建议从“加预算”改为“调结构”："
          "宠物用品广告占比 7.31%、净利率 52.05%、ROI 13.25；户外露营 5.51%、53.99%、17.57。把宠物用品 30% 预算（约 4.91 万元）迁到户外露营，"
          "按当前 ROI 线性估算净 GMV 增量上限约 21.2 万元，实际会更低（边际递减）。证伪条件：加投后 ROI 下降超 20% 则迁移无效——需“加投后”数据，本数据无法提供。")

h2(doc, "5.5　同款异码：一个差点被清仓的 SKU")
para(doc, "P005 与 P005B 分开看各排 47—56 名（共 61），属尾部滞销品，按规则会被直接清仓；合并后净 GMV 19.94 万元、名次升到 30—32 名，"
          "属“中游、降广告后可留”。一个编码问题，差的是 19.9 万元净 GMV 与一批被错误清掉的库存。合并依据是四项一致性加两项分布检验"
          "（单价均值差 0.38%、退款率差 0.2pp）。合并还暴露管理问题：两套编码对应两套广告计划互相抬价，合并后 P005 在 TikTok 的广告占比仍达 16.1%。"
          "建议建立“平台编码→主编码”映射表并纳入主数据治理。")

figure(doc, os.path.join(FIG, "平台品类GMV热力图.png"),
       "图 5　平台×品类 GMV 热力图。支持结论 I1（TikTok 单位流量最贵）与 I4（品类间效率差大于平台间差异）")

figure(doc, os.path.join(FIG, "退款率与广告占比对比.png"),
       "图 6　各品类×平台退款率（左）与广告占比（右），双面板独立纵轴。支持结论：同一品类的退款率与广告强度随站点大幅变化")

h2(doc, "5.6　九十天行动清单")
table(doc,
      ["时间", "动作", "对象", "预期效果"],
      [["第 1—2 周", "清仓第一批（周转>120 天）", "P029、P036、P013、P018 等 9 个", "释放成本约 15 万元"],
       ["第 2—4 周", "广告预算迁移 30%", "宠物用品→户外露营", "净 GMV 上限 21.2 万元"],
       ["第 3—6 周", "压缩 TikTok 广告强度", "各品类降至 5% 以内", "释放约 13.4 万元"],
       ["第 4—8 周", "主数据治理", "P005/P005B 及后续编码", "避免误清仓与自竞价"],
       ["第 6—12 周", "新品立项 6 个", "户外露营、健身器材", "补齐导入期管道"],
       ["持续", "退款口径固化 + 未回传估计", "ERP 报表", "月度退款率可比"]],
      caption="表 3　九十天行动清单（按影响面排序）", size=9)

# ================= 六、变更响应 =================
h1(doc, "变更响应与结论稳定性", "六")
para(doc, "三张变更单恰好对应三种冲击：数据范围扩张、汇率剧烈波动、口径调整。响应原则是“先重跑、再判断”——全部结论在 v2 上重算，"
          "逐条给出“加强/减弱/不变”。")
para(doc, "变更一，补 TikTok 2026-12 至 2027-02 共 953 条。GMV 升至 1,682.68 万元，TikTok 占比 47.1%——但该期只有它有数据，不是抢了份额。"
          "品类结构几乎不动，五个品类占比变动均小于 1pp。该期 59 条零成交（6.2%）、广告占比 9.58%，是“先铺货后起量”，也与 I1 互相印证。"
          "变更二，GBP 在 2027-01 由 9.1000 升至 10.1010（+11.0%）：该月 TikTok GMV 下单日口径 114.98 万元、月末口径 121.12 万元（高估 5.34%），"
          "但品类名次完全一致、60 个 SKU 排名最大变动 2 名、无一个跨档——汇率放大幅度，不改变顺序。"
          "变更三，退款归属调整：本方案 v1 起即用下单月，主口径不动；对照测算全期差 0.13pp、单月最大 2.97pp、平台排序不变。")

table(doc,
      ["编号", "v1 结论", "v2 判定", "原因"],
      [["I1", "GMV 持平、净利率差 2.83pp", "结构减弱/效率加强", "增量期仅 TikTok，结构被拉偏"],
       ["I2", "无导入期、衰退占 39.8% GMV", "加强", "953 条无新编码，只铺老品"],
       ["I3", "必须用下单月归属", "加强", "v2 的 2.92% 演示了口径不可比"],
       ["I4", "广告不是杠杆，应调结构", "加强", "新站点广告 9.58% 仍无增长对应"],
       ["I5", "同款异码必须合并", "不变", "增量期无新异码，合并只改规模"],
       ["汇率", "−0.30%，不改排序", "幅度减弱/排序不反转", "波动集中到单一平台，差 5.34%"]],
      caption="表 4　结论稳定性表（结构化版本见 06_过程/结论稳定性表.csv）", size=9)

para(doc, "六条并看，最稳的是 I2、I3——不依赖汇率与平台结构；最脆弱的是 I1 的“结构判断”，它依赖“三平台都有数据”这一前提。"
          "这给出一条方法论提醒：结构类结论必须标注数据覆盖前提，效率类结论才具跨期稳健性。")

# ================= 七、局限与后续 =================
h1(doc, "局限与后续", "七")
para(doc, "数据上有四点局限：模拟数据只覆盖 2025 年 5 月之后，“无导入期”只能解释为窗口内无新品；成本仅 CIF，缺物流、仓储、佣金与退货处理费，"
          "毛利率偏高（59.6%）、净利率仅扣广告；20 个 SKU 无库存快照；平台采集受 robots.txt 限制改用欧洲站样本，价格不直接可比。"
          "方法上有两点：生命周期阈值为经验值，边缘 SKU 会随阈值移动，未做全网格敏感性；“广告迁移”按当前 ROI 线性外推，未建模块替代效应，只能作方向性上限。")
para(doc, "后续可做三件事：把退款滞后分布做成月度滚动估计，解决最后 45 天右截断；用价格弹性与库存成本建简化报童模型，把清仓折扣从经验值变成可算量；"
          "把看板从静态单文件升级为接库版本，让运营每天看而不是每月看。")

# ================= 感想 =================
p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(10)
r = p.add_run("感想与体会"); set_font(r, HEI, 14, True)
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
          "复现六步：①01_清洗.py ②02_指标计算.py ③03_手算稿.py ④04_图表.py ⑤05_看板.py ⑥06_附表生成.py（均在对应目录下用 python3 运行）。"
          "代码文件头部均含“作者：202471029 张明扬”注释作为个性化标识；程序源码已发布在 GitHub 公开仓库："
          "https://github.com/yingjiangkaifeiji/cross-border-selection-assistant ，克隆后按 README 六步即可复现；"
          "如网络受限，交付包内源码与仓库内容完全一致。")

doc.save(os.path.join(OUT, "202471029-张明扬-跨境电商选品与商品生命周期分析助手.docx"))
print("saved docx")
