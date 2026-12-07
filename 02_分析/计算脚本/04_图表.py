# -*- coding: utf-8 -*-
"""
第四步：图表生成（6 张图，均来自 02_分析/中间结果，与看板同源）
作者：202471029 张明扬
运行：python 04_图表.py
输出：图表/*.png（160 dpi，宽 ≥1800 px），报告按出现顺序编号为图1—图6
"""
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from matplotlib import font_manager
from matplotlib.patches import Patch

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
MID = ROOT / "02_分析" / "中间结果"
CLEAN = ROOT / "01_数据" / "清洗后数据"
FIG = ROOT / "图表"
FIG.mkdir(exist_ok=True)

# ---- 中文字体（Noto Sans CJK SC），负号正常显示 ----
for f in font_manager.findSystemFonts():
    if "NotoSansCJK-Regular" in f:
        font_manager.fontManager.addfont(f)
plt.rcParams["font.sans-serif"] = ["Noto Sans CJK SC", "WenQuanYi Zen Hei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False
plt.rcParams["figure.dpi"] = 160
plt.rcParams["savefig.dpi"] = 160
plt.rcParams["axes.edgecolor"] = "#666666"
plt.rcParams["axes.labelcolor"] = "#333333"
plt.rcParams["text.color"] = "#333333"

C = {"Amazon-US": "#2E5E8C", "Shopee-SG": "#E08A2E", "TikTokShop-UK": "#4F8A6B"}
STAGE_C = {"导入期": "#8FB8DE", "成长期": "#4F8A6B", "成熟期": "#E0B84C", "衰退期": "#B05A5A"}
ORDER_P = ["Amazon-US", "Shopee-SG", "TikTokShop-UK"]

m = pd.read_csv(MID / "月度_平台_SKU_指标.csv")
prod = pd.read_csv(CLEAN / "products_clean.csv", encoding="utf-8-sig").drop_duplicates("product_base")
life = pd.read_csv(MID / "生命周期阶段.csv")
sku = pd.read_csv(MID / "选品评分卡.csv")
m["category"] = m.product_base.map(prod.set_index("product_base")["category"])
m["stage"] = m.product_base.map(life.set_index("product_base")["生命周期阶段"])
V1 = m[m.month <= "2026-11"]


def save(fig, name):
    p = FIG / name
    fig.savefig(p, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    print("saved", p.name)


# ============ 图1 三平台 GMV / 净 GMV / 毛利 对比 ============
g = V1.groupby("platform").agg(gmv=("gmv_cny", "sum"), net=("net_gmv", "sum"),
                               gp=("gross_profit", "sum"), ad=("ad_cny", "sum"),
                               rf=("refund_cny", "sum")).reindex(ORDER_P)
fig, (ax, ax2) = plt.subplots(1, 2, figsize=(13, 6.2), gridspec_kw={"width_ratios": [2.1, 1]})
x = np.arange(len(g))
w = 0.26
b1 = ax.bar(x - w, g.gmv / 1e4, w, label="GMV（毛）", color="#9DB9D3")
b2 = ax.bar(x, g.net / 1e4, w, label="净 GMV（扣退款）", color="#2E5E8C")
b3 = ax.bar(x + w, g.gp / 1e4, w, label="毛利（扣退款与成本）", color="#1B3B57")
for bars, va_off in ((b1, 2), (b2, 2), (b3, 2)):
    for r in bars:
        ax.annotate(f"{r.get_height():.1f}", (r.get_x() + r.get_width() / 2, r.get_height() + va_off),
                    ha="center", va="bottom", fontsize=8)
ax.set_xticks(x)
ax.set_xticklabels([p.replace("-", "\n") for p in g.index])
ax.set_ylabel("金额（万元人民币，下单日汇率折算）")
ax.set_title("图1  2025-06—2026-11 三平台 GMV / 净 GMV / 毛利对比", fontsize=12.5, pad=12)
ax.set_ylim(0, max(g.gmv.max() / 1e4, 1) * 1.22)
ax.legend(frameon=False, fontsize=9, loc="upper left", ncol=3)
ax.grid(axis="y", alpha=0.25)
ax.set_axisbelow(True)

eff = (g.net / g.ad).reindex(ORDER_P)
bars = ax2.barh([p.replace("-", "\n") for p in eff.index][::-1], eff.values[::-1],
                color=[C[p] for p in eff.index][::-1], height=0.5)
for r, v in zip(bars, eff.values[::-1]):
    ax2.text(v + 0.3, r.get_y() + r.get_height() / 2, f"{v:.1f} 元", va="center", fontsize=9.5)
ax2.set_xlabel("每 1 元广告费带来的净 GMV（元）")
ax2.set_title("广告效率：净 GMV / 广告费", fontsize=11)
ax2.set_xlim(0, eff.max() * 1.25)
ax2.grid(axis="x", alpha=0.25)
ax2.set_axisbelow(True)
fig.text(0.01, -0.03, "口径：下单日汇率逐笔折算；退款按原订单下单月归属；成本取 products.csv 的 cost_cny。"
                      "数据范围 2025-06-01—2026-11-30，未含第三步增量。", fontsize=8.5, color="#666666")
save(fig, "三平台GMV与净GMV对比.png")

# ============ 图2 生命周期阶段分布 ============
lc = life.groupby(["category", "生命周期阶段"]).size().unstack(fill_value=0)
for s in STAGE_C:
    if s not in lc.columns:
        lc[s] = 0
lc = lc[["导入期", "成长期", "成熟期", "衰退期"]]
stage_gmv = V1.groupby("stage").gmv_cny.sum().reindex(["导入期", "成长期", "成熟期", "衰退期"]).fillna(0)

fig, (ax, ax2) = plt.subplots(1, 2, figsize=(13, 6.2), gridspec_kw={"width_ratios": [1.35, 1]})
bottom = np.zeros(len(lc))
for s in lc.columns:
    ax.bar(lc.index, lc[s].values, bottom=bottom, color=STAGE_C[s], label=s, width=0.55)
    for i, v in enumerate(lc[s].values):
        if v > 0:
            ax.text(i, bottom[i] + v / 2, str(v), ha="center", va="center", fontsize=9,
                    color="white" if s in ("成长期", "衰退期") else "#333333")
    bottom += lc[s].values
ax.set_ylabel("SKU 数量（个）")
ax.set_xlabel("品类")
ax.set_title("图2a  各品类的生命周期阶段构成（商品级，60 个 SKU）", fontsize=11.5)
ax.set_ylim(0, 15.2)
ax.legend(frameon=False, fontsize=9, ncol=4, loc="upper center")
ax.grid(axis="y", alpha=0.25)
ax.set_axisbelow(True)

share = stage_gmv / stage_gmv.sum() * 100
bars = ax2.bar(range(len(share)), share.values, color=[STAGE_C[s] for s in share.index], width=0.55)
for r, v in zip(bars, share.values):
    ax2.text(r.get_x() + r.get_width() / 2, v + 1.2, f"{v:.1f}%", ha="center", fontsize=9.5)
ax2.set_xticks(range(len(share)))
ax2.set_xticklabels(share.index)
ax2.set_ylabel("GMV 占比（%）")
ax2.set_ylim(0, share.max() * 1.22)
ax2.set_title("图2b  各阶段的 GMV 占比", fontsize=11.5)
if share.get("导入期", 0) == 0:
    ax2.annotate("本期无导入期商品",
                 xy=(0, 0.5), xytext=(0, share.max() * 0.18), ha="center", fontsize=8.5,
                 color="#888888",
                 arrowprops=dict(arrowstyle="->", color="#888888", lw=0.8))
ax2.grid(axis="y", alpha=0.25)
ax2.set_axisbelow(True)
fig.text(0.01, -0.08, "划分方法：CF 组合法——近 3 月（2026-09—11）月均销量相对前 3 月（2026-06—08）的增长率 g，"
                      "结合相对活力 p（近 3 月均销量/峰值 3 月均销量）与上架月龄。本次全部 SKU 上架均超 18 个月，"
                      "故无导入期样本——这是数据事实，不是方法缺陷。详见报告 3.2 节。", fontsize=8.5, color="#666666")
save(fig, "商品生命周期阶段分布.png")

# ============ 图3 退款率与广告占比 ============
pc = V1.groupby(["platform", "category"]).agg(gmv=("gmv_cny", "sum"), rf=("refund_cny", "sum"),
                                              ad=("ad_cny", "sum")).reset_index()
pc["退款率"] = pc.rf / pc.gmv * 100
pc["广告占比"] = pc.ad / pc.gmv * 100
cats = ["户外露营", "家居收纳", "厨房小电", "宠物用品", "健身器材"]
fig, axes = plt.subplots(1, 2, figsize=(13.5, 6.2), sharey=False)
for ax, col, ttl in [(axes[0], "退款率", "图3a  退款率（金额口径）"),
                     (axes[1], "广告占比", "图3b  广告占比")]:
    x = np.arange(len(cats))
    for k, p in enumerate(ORDER_P):
        vals = [pc[(pc.platform == p) & (pc.category == c)][col].values[0] for c in cats]
        ax.bar(x + (k - 1) * 0.26, vals, 0.26, color=C[p], label=p)
    ax.set_xticks(x)
    ax.set_xticklabels(cats, rotation=12)
    ax.set_ylabel(f"{col}（%）")
    ax.set_title(f"{ttl}：平台 × 品类", fontsize=11.5)
    ax.grid(axis="y", alpha=0.25)
    ax.set_axisbelow(True)
axes[0].legend(frameon=False, fontsize=9, ncol=3, loc="upper center", bbox_to_anchor=(1.06, -0.1))
fig.text(0.01, -0.05, "口径：退款率 = 退款金额/同归属月 GMV_CNY（退款归原订单下单月）；广告占比 = 广告费/同期 GMV_CNY；"
                      "范围 2025-06—2026-11。", fontsize=8.5, color="#666666")
save(fig, "退款率与广告占比对比.png")

# ============ 图4 月度趋势（含增量期） ============
mo = m.groupby("month").agg(gmv=("gmv_cny", "sum"), net=("net_gmv", "sum"),
                            rf=("refund_cny", "sum"), ad=("ad_cny", "sum")).reset_index()
mo["退款率"] = mo.rf / mo.gmv * 100
mo.loc[mo.month > "2026-11", "退款率"] = np.nan   # 增量期无退货回传，不计算退款率
mo["广告占比"] = mo.ad / mo.gmv * 100
fig, ax = plt.subplots(figsize=(13.5, 6.2))
x = np.arange(len(mo))
ax.bar(x, mo.net / 1e4, 0.66, color="#2E5E8C", label="净 GMV（扣退款，万元）")
ax.bar(x, mo.rf / 1e4, 0.66, bottom=mo.net / 1e4, color="#9DB9D3", label="退款冲减额（万元）")
ax.set_ylabel("金额（万元人民币）")
ax.set_ylim(0, mo.gmv.max() / 1e4 * 1.20)
ax.set_xticks(x)
ax.set_xticklabels(mo.month, rotation=55, fontsize=8.5)
ax.axvspan(len(mo) - 3.5, len(mo) - 0.5, color="#E08A2E", alpha=0.10)
ax.text(len(mo) - 2, mo.gmv.max() / 1e4 * 0.16, "第三步增量期\n（仅 TikTokShop-UK）",
        ha="center", fontsize=9, color="#B06A1E",
        bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="none", alpha=0.85))
ax.set_title("图4  月度净 GMV（毛 GMV = 净 GMV + 退款）与退款率走势（2025-06—2027-02）", fontsize=12, pad=12)
ax.grid(axis="y", alpha=0.25)
ax.set_axisbelow(True)
ax2 = ax.twinx()
ax2.plot(x, mo["退款率"], marker="o", ms=4, lw=1.8, color="#B05A5A", label="退款率（右轴）")
ax2.set_ylabel("退款率（%）", color="#B05A5A")
ax2.tick_params(axis="y", colors="#B05A5A")
ax2.set_ylim(0, max(mo["退款率"].max() * 1.25, 1))
h1, l1 = ax.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, frameon=False, fontsize=9, loc="upper left", ncol=3)
fig.text(0.01, -0.02, "口径：全部为人民币、下单日汇率逐笔折算。增量期三个月只有 TikTokShop-UK 数据，"
                      "与其余月份不可直接比较；该期尚无退货回传，退款率不计算（折线在此中断），不代表质量改善。",
         fontsize=8.5, color="#666666")
save(fig, "月度GMV与退款率走势.png")

# ============ 图5 选品决策矩阵 ============
sk = sku.copy()
sk["近3月GMV"] = sk["近3月GMV"].fillna(0)
fig, ax = plt.subplots(figsize=(12.5, 6.8))
for s in ["成长期", "成熟期", "衰退期"]:
    d = sk[sk.生命周期阶段 == s]
    ax.scatter(d.GMV增长率 * 100, d.评分, s=np.sqrt(d.net_gmv) / 1.6 + 8,
               color=STAGE_C[s], alpha=0.72, edgecolor="white", linewidth=0.6, label=s)
ax.axhline(75, color="#999999", ls="--", lw=1)
ax.axhline(40, color="#999999", ls=":", lw=1)
ax.axvline(0, color="#999999", ls="--", lw=1)
ax.set_xlabel("近 3 月 GMV 环比增长率（%，2026-09—11 vs 2026-06—08）")
ax.set_ylabel("选品综合评分（0—100）")
ax.set_title("图5  选品决策矩阵：评分 × 增长率 × 生命周期阶段（点面积 = 净 GMV）", fontsize=12, pad=12)
ax.grid(alpha=0.22)
ax.set_axisbelow(True)
ax.set_xlim(-95, 190)
txt = [("加码区", 150, 88), ("维持区", -78, 88),
       ("清仓区", -78, 24), ("观察区", 150, 24)]
for t, tx, ty in txt:
    ax.text(tx, ty, t, fontsize=10, color="#AAAAAA", ha="center", zorder=0)
ax.legend(frameon=False, fontsize=9, loc="lower right", title="生命周期阶段", title_fontsize=9)
top = sk.sort_values("评分", ascending=False).head(3)
for _, r_ in top.iterrows():
    ax.annotate(f"{r_.product_base}·{r_.platform.split('-')[0]}", (r_.GMV增长率 * 100, r_.评分),
                textcoords="offset points", xytext=(0, -16), ha="center", fontsize=8, color="#1F4E79")
fig.text(0.01, -0.02, "点 = 平台 × 商品（183 个组合）；评分构成：规模 25 + 盈利 25 + 增长 20 + 退款质量 15 + 广告效率 15。"
                      "窗口 2025-06—2026-11，不含增量期。", fontsize=8.5, color="#666666")
save(fig, "选品决策矩阵.png")

# ============ 图6 平台×品类 GMV 热力图 ============
hm = V1.pivot_table(index="platform", columns="category", values="gmv_cny", aggfunc="sum").reindex(ORDER_P)[cats] / 1e4
fig, ax = plt.subplots(figsize=(12.5, 5.4))
im = ax.imshow(hm.values, cmap="Blues", aspect="auto")
ax.set_xticks(range(len(cats)))
ax.set_xticklabels(cats)
ax.set_yticks(range(len(hm.index)))
ax.set_yticklabels(hm.index)
for i in range(hm.shape[0]):
    for j in range(hm.shape[1]):
        v = hm.values[i, j]
        ax.text(j, i, f"{v:.1f}", ha="center", va="center", fontsize=10.5,
                color="white" if (v - hm.values.min()) > (hm.values.max() - hm.values.min()) * 0.55
                else "#20303F")
ax.set_title("图6  平台 × 品类 GMV 热力图（万元人民币，2025-06—2026-11）", fontsize=12.5, pad=12)
cb = fig.colorbar(im, ax=ax, fraction=0.03, pad=0.02)
cb.set_label("GMV（万元）")
fig.text(0.01, -0.04, "口径：下单日汇率逐笔折算，未扣退款；同一商品跨平台编码已按 P005=P005B 合并。",
         fontsize=8.5, color="#666666")
save(fig, "平台品类GMV热力图.png")

print("all figures done")
