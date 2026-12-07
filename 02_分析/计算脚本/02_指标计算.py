# -*- coding: utf-8 -*-
"""
第二步：指标计算（8 个核心指标口径 + 生命周期 + 选品评分）
作者：202471029 张明扬
运行：python 02_指标计算.py
输入：01_数据/清洗后数据/*.csv
输出：02_分析/中间结果/*.csv 与 kpi.json
"""
import json
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
ANA = HERE.parent
CLEAN = ANA.parent / "01_数据" / "清洗后数据"
OUT = ANA / "中间结果"
OUT.mkdir(exist_ok=True)

sales = pd.read_csv(CLEAN / "sales_clean.csv", encoding="utf-8-sig", parse_dates=["date"])
ret = pd.read_csv(CLEAN / "returns_clean.csv", encoding="utf-8-sig",
                  parse_dates=["order_date", "return_date"])
prod = pd.read_csv(CLEAN / "products_clean.csv", encoding="utf-8-sig", parse_dates=["launch_date"])
inv = pd.read_csv(CLEAN / "inventory_clean.csv", encoding="utf-8-sig", parse_dates=["snapshot_date"])
fx = pd.read_csv(CLEAN / "fx_clean.csv", encoding="utf-8-sig", parse_dates=["date"])

# 同款异码合并后 P005/P005B 归一到同一主编码，商品档案按主编码去重
prod = prod.sort_values("product_id").drop_duplicates("product_base", keep="first").reset_index(drop=True)

END = sales["date"].max()          # 2027-02-28
DATA_END_V1 = pd.Timestamp("2026-11-30")   # 第二步基准期终点（增量发放前）

# ============================================================
# 口径 1：本地币种销售额 Revenue_Local
# 口径 2：GMV_CNY = Σ revenue_local × 下单日汇率
# ============================================================
def gmv_by(df):
    return df.groupby(["platform", "product_base", "month"]).agg(
        revenue_local=("revenue_local", "sum"),
        gmv_cny=("revenue_cny", "sum"),
        ad_cny=("ad_cny", "sum"),
        units=("units", "sum"),
        rows=("sale_id", "count"),
    ).reset_index()

m = gmv_by(sales)

# ============================================================
# 口径 3/4：退款金额与退款率，两种归属口径
#   归属A（主口径）= 计入原订单下单月：退款率 = 退款金额CNY / 同月 GMV_CNY
#   归属B（对照）= 计入退款发生月
# ============================================================
ret_m = ret.merge(sales[["sale_id", "platform", "product_base"]], on="sale_id", how="left",
                  suffixes=("", "_s"))
ret_m["product_base"] = ret_m["product_base"].fillna(ret_m.get("product_base_s"))

refund_order = ret_m.groupby(["platform", "product_base", "order_month"]).agg(
    refund_cny=("refund_cny", "sum"), refund_units=("units", "sum")).reset_index()
refund_order = refund_order.rename(columns={"order_month": "month"})

refund_ret = ret_m.groupby(["platform", "product_base", "refund_month"]).agg(
    refund_cny=("refund_cny", "sum"), refund_units=("units", "sum")).reset_index()
refund_ret = refund_ret.rename(columns={"refund_month": "month"})

m = m.merge(refund_order, on=["platform", "product_base", "month"], how="left")
m = m.merge(refund_ret, on=["platform", "product_base", "month"], how="left",
            suffixes=("", "_bymonth"))
m[["refund_cny", "refund_units"]] = m[["refund_cny", "refund_units"]].fillna(0)
m[["refund_cny_bymonth", "refund_units_bymonth"]] = m[["refund_cny_bymonth", "refund_units_bymonth"]].fillna(0)

m["refund_rate"] = (m.refund_cny / m.gmv_cny.replace(0, np.nan)).fillna(0)
m["ad_ratio"] = (m.ad_cny / m.gmv_cny.replace(0, np.nan)).fillna(0)
m["net_gmv"] = m.gmv_cny - m.refund_cny

# 口径 5：净销量与 COGS
cost = prod.set_index("product_base")["cost_cny"]
m["cost_cny_unit"] = m.product_base.map(cost)
m["net_units"] = m.units - m.refund_units
m["cogs"] = m.net_units * m.cost_cny_unit
m["gross_profit"] = m.net_gmv - m.cogs
m["gross_margin"] = (m.gross_profit / m.net_gmv.replace(0, np.nan)).fillna(0)

m.to_csv(OUT / "月度_平台_SKU_指标.csv", index=False, encoding="utf-8-sig")

# ============================================================
# 汇总：整体 / 平台 / 品类
# ============================================================
cat = prod.set_index("product_base")["category"]
m["category"] = m.product_base.map(cat)

def agg_block(df, keys):
    g = df.groupby(keys).agg(
        gmv_cny=("gmv_cny", "sum"), net_gmv=("net_gmv", "sum"),
        refund_cny=("refund_cny", "sum"), refund_cny_bymonth=("refund_cny_bymonth", "sum"),
        ad_cny=("ad_cny", "sum"), units=("units", "sum"),
        refund_units=("refund_units", "sum"), cogs=("cogs", "sum"),
    ).reset_index()
    g["refund_rate"] = g.refund_cny / g.gmv_cny
    g["refund_rate_bymonth"] = g.refund_cny_bymonth / g.gmv_cny
    g["ad_ratio"] = g.ad_cny / g.gmv_cny
    g["gross_profit"] = g.net_gmv - g.cogs
    g["gross_margin"] = g.gross_profit / g.net_gmv.replace(0, np.nan)
    g["aov_cny"] = g.gmv_cny / g.units.replace(0, np.nan)
    return g

plat = agg_block(m, ["platform"])
catg = agg_block(m, ["category"])
monthly = agg_block(m, ["month"])
pcm = agg_block(m, ["platform", "category", "month"])
plat.to_csv(OUT / "汇总_平台.csv", index=False, encoding="utf-8-sig")
catg.to_csv(OUT / "汇总_品类.csv", index=False, encoding="utf-8-sig")
monthly.to_csv(OUT / "汇总_月度.csv", index=False, encoding="utf-8-sig")
pcm.to_csv(OUT / "汇总_平台品类月.csv", index=False, encoding="utf-8-sig")

# ============================================================
# 口径 6：库存周转天数（只用 on_hand，不含在途）
#   周转天数 = 期末在手库存 / 近 90 天日均销量（负销量按 0 处理）
# ============================================================
sales_v1 = sales[sales.date <= DATA_END_V1]
last90 = sales_v1[sales_v1.date > DATA_END_V1 - pd.Timedelta(days=90)]
d90 = last90.groupby("product_base")["units"].sum() / 90.0
last_snap = inv.sort_values("snapshot_date").groupby("product_base").tail(1).set_index("product_base")
turn = pd.DataFrame({"daily_units": d90})
turn["on_hand"] = last_snap["on_hand"]
turn["in_transit"] = last_snap["in_transit"]
turn["turnover_days"] = (turn.on_hand / turn.daily_units.replace(0, np.nan))
turn["turnover_days_with_transit"] = ((turn.on_hand + turn.in_transit) /
                                      turn.daily_units.replace(0, np.nan))
turn = turn.reset_index()
turn.to_csv(OUT / "库存周转.csv", index=False, encoding="utf-8-sig")

# ============================================================
# 口径 7：生命周期阶段（商品级，跨平台合并；基准截至 2026-11）
#   数据窗口内的商品上架日期均早于窗口，故不以上架月龄为主判据，
#   改用"近 3 月 vs 前 3 月销量增长率 g" + "相对活力 p = 近3月均销量/峰值3月均销量"
# ============================================================
pm = sales_v1.groupby(["product_base", "month"])["units"].sum().reset_index()
piv = pm.pivot(index="product_base", columns="month", values="units").fillna(0)
months = sorted(piv.columns)
cur3 = months[-3:]      # 2026-09 ~ 2026-11
pre3 = months[-6:-3]    # 2026-06 ~ 2026-08

life = pd.DataFrame(index=piv.index)
life["近3月月均销量"] = piv[cur3].mean(axis=1)
life["前3月月均销量"] = piv[pre3].mean(axis=1)
life["增长率g"] = (life["近3月月均销量"] - life["前3月月均销量"]) / life["前3月月均销量"].replace(0, np.nan)
roll3 = piv.T.rolling(3).mean().T
life["峰值3月均销量"] = roll3.max(axis=1)
life["相对活力p"] = life["近3月月均销量"] / life["峰值3月均销量"].replace(0, np.nan)
life["上架月龄"] = [((DATA_END_V1 - prod.set_index("product_base").loc[i, "launch_date"]).days / 30.4)
                for i in life.index]

def stage(row):
    g, p, age = row["增长率g"], row["相对活力p"], row["上架月龄"]
    if pd.isna(g):
        return "衰退期" if row["近3月月均销量"] < 1 else "成熟期"
    if age < 9:
        return "导入期"
    if g >= 0.10 and p >= 0.40:
        return "成长期"
    if g <= -0.10 or p < 0.30:
        return "衰退期"
    return "成熟期"

life["生命周期阶段"] = life.apply(stage, axis=1)
life = life.reset_index().merge(prod[["product_base", "product_name", "category", "cost_cny",
                                      "list_price_cny"]], on="product_base", how="left")
life["近3月月均销量"] = life["近3月月均销量"].round(2)
life["峰值3月均销量"] = life["峰值3月均销量"].round(2)
life["上架月龄"] = life["上架月龄"].round(1)
life.to_csv(OUT / "生命周期阶段.csv", index=False, encoding="utf-8-sig")

# ============================================================
# 口径 8：选品评分（0-100）
#   子项：规模(净GMV百分位) 25 + 盈利(毛利率) 25 + 增长(增长率) 20
#         + 质量(退款率) 15 + 效率(广告占比) 15
#   缺失库存周转单列说明，不计入评分（避免虚构）
# ============================================================
sku = agg_block(m[m.month <= "2026-11"], ["platform", "product_base"])
sku = sku.merge(prod[["product_base", "category", "product_name"]], on="product_base")
last3 = m[(m.month >= "2026-09") & (m.month <= "2026-11")].groupby(["platform", "product_base"])["gmv_cny"].sum()
pre3g = m[(m.month >= "2026-06") & (m.month <= "2026-08")].groupby(["platform", "product_base"])["gmv_cny"].sum()
sku["近3月GMV"] = sku.set_index(["platform", "product_base"]).index.map(last3).astype(float)
sku["前3月GMV"] = sku.set_index(["platform", "product_base"]).index.map(pre3g).astype(float)
sku["GMV增长率"] = (sku["近3月GMV"] - sku["前3月GMV"]) / sku["前3月GMV"].replace(0, np.nan)
sku["GMV增长率"] = sku["GMV增长率"].replace([np.inf, -np.inf], np.nan).fillna(0)

def pct_rank(s, ascending=True):
    return s.rank(pct=True, ascending=ascending) * 100

sku["规模分"] = pct_rank(sku["net_gmv"]) * 0.25
sku["盈利分"] = pct_rank(sku["gross_margin"]) * 0.25
sku["增长分"] = pct_rank(sku["GMV增长率"]) * 0.20
sku["质量分"] = pct_rank(sku["refund_rate"], ascending=False) * 0.15
sku["效率分"] = pct_rank(sku["ad_ratio"], ascending=False) * 0.15
sku["评分"] = (sku[["规模分", "盈利分", "增长分", "质量分", "效率分"]].sum(axis=1)).round(1)
sku["评级"] = pd.cut(sku["评分"], [0, 40, 60, 75, 90, 101],
                   labels=["清仓", "观察", "维持", "加码", "重点加码"], right=False)

life_map = life.set_index("product_base")["生命周期阶段"]
sku["生命周期阶段"] = sku.product_base.map(life_map)
turn_map = turn.set_index("product_base")["turnover_days"]
sku["库存周转天数"] = sku.product_base.map(turn_map)
sku["库存状态"] = np.where(sku["库存周转天数"].isna(), "库存数据缺失", "可算")
sku = sku.drop(columns=["refund_cny_bymonth"], errors="ignore")
sku.sort_values("评分", ascending=False).to_csv(OUT / "选品评分卡.csv", index=False, encoding="utf-8-sig")

# ============================================================
# 核心 KPI（v1：截至 2026-11-30；v2：含增量到 2027-02-28）
# ============================================================
def kpi(df):
    g = df.gmv_cny.sum(); n = df.net_gmv.sum(); r = df.refund_cny.sum()
    a = df.ad_cny.sum(); u = df.units.sum(); ru = df.refund_units.sum()
    gp = n - df.cogs.sum()
    return {"GMV_CNY": round(g, 2), "净GMV_CNY": round(n, 2), "退款金额_CNY": round(r, 2),
            "退款率": round(r / g, 5), "广告占比": round(a / g, 5), "销量": int(u),
            "退款件数": int(ru), "件数退款率": round(ru / u, 5),
            "毛利_CNY": round(gp, 2), "毛利率": round(gp / n, 5)}

k = {"v1_全期": kpi(m[m.month <= "2026-11"]), "v2_含增量": kpi(m), "v1_增量期TikTok": kpi(m[m.month > "2026-11"])}
k["平台_v1"] = {r.platform: kpi(m[(m.platform == r.platform) & (m.month <= "2026-11")])
              for r in plat.itertuples()}
k["平台_v2"] = {r.platform: kpi(m[m.platform == r.platform]) for r in plat.itertuples()}
k["生命周期分布"] = life["生命周期阶段"].value_counts().to_dict()
k["评分分布"] = sku["评级"].value_counts().astype(int).to_dict()

# 月末汇率对照（口径敏感性）
fx_m = fx.copy()
fx_m["ym"] = fx_m.date.dt.to_period("M").astype(str)
fx_eom = fx_m.sort_values("date").groupby(["ym", "currency"]).tail(1).set_index(["ym", "currency"])["rate_to_cny"]
s2 = sales.copy()
s2["ym"] = s2.date.dt.to_period("M").astype(str)
s2["rate_eom"] = [fx_eom.get((y, c), np.nan) for y, c in zip(s2.ym, s2.currency)]
s2["gmv_eom"] = s2.revenue_local * s2.rate_eom
v1 = s2[s2.date <= DATA_END_V1]
k["口径敏感性_汇率"] = {
    "下单日汇率_GMV": round(v1.revenue_cny.sum(), 2),
    "月末汇率_GMV": round(v1.gmv_eom.sum(), 2),
    "差异": round(v1.gmv_eom.sum() - v1.revenue_cny.sum(), 2),
    "差异率": round((v1.gmv_eom.sum() / v1.revenue_cny.sum() - 1), 5),
}

with open(OUT / "kpi.json", "w", encoding="utf-8") as f:
    json.dump(k, f, ensure_ascii=False, indent=2)

print(json.dumps(k, ensure_ascii=False, indent=2))
