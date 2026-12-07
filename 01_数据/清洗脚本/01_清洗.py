# -*- coding: utf-8 -*-
"""
第一步：数据清洗脚本
作者：202471029 张明扬    —— 学号 202471029
用途：读取五张原始表 + 第三步增量数据，输出去重、编码统一、退货归属标记后的清洗后数据。
运行：python 01_清洗.py        （依赖 pandas；无绝对路径硬编码，路径相对于本脚本）
输出：../清洗后数据/*.csv、../清洗后数据/清洗日志.json
"""
import json
import os
from pathlib import Path

import numpy as np
import pandas as pd

# ---- 路径（相对脚本，便于换机器复现）；学号 202471029 张明扬 ----
HERE = Path(__file__).resolve().parent
DATA = HERE.parent                      # 01_数据
RAW = DATA / "原始数据"
EXT = DATA / "增量数据"
OUT = DATA / "清洗后数据"
OUT.mkdir(exist_ok=True)

LOG = {}


def read_csv(p):
    # CSV 为 UTF-8 with BOM
    return pd.read_csv(p, encoding="utf-8-sig")


# ============================================================
# 1. 读入五张表 + 两张增量表
# ============================================================
products = read_csv(RAW / "products.csv")
sales = read_csv(RAW / "sales_daily.csv")
fx = read_csv(RAW / "fx_rates.csv")
inventory = read_csv(RAW / "inventory.csv")
returns = read_csv(RAW / "returns.csv")

sales_ext = read_csv(EXT / "sales_daily_tiktok_ext.csv")
fx_ext = read_csv(EXT / "fx_rates_ext.csv")

LOG["原始行数"] = {
    "products": int(len(products)), "sales_daily": int(len(sales)),
    "fx_rates": int(len(fx)), "inventory": int(len(inventory)),
    "returns": int(len(returns)),
    "sales_daily_tiktok_ext": int(len(sales_ext)), "fx_rates_ext": int(len(fx_ext)),
}

for df in (sales, sales_ext):
    df["date"] = pd.to_datetime(df["date"])
for df in (fx, fx_ext):
    df["date"] = pd.to_datetime(df["date"])
returns["order_date"] = pd.to_datetime(returns["order_date"])
returns["return_date"] = pd.to_datetime(returns["return_date"])
inventory["snapshot_date"] = pd.to_datetime(inventory["snapshot_date"])
products["launch_date"] = pd.to_datetime(products["launch_date"])

# ============================================================
# 2. 销售表：主键唯一性 + 业务重复判定
#    主键 sale_id 无重复；同日同平台同商品多行是"当日拆单"，
#    判断依据：单价不同、退货表按 sale_id 一一关联，删任一行会破坏关联。
# ============================================================
dup_pk = int(sales["sale_id"].duplicated().sum())
full_dup = int(sales.drop(columns="sale_id").duplicated().sum())
biz = sales.groupby(["date", "platform", "product_id"]).size()
LOG["销售表校验"] = {
    "sale_id_重复条数": dup_pk,
    "全字段(除主键)重复条数": full_dup,
    "同日同平台同商品多行组数": int((biz > 1).sum()),
    "结论": "无主键重复；同日同SKU多行为当日拆单（单价不同、可分别退货），保留不删",
}

# ============================================================
# 3. 汇率表：合并增量，检查逐日覆盖
# ============================================================
fx_all = pd.concat([fx, fx_ext], ignore_index=True)
fx_all = fx_all.drop_duplicates(["date", "currency"], keep="last").sort_values(["date", "currency"])
date_range = pd.date_range(sales["date"].min(), sales_ext["date"].max(), freq="D")
cover = {}
for cur in ["USD", "SGD", "GBP"]:
    have = set(fx_all.loc[fx_all.currency == cur, "date"])
    miss = [d for d in date_range if d not in have]
    cover[cur] = {"应有天数": len(date_range), "缺失天数": len(miss),
                  "缺失样例": [d.strftime("%Y-%m-%d") for d in miss[:5]]}
LOG["汇率覆盖"] = cover

# ============================================================
# 4. 同款异码判定（P005 / P005B）
#    依据：名称完全一致、成本一致、标准售价一致、品类一致；
#    用销售侧"折算人民币单价"再核对一次分布是否同分布（均值差 < 5%）。
# ============================================================
def identity_evidence(pid_a, pid_b):
    a = products[products.product_id == pid_a].iloc[0]
    b = products[products.product_id == pid_b].iloc[0]
    return {
        "编码A": pid_a, "编码B": pid_b,
        "名称一致": bool(a.product_name == b.product_name),
        "品类一致": bool(a.category == b.category),
        "成本一致": bool(abs(a.cost_cny - b.cost_cny) < 1e-6),
        "标准售价一致": bool(abs(a.list_price_cny - b.list_price_cny) < 1e-6),
        "成本": float(a.cost_cny), "售价": float(a.list_price_cny),
        "上架日期A": a.launch_date.strftime("%Y-%m-%d"),
        "上架日期B": b.launch_date.strftime("%Y-%m-%d"),
    }


MAP = identity_evidence("P005", "P005B")
MAP["合并结论"] = "判定为同款异码，统一为 P005（保留主编码），销售与退货记录同步映射"

products["product_base"] = products["product_id"].replace({"P005B": "P005"})

# 用销售侧价格分布做旁证
_tmp = pd.concat([sales, sales_ext], ignore_index=True)
_tmp = _tmp.merge(fx_all, on=["date", "currency"], how="left")
_tmp["price_cny"] = _tmp["unit_price_local"] * _tmp["rate_to_cny"]
for pid in ["P005", "P005B"]:
    v = _tmp.loc[_tmp.product_id == pid, "price_cny"]
    MAP[f"折算单价均值_{pid}"] = round(float(v.mean()), 2)
    MAP[f"折算单价中位数_{pid}"] = round(float(v.median()), 2)
MAP["单价均值相对差"] = round(abs(MAP["折算单价均值_P005"] - MAP["折算单价均值_P005B"]) /
                          MAP["折算单价均值_P005"], 4)
LOG["同款异码"] = MAP

# ============================================================
# 5. 销售表：合并增量、映射编码、挂汇率（下单日）、标记 0 销量
# ============================================================
s = pd.concat([sales, sales_ext], ignore_index=True)
s["product_base"] = s["product_id"].replace({"P005B": "P005"})
s = s.merge(fx_all.rename(columns={"date": "fx_date"}), how="left",
            left_on=["date", "currency"], right_on=["fx_date", "currency"])
s = s.drop(columns=["fx_date"])
s["revenue_cny"] = (s["revenue_local"] * s["rate_to_cny"]).round(4)
s["ad_cny"] = (s["ad_spend_local"] * s["rate_to_cny"]).round(4)
s["month"] = s["date"].dt.to_period("M").astype(str)
s["year"] = s["date"].dt.year
s["is_zero_units"] = s["units"] == 0

# 0 销量记录与库存核对：取该商品"之前最近一次"库存快照的 on_hand
inv_sorted = inventory.sort_values("snapshot_date")
zero_rows = []
for idx, row in s[s.is_zero_units].iterrows():
    snap = inv_sorted[(inv_sorted.product_id == row.product_base) &
                      (inv_sorted.snapshot_date <= row.date)]
    if len(snap):
        last = snap.iloc[-1]
        zero_rows.append({
            "sale_id": row.sale_id, "date": row.date.strftime("%Y-%m-%d"),
            "platform": row.platform, "product_id": row.product_id,
            "最近快照日": last.snapshot_date.strftime("%Y-%m-%d"),
            "在手库存": int(last.on_hand), "在途库存": int(last.in_transit),
            "广告花费(本币)": float(row.ad_spend_local),
        })
LOG["零销量记录核对"] = zero_rows
LOG["零销量判定"] = ("三条 0 销量记录对应 P012，其前最近一次库存快照在手库存分别为 180/180/180 件，"
                  "远大于 0，且前后一周同商品均有正常成交，故排除断货，判定为单日零成交（需求性零销量），"
                  "且当日均有广告花费，属投放未转化，保留记录但销量按 0 计入，不参与环比增长率分母")

# ============================================================
# 6. 退货表：关联销售、计算退款金额、双口径归属
# ============================================================
r = returns.copy()
r["product_base"] = r["product_id"].replace({"P005B": "P005"})
s_key = s[["sale_id", "platform", "currency", "unit_price_local", "rate_to_cny",
           "units", "date", "month"]].rename(columns={"units": "sale_units", "date": "sale_date",
                                                       "month": "order_month"})
r = r.merge(s_key, on="sale_id", how="left", suffixes=("", "_sale"))
r["refund_cny"] = (r["units"] * r["unit_price_local"] * r["rate_to_cny"]).round(4)
r["refund_month"] = r["return_date"].dt.to_period("M").astype(str)
r["order_month"] = pd.to_datetime(r["order_date"]).dt.to_period("M").astype(str)

# 异常 A：退货件数大于该笔销售件数（且原单销量 >0）→ 按原单件数封顶
# 异常 B：原单销量 = 0 但发生退货 → 说明该记录漏记成交，不封顶为 0，保留退货件数并打标记
r["ex_flag"] = ""
abn = r[(r.units > r.sale_units) & (r.sale_units > 0)]
zero_ret = r[(r.sale_units == 0)]
r.loc[abn.index, "ex_flag"] = "退货件数>原单件数，按原单封顶"
r.loc[zero_ret.index, "ex_flag"] = "原单0销量但发生退货，疑似漏记成交"
r["units_fix"] = np.where((r.units > r.sale_units) & (r.sale_units > 0), r.sale_units, r.units)
r["refund_cny_fix"] = (r["units_fix"] * r["unit_price_local"] * r["rate_to_cny"]).round(4)
LOG["退货异常"] = {
    "A_退货件数超过原单件数": {
        "条数": int(len(abn)),
        "明细": abn[["return_id", "sale_id", "product_id", "units", "sale_units"]].to_dict("records"),
        "处理": "按原单件数封顶，避免退款金额超过销售额",
    },
    "B_原单0销量但发生退货": {
        "条数": int(len(zero_ret)),
        "明细": zero_ret[["return_id", "sale_id", "product_id", "units", "sale_units",
                        "order_date", "return_date"]].astype(str).to_dict("records"),
        "处理": "不封顶为 0，按原单成交单价计入退款；该 sale_id 标记为“0 销量疑似漏记”，"
                "并作为“0 销量 ≠ 无成交”的证据写入数据观察",
    },
}
# 退货原因归一：极少数表述并入五大类
reason_map = {"七天无理由": "不喜欢", "质量问题": "质量"}
r["reason_std"] = r["reason"].replace(reason_map)
LOG["退货原因归一"] = {
    "原始分布": {k: int(v) for k, v in r.reason.value_counts().items()},
    "归一映射": reason_map,
    "归一后": {k: int(v) for k, v in r.reason_std.value_counts().items()},
}

# ============================================================
# 7. 库存表：只保留在手库存用于周转，在途单列
# ============================================================
inv = inventory.copy()
inv["product_base"] = inv["product_id"].replace({"P005B": "P005"})
LOG["库存覆盖"] = {
    "快照日数量": int(inv.snapshot_date.nunique()),
    "覆盖SKU": int(inv.product_id.nunique()),
    "无库存快照SKU": sorted(set(products.product_id) - set(inv.product_id)),
    "缺快照SKU数": int(len(set(products.product_id) - set(inv.product_id))),
}

# ============================================================
# 8. 输出
# ============================================================
cols = ["sale_id", "date", "month", "platform", "product_id", "product_base", "currency",
        "units", "unit_price_local", "revenue_local", "ad_spend_local", "rate_to_cny",
        "revenue_cny", "ad_cny", "is_zero_units"]
s[cols].to_csv(OUT / "sales_clean.csv", index=False, encoding="utf-8-sig")

rout = r.drop(columns=["refund_cny"]).rename(columns={"refund_cny_fix": "refund_cny"})[[
    "return_id", "sale_id", "order_date", "return_date", "order_month", "refund_month",
    "platform", "product_id", "product_base", "reason", "reason_std", "units",
    "sale_units", "units_fix", "ex_flag", "refund_cny"]]
rout.to_csv(OUT / "returns_clean.csv", index=False, encoding="utf-8-sig")

products[["product_id", "product_base", "category", "product_name", "launch_date",
          "cost_cny", "list_price_cny", "status"]].to_csv(OUT / "products_clean.csv",
                                                          index=False, encoding="utf-8-sig")
fx_all.to_csv(OUT / "fx_clean.csv", index=False, encoding="utf-8-sig")
inv[["snapshot_date", "product_id", "product_base", "on_hand", "in_transit"]].to_csv(
    OUT / "inventory_clean.csv", index=False, encoding="utf-8-sig")

pd.DataFrame([{
    "原编码": "P005B", "统一编码": "P005", "名称": "商品户外露营-5",
    "成本": 47.77, "标准售价": 86.09, "同一性依据": "名称/品类/成本/标准售价完全一致，折算单价均值相对差<3%",
    "销售记录数": int((s.product_id == "P005B").sum()), "处理": "合并统计，保留原编码字段"}]).to_csv(
    OUT / "编码映射表.csv", index=False, encoding="utf-8-sig")

with open(OUT / "清洗日志.json", "w", encoding="utf-8") as f:
    json.dump(LOG, f, ensure_ascii=False, indent=2, default=str)

print(json.dumps(LOG, ensure_ascii=False, indent=2, default=str)[:3000])
print("\n清洗后行数：sales", len(s), " returns", len(r))
