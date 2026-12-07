# -*- coding: utf-8 -*-
"""
第五步：生成单文件交互看板（03_应用/选品看板.html）
作者：202471029 张明扬
运行：python 05_看板.py
说明：把 02_分析/中间结果 的月度明细内嵌为 JSON，浏览器打开即用，无需联网、无需服务器。
"""
import json
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
MID = ROOT / "02_分析" / "中间结果"
CLEAN = ROOT / "01_数据" / "清洗后数据"
OUT = ROOT / "03_应用" / "选品看板.html"

m = pd.read_csv(MID / "月度_平台_SKU_指标.csv")
sku = pd.read_csv(MID / "选品评分卡.csv")
life = pd.read_csv(MID / "生命周期阶段.csv")
turn = pd.read_csv(MID / "库存周转.csv")
prod = pd.read_csv(CLEAN / "products_clean.csv", encoding="utf-8-sig").drop_duplicates("product_base")

cat = prod.set_index("product_base")["category"].to_dict()
stage = life.set_index("product_base")["生命周期阶段"].to_dict()
turn_map = {r.product_base: (None if pd.isna(r.turnover_days) else round(float(r.turnover_days), 1))
            for r in turn.itertuples()}

# ---------- 决策建议：评分 × 生命周期 × 库存 ----------
score_map, rec_map = {}, {}
for r in sku.itertuples():
    k = f"{r.platform}|{r.product_base}"
    s = float(r.评分)
    score_map[k] = round(s, 1)
    st = stage.get(r.product_base)
    td = turn_map.get(r.product_base)
    if s >= 75 and st in ("成长期", "成熟期"):
        rec = "加码"
    elif s >= 75 and st == "衰退期":
        rec = "收割"
    elif s < 40 or (st == "衰退期" and s < 60):
        rec = "清仓"
    elif st == "衰退期" and td is not None and td > 120:
        rec = "清仓"
    elif s >= 60:
        rec = "维持"
    else:
        rec = "观察"
    rec_map[k] = rec

rows = []
for r in m.itertuples():
    rows.append([
        r.platform, r.product_base, r.month,
        round(float(r.gmv_cny), 2), round(float(r.net_gmv), 2), round(float(r.ad_cny), 2),
        round(float(r.refund_cny), 2), int(r.units), round(float(r.cogs), 2),
        round(float(r.gross_profit), 2),
    ])

metric = {
    "months": sorted(m.month.unique().tolist()),
    "cat": cat,
    "stage": stage,
    "score": score_map,
    "rec": rec_map,
    "turn": turn_map,
}

tpl = (HERE / "template_看板.html").read_text(encoding="utf-8")
html = tpl.replace("__DATA__", json.dumps({"r": rows}, ensure_ascii=False, separators=(",", ":"))) \
          .replace("__METRIC__", json.dumps(metric, ensure_ascii=False, separators=(",", ":")))
OUT.write_text(html, encoding="utf-8")
print("saved", OUT, round(len(html) / 1024), "KB; 明细行数", len(rows))
print("决策分布:", pd.Series(list(rec_map.values())).value_counts().to_dict())
