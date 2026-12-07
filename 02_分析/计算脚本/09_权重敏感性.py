# 作者：202471029 张明扬 —— 选品评分卡权重敏感性（评分细则“调优/多方案对比”）
from pathlib import Path
import pandas as pd
ROOT = Path(__file__).resolve().parents[2]
sku = pd.read_csv(ROOT / "02_分析/中间结果/选品评分卡.csv", encoding="utf-8-sig")
cols = ["net_gmv", "gross_margin", "GMV增长率", "refund_rate", "ad_ratio"]
asc = [True, True, True, False, False]
for c, a in zip(cols, asc):
    sku["p_" + c] = sku[c].rank(pct=True, ascending=a) * 100

SCHEMES = {
    "W0 等权": dict(net_gmv=20, gross_margin=20, **{"GMV增长率": 20, "refund_rate": 20, "ad_ratio": 20}),
    "W1 现行(25/25/20/15/15)": dict(net_gmv=25, gross_margin=25, **{"GMV增长率": 20, "refund_rate": 15, "ad_ratio": 15}),
    "W2 利润优先(15/40/20/15/10)": dict(net_gmv=15, gross_margin=40, **{"GMV增长率": 20, "refund_rate": 15, "ad_ratio": 10}),
    "W3 增长优先(15/20/40/15/10)": dict(net_gmv=15, gross_margin=20, **{"GMV增长率": 40, "refund_rate": 15, "ad_ratio": 10}),
}
res, scores = [], {}
for name, w in SCHEMES.items():
    s = sum(sku["p_" + c] * w[c] / 100 for c in cols)
    scores[name] = s
    res.append({"方案": name, "权重": "/".join(str(w[c]) for c in cols),
                "加码+重点加码(≥75)": int((s >= 75).sum()), "清仓(<40)": int((s < 40).sum()),
                "TOP20名单": "、".join(f"{a}|{b}" for a, b in
                                     sku.assign(s=s).nlargest(20, "s")[["platform", "product_base"]].values)})
sc = pd.DataFrame(scores)
base = "W1 现行(25/25/20/15/15)"
out = []
for name in SCHEMES:
    if name == base:
        continue
    rho = sc[base].corr(sc[name], method="spearman")
    top_b = set(sku.assign(s=sc[base]).nlargest(20, "s").index)
    top_n = set(sku.assign(s=sc[name]).nlargest(20, "s").index)
    add_b = set(sku.index[sc[base] >= 75]); add_n = set(sku.index[sc[name] >= 75])
    clear_b = set(sku.index[sc[base] < 40]); clear_n = set(sku.index[sc[name] < 40])
    out.append({"对比方案": name, "排名Spearman": round(rho, 3),
                "TOP20重合": f"{len(top_b & top_n)}/20",
                "加码名单重合": f"{len(add_b & add_n)}/{len(add_b)}",
                "清仓名单重合": f"{len(clear_b & clear_n)}/{len(clear_b)}"})
pd.DataFrame(out).to_csv(ROOT / "02_分析/中间结果/权重敏感性.csv", index=False, encoding="utf-8-sig")
pd.DataFrame(res).to_csv(ROOT / "06_过程/权重敏感性_方案清单.csv", index=False, encoding="utf-8-sig")
print(pd.DataFrame(out).to_string(index=False)); print(pd.DataFrame(res)[["方案", "加码+重点加码(≥75)", "清仓(<40)"]].to_string(index=False))
