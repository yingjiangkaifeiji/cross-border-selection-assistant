# 作者：202471029 张明扬 —— 生成代码截图（带个性化标识：脚本文头部含姓名学号注释）
# 依赖：pygments、chromium（无头截图）
from pathlib import Path
import subprocess
from pygments import highlight
from pygments.lexers import PythonLexer
from pygments.formatters import HtmlFormatter

ROOT = Path(__file__).resolve().parents[2]
OUT = Path(__file__).resolve().parent
JOBS = [("01_清洗.py", 1, 46), ("02_指标计算.py", 1, 44),
        ("07_报告.py", 150, 34), ("09_权重敏感性.py", 1, 34)]

CSS = HtmlFormatter(style="default").get_style_defs(".hl")
for fname, start, n in JOBS:
    src = (ROOT / "01_数据/清洗脚本" / fname) if fname.startswith("01_") else (ROOT / "02_分析/计算脚本" / fname)
    lines = src.read_text(encoding="utf-8").splitlines()
    code = "\n".join(f"{i:>4}  {l}" for i, l in enumerate(lines[start - 1:start - 1 + n], start))
    html = f"""<html><head><meta charset="utf-8"><style>
    body{{margin:0;background:#fff;font-family:Consolas,'DejaVu Sans Mono',monospace}}
    .bar{{background:#2f3640;color:#f5f6fa;padding:10px 16px;font-size:15px}}
    .bar b{{color:#7bed9f}}
    pre{{margin:0;padding:14px 16px;font-size:15px;line-height:1.55;white-space:pre}}
    {CSS}</style></head><body>
    <div class="bar">● {fname}（第 {start}—{start+n-1} 行）　作者：<b>202471029 张明扬</b>　题目 G</div>
    <pre>{highlight(code, PythonLexer(), HtmlFormatter(nowrap=True))}</pre>
    </body></html>"""
    hp = Path("/tmp/_code.html"); hp.write_text(html, encoding="utf-8")
    png = OUT / f"代码_{fname.replace('.py','')}.png"
    subprocess.run(["/usr/local/bin/chromium", "--headless", "--no-sandbox", "--disable-gpu",
                    "--hide-scrollbars", f"--window-size=1500,{120 + n * 23}",
                    f"--screenshot={png}", f"file://{hp}"], capture_output=True)
    from PIL import Image
    im = Image.open(png).convert("RGB")
    w, h = im.size; px = im.load(); last = h - 1
    while last > 0 and all(sum(px[x, last]) > 720 for x in range(0, w, 7)):
        last -= 1
    im.crop((0, 0, w, min(h, last + 30))).save(png)
    print("写出", png.name, Image.open(png).size)
