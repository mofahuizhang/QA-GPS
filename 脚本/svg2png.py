# -*- coding: utf-8 -*-
"""把 图解/*.svg 用 Edge headless 截成白底 PNG（2 倍图）"""
import subprocess, os, glob, re, shutil
from urllib.parse import quote
from PIL import Image

BASE = r"C:\Users\Lenovo\AppData\Roaming\Trae CN\ModularData\ai-agent\work-mode-projects\6a376a20f98dca15025dda04\QA-GPS 发布工程\图解"
PNG = os.path.join(BASE, "png")
os.makedirs(PNG, exist_ok=True)
EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

# 用包装 HTML 保证纯白底、无边距
WRAP = os.path.join(PNG, "_wrap.html")

for svg in sorted(glob.glob(os.path.join(BASE, "*.svg"))):
    txt = open(svg, encoding="utf-8").read()
    m = re.search(r'width="(\d+)"\s+height="(\d+)"', txt)
    w, h = int(m.group(1)), int(m.group(2))
    name = os.path.splitext(os.path.basename(svg))[0]
    html = f"""<!doctype html><html><head><meta charset="utf-8">
<style>html,body{{margin:0;padding:0;background:#ffffff;}}
svg{{display:block;}}</style></head><body>
{txt}
</body></html>"""
    open(WRAP, "w", encoding="utf-8").write(html)
    out = os.path.join(PNG, name + ".png")
    url = "file:///" + quote(WRAP.replace("\\", "/"), safe="/:")
    subprocess.run([EDGE, "--headless", "--disable-gpu", "--hide-scrollbars",
                    "--default-background-color=FFFFFF",
                    "--force-device-scale-factor=2",
                    f"--window-size={w},{h}",
                    f"--screenshot={out}", url],
                   capture_output=True)
    if os.path.exists(out):
        im = Image.open(out)
        print(f"{name}: {im.size}")
    else:
        print(f"{name}: FAILED")
