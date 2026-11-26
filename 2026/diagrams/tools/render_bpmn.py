"""Рендер .bpmn в SVG и PNG через bpmn-js в headless Chrome.

bpmn-js (viewer) импортирует XML и экспортирует SVG; затем SVG снимается в PNG с двойной плотностью.

Запуск: python3 diagrams/tools/render_bpmn.py <путь к bpmn-viewer.production.min.js> <файл.bpmn>...
"""

import html
import re
import subprocess
import sys
import tempfile
from pathlib import Path

CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
PNG_DIR = Path(__file__).resolve().parents[1] / "png"

PAGE = """<!doctype html><html><head><meta charset="utf-8"></head>
<body style="margin:0"><div id="c" style="width:4200px;height:2400px"></div><pre id="out"></pre>
<script src="{viewer}"></script>
<script>
const xml = {xml};
const viewer = new BpmnJS({{container: '#c', textRenderer: {{
  defaultStyle: {{fontFamily: 'Arial, sans-serif', fontSize: '14px', lineHeight: 1.15}},
  externalStyle: {{fontSize: '13px'}} }} }});
viewer.importXML(xml).then(r => viewer.saveSVG()).then(({{svg}}) => {{
  document.getElementById('out').textContent = svg;
}}).catch(e => {{ document.getElementById('out').textContent = 'ERROR ' + e; }});
</script></body></html>"""


def chrome(*args: str) -> str:
    res = subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-first-run", "--hide-scrollbars",
                          "--allow-file-access-from-files", *args], capture_output=True, text=True, timeout=120)
    return res.stdout


def render(viewer_js: Path, bpmn: Path) -> None:
    import json

    with tempfile.TemporaryDirectory() as tmp:
        page = Path(tmp) / "page.html"
        page.write_text(PAGE.format(viewer=viewer_js.as_uri(), xml=json.dumps(bpmn.read_text(encoding="utf-8"))),
                        encoding="utf-8")
        dom = chrome("--virtual-time-budget=15000", "--dump-dom", page.as_uri())
        m = re.search(r'<pre id="out">(.*?)</pre>', dom, re.S)
        if not m or m.group(1).startswith("ERROR") or not m.group(1).strip():
            sys.exit(f"{bpmn.name}: импорт не удался: {m.group(1)[:300] if m else dom[:300]}")
        svg = html.unescape(m.group(1))
        svg_path = PNG_DIR / f"{bpmn.stem}.svg"
        PNG_DIR.mkdir(parents=True, exist_ok=True)
        svg_path.write_text(svg, encoding="utf-8")

        w = float(re.search(r'width="([\d.]+)"', svg).group(1))
        h = float(re.search(r'height="([\d.]+)"', svg).group(1))
        wrap = Path(tmp) / "wrap.html"
        wrap.write_text(f'<!doctype html><html><body style="margin:0;background:#fff">'
                        f'<img src="{svg_path.as_uri()}" width="{w}" height="{h}"></body></html>', encoding="utf-8")
        png = PNG_DIR / f"{bpmn.stem}.png"
        chrome(f"--window-size={int(w) + 1},{int(h) + 1}", "--force-device-scale-factor=2",
               f"--screenshot={png}", wrap.as_uri())
        print(f"{png.name}: {int(w)}×{int(h)} px (×2)")


if __name__ == "__main__":
    viewer = Path(sys.argv[1]).resolve()
    for f in sys.argv[2:]:
        render(viewer, Path(f).resolve())
