"""SVG → PNG (двойная плотность) через headless Chrome.

Запуск: python3 diagrams/tools/render_svg.py <файл.svg>...
"""

import re
import subprocess
import sys
import tempfile
from pathlib import Path

CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"


def render(svg: Path) -> None:
    text = svg.read_text(encoding="utf-8")
    head = text[:2000]
    w = float(re.search(r'\bwidth="([\d.]+)(?:px)?"', head).group(1))
    h = float(re.search(r'\bheight="([\d.]+)(?:px)?"', head).group(1))
    with tempfile.TemporaryDirectory() as tmp:
        wrap = Path(tmp) / "wrap.html"
        wrap.write_text(f'<!doctype html><html><body style="margin:0;background:#fff">'
                        f'<img src="{svg.resolve().as_uri()}" width="{w}" height="{h}"></body></html>',
                        encoding="utf-8")
        png = svg.with_suffix(".png")
        subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--hide-scrollbars", "--no-first-run",
                        "--allow-file-access-from-files", f"--window-size={int(w) + 1},{int(h) + 1}",
                        "--force-device-scale-factor=2", f"--screenshot={png}", wrap.as_uri()],
                       capture_output=True, timeout=120, check=True)
        print(f"{png.name}: {int(w)}×{int(h)} px (×2)")


if __name__ == "__main__":
    for f in sys.argv[1:]:
        render(Path(f))
