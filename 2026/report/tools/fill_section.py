"""Точечное заполнение разделов рабочего документа текстом из report/text/*.md.

Заменяется только содержимое между заголовком раздела и следующим заголовком; остальной документ
(в том числе ручные правки в Word в других разделах) не трогается. Используются только стили документа.

Разметка файла раздела:
  # Заголовок                       — точный текст заголовка в документе (первая строка файла)
  абзацы через пустую строку        — «Normal»; **жирный**, *курсив*, ==выделение==
  - пункт                           — «марк_список»
  Таблица 1.1 — Название {cols=30,70}
  | Заголовок | ... |               — таблица; вторая строка |---| отделяет шапку
  ![Рисунок 2.1 — Название](путь){width=160 landscape}
  $$ LaTeX $$ (2.1)                 — формула (OMML через pandoc) с номером справа
  где X — ...                       — пояснения к формуле («ГДЕ»), продолжения строк с двух пробелов
  ```listing Листинг 3.1 — Название — листинг; внутри можно @include путь [от-до]
  @appendix А | Название            — заголовок приложения (с новой страницы)
  @sources                          — список источников в порядке первого упоминания
  [@ключ] / [@a; @b]                — ссылка на источник из report/text/sources.md

Запуск из каталога 2026/:
  uv run --with python-docx python report/tools/fill_section.py report/text/10_intro.md [...]
  uv run --with python-docx python report/tools/fill_section.py --all
"""

import copy
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm

ROOT = Path(__file__).resolve().parents[2]  # 2026/
REPORT = ROOT / "report"
DOC = REPORT / "Отчет_Винокур_ИКБО-40-24.docx"
TEXT = REPORT / "text"
SOURCES = TEXT / "sources.md"
W = nsdecls("w")
WM = nsdecls("w", "m")

HEADING_STYLES = {"1a", "a0", "23", "af8"}  # Heading 1, Заг_с_цифрой, 2 ур, Body Text (СОДЕРЖАНИЕ)
TEXT_WIDTH_TW = 9638
LANDSCAPE_TEXT_MM = 257


# ---------------------------------------------------------------- источники

def load_sources() -> dict[str, str]:
    out = {}
    for line in SOURCES.read_text(encoding="utf-8").splitlines():
        if "|" in line and not line.startswith("#"):
            key, entry = line.split("|", 1)
            out[key.strip()] = entry.strip()
    return out


CITE_RX = re.compile(r"\[(@[^\]]+)\]")


def citation_order() -> list[str]:
    order: list[str] = []
    for f in sorted(TEXT.glob("[0-9]*.md")):
        for m in CITE_RX.finditer(f.read_text(encoding="utf-8")):
            for part in m.group(1).split(";"):
                key = part.strip().lstrip("@").split(",")[0].strip()
                if key not in order:
                    order.append(key)
    return order


def resolve_citations(text: str, order: list[str]) -> str:
    def repl(m):
        parts = []
        for part in m.group(1).split(";"):
            key, *page = part.strip().lstrip("@").split(",", 1)
            key = key.strip()
            if key not in order:
                sys.exit(f"неизвестный источник: {key}")
            parts.append(str(order.index(key) + 1) + ("," + page[0] if page else ""))
        return "[" + ", ".join(parts) + "]"

    return CITE_RX.sub(repl, text)


# ---------------------------------------------------------------- построение элементов

def esc(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def runs(text: str) -> str:
    """Inline-разметка: **жирный**, *курсив*, ==выделение==, `моноширинный`."""
    out = []
    for tok in re.split(r"(\*\*.+?\*\*|==.+?==|`.+?`|_\{.+?\}|(?<!\*)\*[^*\s][^*]*?\*(?!\*))", text):
        if not tok:
            continue
        rpr = ""
        if tok.startswith("**"):
            tok, rpr = tok[2:-2], "<w:b/>"
        elif tok.startswith("=="):
            tok, rpr = tok[2:-2], '<w:highlight w:val="yellow"/>'
        elif tok.startswith("_{"):
            tok, rpr = tok[2:-1], '<w:vertAlign w:val="subscript"/>'
        elif tok.startswith("`"):
            tok, rpr = tok[1:-1], '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/>'
        elif tok.startswith("*") and tok.endswith("*"):
            tok, rpr = tok[1:-1], "<w:i/>"
        out.append(f'<w:r>{"<w:rPr>" + rpr + "</w:rPr>" if rpr else ""}'
                   f'<w:t xml:space="preserve">{esc(tok)}</w:t></w:r>')
    return "".join(out)


def para(style: str, text: str = "", extra_ppr: str = "", raw_runs: str | None = None):
    body = raw_runs if raw_runs is not None else runs(text)
    return parse_xml(f'<w:p {W}><w:pPr><w:pStyle w:val="{style}"/>{extra_ppr}</w:pPr>{body}</w:p>')


def table(caption: str, rows: list[list[str]], cols: list[float] | None):
    n = len(rows[0])
    cols = cols or [1.0] * n
    total = sum(cols)
    widths = [int(TEXT_WIDTH_TW * c / total) for c in cols]
    grid = "".join(f'<w:gridCol w:w="{w}"/>' for w in widths)
    trs = []
    for i, row in enumerate(rows):
        trpr = "<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>" if i == 0 else "<w:trPr><w:cantSplit/></w:trPr>"
        style = "tblhead" if i == 0 else "tbltext"
        tcs = "".join(
            f'<w:tc><w:tcPr><w:tcW w:w="{widths[j]}" w:type="dxa"/></w:tcPr>'
            + "".join(f'<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr>{runs(line)}</w:p>'
                      for line in cell.split("<br>"))
            + "</w:tc>" for j, cell in enumerate(row))
        trs.append(f"<w:tr>{trpr}{tcs}</w:tr>")
    tbl = parse_xml(
        f'<w:tbl {W}><w:tblPr><w:tblStyle w:val="aa"/><w:tblW w:w="{sum(widths)}" w:type="dxa"/>'
        '<w:tblLayout w:type="fixed"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" '
        f'w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>'
        + "".join(trs) + "</w:tbl>")
    return [para("tblcap", caption), tbl]


_omml_cache: dict[str, str] = {}


def omml(latex: str) -> str:
    if latex in _omml_cache:
        return _omml_cache[latex]
    with tempfile.TemporaryDirectory() as tmp:
        md, out = Path(tmp) / "f.md", Path(tmp) / "f.docx"
        md.write_text(f"$${latex}$$\n", encoding="utf-8")
        subprocess.run(["pandoc", str(md), "-o", str(out)], check=True)
        xml = zipfile.ZipFile(out).read("word/document.xml").decode("utf-8")
    m = re.search(r"<m:oMath>.*</m:oMath>", xml, re.S)
    if not m:
        sys.exit(f"pandoc не построил OMML для: {latex}")
    math = re.sub(r"<w:rPr>.*?</w:rPr>", "", m.group(0), flags=re.S)
    math = re.sub(r"(<m:r>(?:<m:rPr>.*?</m:rPr>)?)",
                  r'\1<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>'
                  r'<w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>', math, flags=re.S)
    _omml_cache[latex] = math
    return math


def formula(latex: str, number: str):
    math = omml(latex)
    return parse_xml(
        f'<w:p {WM}><w:pPr><w:pStyle w:val="formula"/></w:pPr><w:r><w:tab/></w:r>{math}'
        f'<w:r><w:tab/><w:t xml:space="preserve">({esc(number)})</w:t></w:r></w:p>')


def figure(doc, path: Path, caption: str, width_mm: float):
    from PIL import Image  # noqa: PLC0415 — pillow ставится вместе с python-docx через uv --with

    with Image.open(path) as im:
        w, h = im.size
    height_mm = width_mm * h / w
    inline = doc.part.new_pic_inline(str(path), Mm(width_mm), Mm(height_mm))
    p_img = parse_xml(f'<w:p {W}><w:pPr><w:pStyle w:val="risimg"/></w:pPr><w:r/></w:p>')
    drawing = parse_xml(f"<w:drawing {W}/>")
    drawing.append(inline)
    p_img.find(qn("w:r")).append(drawing)
    return [p_img, para("ris", caption)]


def section_break(body_sect, landscape: bool):
    s = copy.deepcopy(body_sect)
    for tag in ("pgNumType", "titlePg"):
        el = s.find(qn(f"w:{tag}"))
        if el is not None:
            s.remove(el)
    pg = s.find(qn("w:pgSz"))
    mar = s.find(qn("w:pgMar"))
    if landscape:
        pg.set(qn("w:w"), "16838")
        pg.set(qn("w:h"), "11906")
        pg.set(qn("w:orient"), "landscape")
        # Как у донора: поле подшивки (30 мм) сверху, остальные по 20/10 мм.
        for k, v in (("top", 1701), ("right", 1134), ("bottom", 567), ("left", 1134)):
            mar.set(qn(f"w:{k}"), str(v))
    return s


def listing(caption: str, lines: list[str]):
    out = [para("lstcap", caption)]
    for line in lines or [""]:
        out.append(parse_xml(f'<w:p {W}><w:pPr><w:pStyle w:val="lstcode"/></w:pPr>'
                             f'<w:r><w:t xml:space="preserve">{esc(line)}</w:t></w:r></w:p>'))
    return out


def ensure_appendix_style(doc) -> None:
    styles = doc.styles.element
    if any(s.get(qn("w:styleId")) == "apphead" for s in styles.findall(qn("w:style"))):
        return
    styles.append(parse_xml(
        f'<w:style {W} w:type="paragraph" w:customStyle="1" w:styleId="apphead"><w:name w:val="Приложение"/>'
        '<w:basedOn w:val="a2"/><w:next w:val="a2"/><w:qFormat/><w:pPr><w:keepNext/><w:pageBreakBefore/>'
        '<w:spacing w:before="0" w:after="0"/><w:ind w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
        '<w:rPr><w:b/><w:bCs/></w:rPr></w:style>'))
    styles.append(parse_xml(
        f'<w:style {W} w:type="paragraph" w:customStyle="1" w:styleId="apptitle">'
        '<w:name w:val="Приложение. Название"/><w:basedOn w:val="a2"/><w:next w:val="a2"/><w:qFormat/>'
        '<w:pPr><w:keepNext/><w:spacing w:before="0" w:after="240"/><w:ind w:firstLine="0"/>'
        '<w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:bCs/></w:rPr></w:style>'))


# ---------------------------------------------------------------- разбор файла раздела

def build(doc, md: str, order: list[str], sources: dict[str, str], body_sect) -> list:
    lines = md.splitlines()
    out: list = []
    i = 0
    buf: list[str] = []

    def flush():
        nonlocal buf
        if buf:
            out.append(para("a2", " ".join(s.strip() for s in buf)))
            buf = []

    while i < len(lines):
        line = lines[i]
        s = line.strip()
        if not s:
            flush()
        elif s.startswith("- "):
            flush()
            out.append(para("marklist", s[2:]))
        elif re.match(r"^Таблица [0-9А-Я]+\.\d+ — ", s) and i + 1 < len(lines) and lines[i + 1].startswith("|"):
            flush()
            cols = None
            m = re.search(r"\{cols=([\d.,]+)\}\s*$", s)
            if m:
                cols = [float(x) for x in m.group(1).split(",")]
                s = s[:m.start()].strip()
            rows = []
            i += 1
            while i < len(lines) and lines[i].startswith("|"):
                cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                if not all(re.fullmatch(r":?-{3,}:?", c) for c in cells):
                    rows.append(cells)
                i += 1
            out.extend(table(s, rows, cols))
            continue
        elif s.startswith("!["):
            flush()
            m = re.match(r"!\[(.+?)\]\((.+?)\)(\{(.*?)\})?", s)
            caption, path, opts = m.group(1), ROOT / m.group(2), (m.group(4) or "")
            land = "landscape" in opts
            wm = re.search(r"width=(\d+)", opts)
            width = float(wm.group(1)) if wm else (LANDSCAPE_TEXT_MM if land else 165)
            if land:
                brk = para("a2")
                brk.find(qn("w:pPr")).append(section_break(body_sect, landscape=False))
                out.append(brk)
            img, cap = figure(doc, path, caption, width)
            out.append(img)
            if land:
                cap.find(qn("w:pPr")).append(section_break(body_sect, landscape=True))
            out.append(cap)
        elif s.startswith("$$"):
            flush()
            m = re.match(r"\$\$(.+?)\$\$\s*\((.+?)\)", s)
            out.append(formula(m.group(1).strip(), m.group(2)))
        elif s.startswith("где "):
            flush()
            out.append(para("gde", s))
            while i + 1 < len(lines) and lines[i + 1].startswith("  ") and lines[i + 1].strip():
                i += 1
                out.append(para("gde", lines[i].strip()))
        elif s.startswith("```listing"):
            flush()
            caption = s[len("```listing"):].strip()
            body: list[str] = []
            i += 1
            while not lines[i].startswith("```"):
                inc = re.match(r"@include\s+(\S+)(?:\s+(\d+)-(\d+))?", lines[i].strip())
                if inc:
                    src = (ROOT / inc.group(1)).read_text(encoding="utf-8").splitlines()
                    if inc.group(2):
                        src = src[int(inc.group(2)) - 1:int(inc.group(3))]
                    body.extend(src)
                else:
                    body.append(lines[i])
                i += 1
            out.extend(listing(caption, body))
        elif s.startswith("@appendix"):
            flush()
            ensure_appendix_style(doc)
            letter, title = [x.strip() for x in s[len("@appendix"):].split("|", 1)]
            out.append(para("apphead", f"Приложение {letter}"))
            out.append(para("apptitle", title))
        elif s == "@sources":
            flush()
            for key in order:
                if key not in sources:
                    sys.exit(f"нет описания источника: {key}")
                out.append(para("a", sources[key]))
        else:
            buf.append(s)
        i += 1
    flush()
    return out


def fill(doc, md_path: Path, order, sources) -> str:
    md = resolve_citations(md_path.read_text(encoding="utf-8"), order)
    first, _, rest = md.partition("\n")
    title = first.lstrip("#").strip()
    body = doc.element.body
    body_sect = body.find(qn("w:sectPr"))
    kids = list(body)
    start = None
    for k, el in enumerate(kids):
        if el.tag != qn("w:p"):
            continue
        st = el.find(qn("w:pPr") + "/" + qn("w:pStyle"))
        text = "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()
        if st is not None and st.get(qn("w:val")) in HEADING_STYLES and text == title:
            start = k
            break
    if start is None:
        sys.exit(f"{md_path.name}: заголовок «{title}» не найден")
    end = start + 1
    while end < len(kids) and kids[end] is not body_sect:
        el = kids[end]
        st = el.find(qn("w:pPr") + "/" + qn("w:pStyle")) if el.tag == qn("w:p") else None
        if st is not None and st.get(qn("w:val")) in HEADING_STYLES:
            break
        end += 1
    for el in kids[start + 1:end]:
        body.remove(el)
    anchor = kids[start]
    for el in build(doc, rest, order, sources, body_sect):
        anchor.addnext(el)
        anchor = el
    return title


def main() -> None:
    args = sys.argv[1:]
    # С 29.11.2026 источник истины — сам docx (ручные правки в Word), тексты report/text/*.md устарели.
    # Заполнение по ним затрёт правки, поэтому оно возможно только явно: точечные правки — edit_docx.py.
    if "--i-know-md-is-stale" not in args:
        sys.exit("report/text/*.md устарели: docx правится вручную и через edit_docx.py. "
                 "Запуск поверх ручных правок затрёт их; если это действительно нужно — --i-know-md-is-stale.")
    args = [a for a in args if a != "--i-know-md-is-stale"]
    files = sorted(TEXT.glob("[0-9]*.md")) if args == ["--all"] else [Path(a) for a in args]
    order = citation_order()
    sources = load_sources()
    unused = [k for k in sources if k not in order]
    doc = docx.Document(DOC)
    for f in files:
        print(f"заполнено: {fill(doc, f, order, sources)}")
    doc.save(DOC)
    print(f"источников в списке: {len(order)}" + (f"; не процитированы: {', '.join(unused)}" if unused else ""))


if __name__ == "__main__":
    main()
