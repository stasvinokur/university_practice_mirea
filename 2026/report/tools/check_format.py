"""Проверка рабочего docx по ПРАВИЛАМ_ОФОРМЛЕНИЯ и чек-листу содержания из плана.

Ошибки (ERR) — нарушения правил, код выхода 1. Предупреждения (WARN) — что ещё не готово (IN_PROGRESS и т. п.).

Запуск из каталога 2026/: uv run --with python-docx python report/tools/check_format.py [путь.docx]
"""

import re
import sys
from pathlib import Path

import docx
from docx.oxml.ns import qn

REPORT = Path(__file__).resolve().parents[1]
DEFAULT = REPORT / "Отчет_Винокур_ИКБО-40-24.docx"

ALLOWED_STYLES = {
    "Normal", "heading 1", "Heading 1", "Заг_с_цифрой", "2 ур", "Body Text", "Нумерован", "рисунок",
    "рисунок_изображение", "ГДЕ", "марк_список", "Надпись. Таблица", "Таблица. Текст", "Таблица. Заголовок",
    "Листинг. Надпись", "Листинг. Код", "Формула", "toc 1", "toc 2", "Приложение", "Приложение. Название",
    "3 ур", "Заголовок без содержания",
}
CAPTION_STYLE = {"Рисунок": "рисунок", "Таблица": "Надпись. Таблица", "Листинг": "Листинг. Надпись"}
CAPTION_RX = re.compile(r"^(Рисунок|Таблица|Листинг)\s+([0-9А-Я]+\.\d+)\s*(.)\s*(.*)$")
# Прямое форматирование абзаца, которое разрешено поверх стиля.
ALLOWED_PPR = {"pStyle", "pageBreakBefore", "keepNext", "rPr", "sectPr", "numPr"}


class Report:
    def __init__(self) -> None:
        self.errors: list[str] = []
        self.warnings: list[str] = []

    def err(self, msg: str) -> None:
        self.errors.append(msg)

    def warn(self, msg: str) -> None:
        self.warnings.append(msg)


def main() -> None:
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT
    doc = docx.Document(path)
    r = Report()

    # Поля страницы: левое 30, правое 10, верх/низ 20 мм (п. 1.5).
    for i, s in enumerate(doc.sections):
        if s.orientation == 0:
            got = tuple(round(v.mm) for v in (s.left_margin, s.right_margin, s.top_margin, s.bottom_margin))
            if got != (30, 10, 20, 20):
                r.err(f"секция {i}: поля {got} мм, нужно (30, 10, 20, 20)")

    body_paras = [p for p in doc.paragraphs]
    in_table = set()
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    in_table.add(id(p._p))

    full_text = []
    captions: dict[str, list[str]] = {"Рисунок": [], "Таблица": [], "Листинг": []}
    for p in body_paras:
        text = p.text.strip()
        full_text.append(p.text)
        style = p.style.name
        short = text[:60]
        if style not in ALLOWED_STYLES:
            r.err(f"стиль «{style}» вне набора документа: «{short}»")
        ppr = p._p.find(qn("w:pPr"))
        if ppr is not None and not any(el.tag == qn("w:fldSimple") for el in p._p):
            extra = {c.tag.split("}")[1] for c in ppr} - ALLOWED_PPR
            is_toc = "TOC" in "".join(t.text or "" for t in p._p.iter(qn("w:instrText")))
            if extra and not is_toc:
                r.warn(f"прямое форматирование {sorted(extra)}: «{short}»")
        m = CAPTION_RX.match(text)
        if m and style in (CAPTION_STYLE[m.group(1)], "Normal") and len(text) < 200:
            kind, num, dash, title = m.groups()
            captions[kind].append(num)
            if style != CAPTION_STYLE[kind]:
                r.err(f"подпись «{short}»: стиль «{style}», нужен «{CAPTION_STYLE[kind]}»")
            if dash != "—":
                r.err(f"подпись «{short}»: нужно длинное тире «—»")
            if title.endswith("."):
                r.err(f"подпись «{short}»: точка в конце не ставится")
        if "IN_PROGRESS" in text:
            r.warn(f"заглушка: «{short}»")

    text_all = "\n".join(full_text)
    # На каждый рисунок, таблицу, листинг есть ссылка в тексте (п. 1.16).
    for kind, nums in captions.items():
        # Основа слова без окончания: «Рисунке», «Таблицу», «Листинге» тоже ссылки.
        stem = {"Рисунок": "Рисун", "Таблица": "Таблиц", "Листинг": "Листинг"}[kind]
        for num in nums:
            refs = re.findall(rf"{stem}\w*\s+{re.escape(num)}(?!\d)", text_all)
            if len(refs) < 2:  # одна — сама подпись
                r.err(f"нет ссылки в тексте на «{kind} {num}»")

    # Источники: не менее 7, ссылки [n] в пределах списка (п. 9.2, 9.7).
    src_items = []
    in_src = False
    for p in body_paras:
        if p.style.name in ("heading 1", "Heading 1"):
            in_src = "ИСТОЧНИК" in p.text.upper()
            continue
        if in_src and p.style.name == "Нумерован" and p.text.strip():
            src_items.append(p.text.strip())
    real_src = [s for s in src_items if "IN_PROGRESS" not in s]
    if len(real_src) < 7:
        r.warn(f"источников {len(real_src)}, нужно не менее 7")
    for n in {int(x) for grp in re.findall(r"\[(\d+(?:,\s*\d+)*)\]", text_all) for x in grp.split(",")}:
        if n > len(real_src):
            r.err(f"ссылка [{n}] за пределами списка источников ({len(real_src)})")

    # Abstract: 150–200 слов; глоссарий: 15–20 терминов.
    def section_text(title: str) -> list[str]:
        out, on = [], False
        for p in body_paras:
            if p.style.name in ("heading 1", "Heading 1", "Заг_с_цифрой", "Body Text", "Заголовок без содержания"):
                on = p.text.strip().upper() == title
                continue
            if on and p.text.strip():
                out.append(p.text.strip())
        return out

    abstract = [t for t in section_text("ABSTRACT") if "IN_PROGRESS" not in t]
    words = len(" ".join(abstract).split())
    if abstract and not 150 <= words <= 200:
        r.err(f"Abstract: {words} слов, нужно 150–200")
    glossary = [t for t in section_text("ГЛОССАРИЙ") if "IN_PROGRESS" not in t]
    if glossary and not 15 <= len(glossary) <= 20:
        r.err(f"глоссарий: {len(glossary)} терминов, нужно 15–20")

    for w in r.warnings:
        print("WARN", w)
    for e in r.errors:
        print("ERR ", e)
    print(f"итого: ошибок {len(r.errors)}, предупреждений {len(r.warnings)}")
    sys.exit(1 if r.errors else 0)


if __name__ == "__main__":
    main()
