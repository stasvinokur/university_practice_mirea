"""Вырезает из общего файла заданий блок одного студента: титульный лист, задание с инструктажами, рабочий график.

Каждый лист в исходнике начинается с таблицы-шапки «МИНОБРНАУКИ РОССИИ», на студента приходится три листа.
Скрипт оставляет в копии документа только три листа нужного студента, поэтому форматирование, логотип и
стили исходника сохраняются без изменений.

Запуск: uv run --with python-docx python report/tools/extract_titles.py <Задания.docx> <out.docx> [фамилия]
"""

import sys
from pathlib import Path

import docx
from docx.oxml.ns import qn

PAGES_PER_STUDENT = 3


def text_of(el) -> str:
    return "".join(t.text or "" for t in el.iter(qn("w:t")))


def main() -> None:
    src, dst = Path(sys.argv[1]), Path(sys.argv[2])
    surname = sys.argv[3] if len(sys.argv) > 3 else "Винокур"

    doc = docx.Document(src)
    body = doc.element.body
    kids = [el for el in body if el.tag != qn("w:sectPr")]

    heads = [i for i, el in enumerate(kids) if el.tag == qn("w:tbl") and "МИНОБРНАУКИ" in text_of(el)]
    if len(heads) % PAGES_PER_STUDENT:
        sys.exit(f"неожиданное число листов: {len(heads)}")

    # Первое упоминание фамилии — на титульном листе студента.
    first = next(i for i, el in enumerate(kids) if surname in text_of(el))
    title_head = max(h for h in heads if h <= first)
    pos = heads.index(title_head)
    if pos % PAGES_PER_STUDENT:
        sys.exit("найденный лист не является титульным")
    end = heads[pos + PAGES_PER_STUDENT] if pos + PAGES_PER_STUDENT < len(heads) else len(kids)

    keep = set(range(title_head, end))
    for i, el in enumerate(kids):
        if i not in keep:
            body.remove(el)

    # Хвостовой разрыв страницы перед следующим студентом дал бы пустой лист.
    last = [el for el in body if el.tag != qn("w:sectPr")][-1]
    for br in list(last.iter(qn("w:br"))):
        if br.get(qn("w:type")) == "page":
            br.getparent().remove(br)

    doc.save(dst)
    kept = [el for el in body if el.tag != qn("w:sectPr")]
    print(f"{surname}: оставлено элементов {len(kept)} (листы {pos // PAGES_PER_STUDENT + 1}-го студента) -> {dst}")


if __name__ == "__main__":
    main()
