"""Собирает полный PDF отчёта: титульные листы из Задания + рабочий документ.

Склейка идёт на уровне PDF. Внутри docx вёрстка титулов ломается: их таблицы и стили завязаны на исходный
файл заданий. Сами титулы всё равно печатаются и подписываются отдельно (`out/titles_vinokur.pdf`).
Чтобы нумерация была сквозной (ПРАВИЛА, п. 1.3), копия отчёта нумеруется со страницы, следующей за титулами.
Рабочий docx не изменяется.

Запуск из каталога 2026/:
  uv run --with python-docx --with pypdf python report/tools/assemble.py
"""

import subprocess
import sys
from pathlib import Path

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from pypdf import PdfReader, PdfWriter

REPORT = Path(__file__).resolve().parents[1]
OUTDIR = REPORT / "out"
WORKING = REPORT / "Отчет_Винокур_ИКБО-40-24.docx"
TITLES_DOCX = OUTDIR / "titles_vinokur.docx"
TITLES_PDF = OUTDIR / "titles_vinokur.pdf"
NUMBERED_DOCX = OUTDIR / "report_numbered.docx"
NUMBERED_PDF = OUTDIR / "report_numbered.pdf"
FULL_PDF = OUTDIR / "Отчет_Винокур_ИКБО-40-24_полный.pdf"
RENDER = Path(__file__).with_name("render_pdf.py")


def main() -> None:
    if not TITLES_PDF.exists() or TITLES_PDF.stat().st_mtime < TITLES_DOCX.stat().st_mtime:
        subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(OUTDIR), str(TITLES_DOCX)],
                       check=True, capture_output=True, timeout=180)
    title_pages = len(PdfReader(TITLES_PDF).pages)

    doc = docx.Document(WORKING)
    sect = doc.sections[-1]._sectPr
    old = sect.find(qn("w:pgNumType"))
    if old is not None:
        sect.remove(old)
    pg = parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="{title_pages + 1}"/>')
    # pgNumType идёт после pgBorders/lnNumType и перед cols по схеме sectPr.
    cols = sect.find(qn("w:cols"))
    if cols is not None:
        cols.addprevious(pg)
    else:
        sect.append(pg)
    doc.save(NUMBERED_DOCX)

    subprocess.run([sys.executable, "-I", str(RENDER), str(NUMBERED_DOCX), str(NUMBERED_PDF)],
                   check=True, capture_output=True, timeout=400)

    writer = PdfWriter()
    for src in (TITLES_PDF, NUMBERED_PDF):
        for page in PdfReader(src).pages:
            writer.add_page(page)
    with FULL_PDF.open("wb") as fh:
        writer.write(fh)
    print(f"титулы: {title_pages} с., отчёт: {len(PdfReader(NUMBERED_PDF).pages)} с. -> {FULL_PDF}")


if __name__ == "__main__":
    main()
