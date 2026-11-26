"""Экспорт docx → PDF через LibreOffice с обновлением оглавления (поле TOC) — для проверки вёрстки.

`soffice --convert-to pdf` поле TOC не пересчитывает, поэтому скрипт кладёт во временный профиль LibreOffice
Basic-макрос, который открывает документ, обновляет все указатели и экспортирует PDF.
Исходный docx не изменяется; в Word перед сдачей оглавление всё равно обновить (F9).

Запуск: python3 report/tools/render_pdf.py <in.docx> <out.pdf>
"""

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"

MODULE = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE script:module PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "module.dtd">
<script:module xmlns:script="http://openoffice.org/2000/script" script:name="Render" script:language="StarBasic">
Sub ExportPDF(sIn As String, sOut As String)
  Dim a(0) As New com.sun.star.beans.PropertyValue
  a(0).Name = &quot;Hidden&quot; : a(0).Value = True
  oDoc = StarDesktop.loadComponentFromURL(ConvertToURL(sIn), &quot;_blank&quot;, 0, a())
  oIdx = oDoc.getDocumentIndexes()
  For i = 0 To oIdx.getCount() - 1
    oIdx.getByIndex(i).update()
  Next i
  oDoc.refresh()
  Dim f(0) As New com.sun.star.beans.PropertyValue
  f(0).Name = &quot;FilterName&quot; : f(0).Value = &quot;writer_pdf_Export&quot;
  oDoc.storeToURL(ConvertToURL(sOut), f())
  oDoc.close(True)
  StarDesktop.terminate()
End Sub
</script:module>
"""

LIBRARY = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE library:library PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "library.dtd">
<library:library xmlns:library="http://openoffice.org/2000/library" library:name="Standard" library:readonly="false" library:passwordprotected="false">
 <library:element library:name="Render"/>
</library:library>
"""

CONTAINER = """<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE library:libraries PUBLIC "-//OpenOffice.org//DTD OfficeDocument 1.0//EN" "libraries.dtd">
<library:libraries xmlns:library="http://openoffice.org/2000/library" xmlns:xlink="http://www.w3.org/1999/xlink">
 <library:library library:name="Standard" xlink:href="$(USER)/basic/Standard/script.xlb/" xlink:type="simple" library:link="false"/>
</library:libraries>
"""


def main() -> None:
    src = Path(sys.argv[1]).resolve()
    dst = Path(sys.argv[2]).resolve()
    work = Path(tempfile.mkdtemp(prefix="lo_render_"))
    try:
        profile_uri = f"-env:UserInstallation={(work / 'profile').as_uri()}"
        # Первый запуск создаёт профиль (и свою папку basic), макрос подкладываем после него.
        subprocess.run([SOFFICE, "--headless", "--norestore", "--terminate_after_init", profile_uri],
                       check=True, timeout=120, capture_output=True)
        basic = work / "profile" / "user" / "basic"
        (basic / "Standard").mkdir(parents=True, exist_ok=True)
        (basic / "script.xlc").write_text(CONTAINER, encoding="utf-8")
        (basic / "Standard" / "script.xlb").write_text(LIBRARY, encoding="utf-8")
        (basic / "Standard" / "Render.xba").write_text(MODULE, encoding="utf-8")

        # ASCII-пути: так макрос-URL не ломается на кириллице.
        tmp_in, tmp_out = work / "in.docx", work / "out.pdf"
        shutil.copy(src, tmp_in)
        subprocess.run([
            SOFFICE, "--headless", "--invisible", "--norestore", "--nologo", profile_uri,
            f'macro:///Standard.Render.ExportPDF("{tmp_in}","{tmp_out}")',
        ], check=True, timeout=180, capture_output=True)
        if not tmp_out.exists():
            sys.exit("PDF не создан: макрос не выполнился")
        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy(tmp_out, dst)
        print(f"PDF: {dst}")
    finally:
        shutil.rmtree(work, ignore_errors=True)


if __name__ == "__main__":
    main()
