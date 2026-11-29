"""Точечные правки рабочего docx после ручного редактирования в Word.

Docx — источник истины: тексты report/text/*.md устарели, fill_section.py по ним не запускается.
Word дробит текст на фрагменты (w:r), поэтому замены делаются по склеенному тексту абзаца
с переносом результата в фрагменты; оформление первого затронутого фрагмента сохраняется.
Стили ищутся по имени: Word переименовывает их идентификаторы при сохранении.

Раунд 29.11.2026: возврат требований Инструкции, ссылки на приложения, источники (35 → 26),
редакции законов, перенумерация ссылок [n], мелкие обрывки текста.

Запуск из каталога 2026/:
  uv run --with python-docx python report/tools/edit_docx.py <старая версия.docx для подраздела 3.3>
"""

import copy
import re
import sys
from pathlib import Path

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

REPORT = Path(__file__).resolve().parents[1]
DOC = REPORT / "Отчет_Винокур_ИКБО-40-24.docx"
W = nsdecls("w")
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"


# ---------------------------------------------------------------- поиск и текст

def ptext(p_el) -> str:
    return "".join(t.text or "" for t in p_el.iter(qn("w:t")))


def find_para(doc, fragment: str, style: str | None = None):
    hits = [p for p in doc.paragraphs if fragment in p.text and (style is None or p.style.name == style)]
    if len(hits) != 1:
        sys.exit(f"ожидался ровно один абзац с «{fragment}», найдено {len(hits)}")
    return hits[0]


def replace_span(p_el, start: int, end: int, new: str) -> None:
    """Заменить символы [start, end) склеенного текста абзаца на new, сохранив фрагменты вокруг."""
    pos = 0
    first = True
    for t in list(p_el.iter(qn("w:t"))):
        s = t.text or ""
        a, b = pos, pos + len(s)
        pos = b
        if b <= start or a >= end:
            if a >= end and a == start == end and first:  # вставка в позицию на границе
                pass
            continue
        lo, hi = max(start, a) - a, min(end, b) - a
        if first:
            t.text = s[:lo] + new + s[hi:]
            first = False
        else:
            t.text = s[:lo] + s[hi:]
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    if first:  # пустой диапазон в конце или пустой абзац
        ts = list(p_el.iter(qn("w:t")))
        if not ts:
            sys.exit("в абзаце нет текста для вставки")
        last = ts[-1]
        last.text = (last.text or "") + new
        last.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def replace_in(p, old: str, new: str) -> None:
    text = ptext(p._p)
    i = text.find(old)
    if i < 0 or text.count(old) != 1:
        sys.exit(f"фрагмент «{old}» не найден однозначно в абзаце «{text[:80]}»")
    replace_span(p._p, i, i + len(old), new)


def append_to(p, sentence: str) -> None:
    text = ptext(p._p)
    stripped = text.rstrip()
    replace_span(p._p, len(stripped), len(text), " " + sentence)


# ---------------------------------------------------------------- вставка абзацев

def style_id(doc, name: str) -> str:
    for s in doc.styles.element.findall(qn("w:style")):
        n = s.find(qn("w:name"))
        if n is not None and n.get(qn("w:val")) == name:
            return s.get(qn("w:styleId"))
    sys.exit(f"нет стиля «{name}»")


def new_para(doc, style_name: str, text: str, highlight: bool = False):
    rpr = '<w:rPr><w:highlight w:val="yellow"/></w:rPr>' if highlight else ""
    t = text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return parse_xml(f'<w:p {W}><w:pPr><w:pStyle w:val="{style_id(doc, style_name)}"/></w:pPr>'
                     f'<w:r>{rpr}<w:t xml:space="preserve">{t}</w:t></w:r></w:p>')


def no_yo(el) -> None:
    for t in el.iter(qn("w:t")):
        if t.text:
            t.text = t.text.replace("ё", "е").replace("Ё", "Е")


def strip_ids(el) -> None:
    for node in el.iter():
        for attr in list(node.attrib):
            if attr.startswith(W14) or "rsid" in attr:
                del node.attrib[attr]


# ---------------------------------------------------------------- подраздел 3.3 из старой версии

def restore_team_section(doc, old) -> None:
    title = "Командное взаимодействие и профессиональное развитие"
    if any(p.text.strip() == title for p in doc.paragraphs):
        print("3.3 уже на месте")
        return
    old_names = {s.get(qn("w:styleId")): s.find(qn("w:name")).get(qn("w:val"))
                 for s in old.styles.element.findall(qn("w:style")) if s.find(qn("w:name")) is not None}
    kids = list(old.element.body)
    start = next(i for i, el in enumerate(kids) if el.tag == qn("w:p") and ptext(el).strip() == title)
    end = next(i for i in range(start + 1, len(kids))
               if kids[i].tag == qn("w:p") and ptext(kids[i]).startswith("Материалы БФТ: виртуализация"))
    anchor = find_para(doc, "Материалы БФТ: виртуализация", style="2 ур")._p
    for el in kids[start:end]:
        el = copy.deepcopy(el)
        st = el.find(qn("w:pPr") + "/" + qn("w:pStyle"))
        if st is not None:
            st.set(qn("w:val"), style_id(doc, old_names[st.get(qn("w:val"))]))
        no_yo(el)
        strip_ids(el)
        anchor.addprevious(el)
    print(f"3.3 восстановлен: {end - start} абзацев")


# ---------------------------------------------------------------- источники

LAWS = {
    "№ 152-ФЗ [": "№ 152-ФЗ (ред. от 26.07.2026) [",
    "№ 149-ФЗ [": "№ 149-ФЗ (ред. от 26.06.2026) [",
    "№ 187-ФЗ [": "№ 187-ФЗ (ред. от 07.04.2025) [",
    "№ 63-ФЗ. Глава 28.": "№ 63-ФЗ (ред. от 04.08.2026). Глава 28.",
}
CITE = re.compile(r"\[(\d+(?:\s*,\s*\d+)*)\]")
CITING_STYLES = {"Normal", "марк_список", "ГДЕ", "Таблица. Текст", "Таблица. Заголовок", "Надпись. Таблица"}


def body_paragraphs_before_sources(doc):
    """Абзацы основного текста (включая ячейки таблиц) до заголовка списка источников."""
    out = []
    for el in doc.element.body:
        if el.tag == qn("w:p") and ptext(el).strip() == "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ":
            break
        if el.tag == qn("w:p"):
            out.append(el)
        elif el.tag == qn("w:tbl"):
            out.extend(el.iter(qn("w:p")))
    names = {s.get(qn("w:styleId")): s.find(qn("w:name")).get(qn("w:val"))
             for s in doc.styles.element.findall(qn("w:style")) if s.find(qn("w:name")) is not None}

    def name(p):
        st = p.find(qn("w:pPr") + "/" + qn("w:pStyle"))
        return names.get(st.get(qn("w:val")), "") if st is not None else "Normal"

    return [p for p in out if name(p) in CITING_STYLES]


def renumber_sources(doc) -> None:
    paras = body_paragraphs_before_sources(doc)
    order: list[int] = []
    for p in paras:
        for grp in CITE.findall(ptext(p)):
            nums = [int(x) for x in grp.split(",")]
            if 0 in nums:  # «[0, 1]» — диапазон значений, не ссылка
                continue
            for n in nums:
                if n not in order:
                    order.append(n)
    mapping = {old: new for new, old in enumerate(order, 1)}
    for p in paras:
        text = ptext(p)
        for m in reversed(list(CITE.finditer(text))):
            nums = [int(x) for x in m.group(1).split(",")]
            if 0 in nums:
                continue
            repl = "[" + ", ".join(str(mapping[n]) for n in nums) + "]"
            if repl != m.group(0):
                replace_span(p, m.start(), m.end(), repl)

    # список: оставить процитированные, в новом порядке; дописать редакции законов
    items = []
    on = False
    for p in doc.paragraphs:
        if p.text.strip() == "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ":
            on = True
            continue
        if on and p.style.name in ("Heading 1", "heading 1"):
            break
        if on and p.style.name == "Нумерован" and p.text.strip():
            items.append(p._p)
    if len(items) < max(order):
        sys.exit(f"в списке {len(items)} источников, а ссылок до [{max(order)}]")
    anchor = items[0].getprevious()
    kept = [items[old - 1] for old in order]
    for el in items:
        el.getparent().remove(el)
    for el in kept:
        text = ptext(el)
        for a, b in LAWS.items():
            if a in text and b not in text:
                i = text.index(a)
                replace_span(el, i, i + len(a), b)
                text = ptext(el)
        anchor.addnext(el)
        anchor = el
    removed = sorted(set(range(1, len(items) + 1)) - set(order))
    print(f"источников было {len(items)}, стало {len(kept)}; удалены старые номера {removed}")


# ---------------------------------------------------------------- раунд правок 29.11.2026

def round_2026_11_29(doc, old) -> None:
    # A1, A2 — введение
    replace_in(find_para(doc, "Условия практики заданы вариантом 5"), "вариантом 5:",
               "вариантом 5 для профиля «Интеллектуальные системы поддержки принятия решений»:")
    goal = find_para(doc, "Ожидаемые результаты практики:")
    goal._p.addprevious(new_para(doc, "Normal",
        "Индивидуальная работа — анализ, модели, компонент maintplan, стенд и расчет. Практические занятия "
        "ООО «БФТ» повторены на материале темы и приведены в подразделах 1.4, 2.4, 3.4 и 4.4."))

    # D3 — Abstract
    append_to(find_para(doc, "The report contains"),
              "The design stage proposes the TO-BE process, infrastructure and the choice of PostgreSQL.")

    # D4 — учебная организация и учебный набор
    replace_in(find_para(doc, "В качестве примера рассматривается организация"),
               "рассматривается организация", "рассматривается учебная организация")
    replace_in(find_para(doc, "В работе использован набор из"), "использован набор", "использован учебный набор")

    # D5, C — обзор источников
    p = find_para(doc, "Однако такие модели требуют")
    replace_in(p, "Однако такие модели требуют", "Однако модели машинного обучения требуют")
    replace_in(find_para(doc, "идентичен международному стандарту ISO/IEC"), "[6, 9]", "[6]")
    replace_in(find_para(doc, "Иностранные источники (стандарт ISO/IEC"),
               "(стандарт ISO/IEC 20000-1, исследования отказов накопителей, отчеты Uptime Institute во введении)",
               "(исследования отказов накопителей, статистика Backblaze, отчеты Uptime Institute во введении)")
    p = find_para(doc, "В 1990-е годы рынок перешел к коммерческим услугам")
    text = ptext(p._p)
    old_part = text[:text.index("[23].") + len("[23].")]
    replace_in(p, old_part, "В 1990–2000-е годы эксплуатация вычислительных мощностей стала коммерческой услугой: "
                            "появились коммерческие ЦОД и ИТ-аутсорсинг.")

    # B2 — подтверждение работы с Git
    append_to(find_para(doc, "слияние в основную ветку перемоткой"), "Подтверждение — журнал коммитов в Приложении Д.")

    # D1 — хвост вывода awk в Листингах 1.1 и Г.2. CSV был записан с окончаниями \r\n, awk захватил \r
    # в последнее поле, и при вставке листинга строка «61\r node_id=20» распалась на две.
    fixed = ["61 node_id=20", "9 node_id=5", "8 node_id=1"]
    ps = doc.paragraphs
    starts = [i for i, p in enumerate(ps) if p.text.startswith("$ awk -F, 'NR > 1 { if")]
    if len(starts) != 2:
        sys.exit(f"ожидались 2 команды awk с максимумом SMART, найдено {len(starts)}")
    for i in starts:
        lines = [p.text for p in ps[i + 1:i + 7]]
        if lines[:3] == ["61", " node_id=20", "9"] and lines[3:6] == [" node_id=5", "8", " node_id=1"]:
            for k, text in enumerate(fixed):  # полный вывод: 6 строк → 3
                replace_span(ps[i + 1 + k]._p, 0, len(ps[i + 1 + k].text), text)
            for p in ps[i + 4:i + 7]:
                p._p.getparent().remove(p._p)
        elif lines[:3] == ["61", " node_id=20", "9"]:  # фрагмент в Листинге 1.1: 3 строки → 3
            for k, text in enumerate(fixed):
                replace_span(ps[i + 1 + k]._p, 0, len(ps[i + 1 + k].text), text)
        else:
            sys.exit(f"неожиданный хвост вывода awk: {lines}")

    # B1 — Приложение А
    replace_in(find_para(doc, "Созданы 11 таблиц, реализующих логическую модель."),
               "реализующих логическую модель.", "реализующих логическую модель (Приложение А).")

    # D2 — следы правок
    replace_in(find_para(doc, "сервис выходит за договорный бюджет ."), "бюджет .", "бюджет.")
    replace_in(find_para(doc, "по логической модели  с"), "модели  с", "модели с")

    # A5 — 3.1
    append_to(find_para(doc, "Конфигурация стенда описана следующим образом"),
              "Состояние компонентов контролируется проверками healthcheck в каждом контейнере, запуском зависимых "
              "сервисов только после готовности зависимостей и проверкой ответа сервиса Ansible-плейбуком "
              "(подраздел 3.4).")
    append_to(find_para(doc, "Все материалы работы ведутся в одном репозитории Git."),
              "Его структура приведена в Листинге 3.1, журнал коммитов — в Приложении Д.")

    # A4, B1 — 3.2
    replace_in(find_para(doc, "cli — командная строка. Фрагменты кода"), "cli — командная строка. ",
               "cli — командная строка. Компонент запускается командами python -m maintplan plan (план в командной "
               "строке), python -m maintplan serve (HTTP-интерфейс: /plan, /health, /metrics) и python -m maintplan "
               "availability (расчет из подраздела 2.3). ")
    p = find_para(doc, "Тестовые случаи и фактические результаты приведены в Таблице 3.3")
    replace_in(p, "в Таблице 3.3.", "в Таблице 3.3, протокол запуска — в Приложении В.")

    # A3 — подраздел 3.3 и вывод по этапу
    restore_team_section(doc, old)
    append_to(find_para(doc, "В результате организационного этапа"),
              "Описаны обсуждение результатов, роли специалистов и направления развития компетенций.")

    # A6 — 3.4
    lect = find_para(doc, "Из лекций по IaC, мониторингу и Consul/etcd")
    lect._p.addprevious(new_para(doc, "Normal",
        "Виртуальные машины отдельно не создавались: изоляцию сервисов обеспечивают контейнеры, которые "
        "Docker Desktop на macOS запускает в служебной виртуальной машине с Linux."))
    append_to(lect, "Consul или etcd при двух статически заданных репликах не нужны; они понадобятся при "
                    "динамическом масштабировании реплик, а etcd — также как хранилище конфигурации кластера "
                    "Patroni (подраздел 4.4).")

    # A7 — 4.4
    replace_in(find_para(doc, "под управлением Patroni и хранилищем конфигурации etcd."),
               "хранилищем конфигурации etcd. ",
               "хранилищем конфигурации etcd. Кластеризация данных (шардирование) не нужна: даже при сотнях узлов "
               "суточные агрегаты помещаются на один сервер. ")

    # C — источники: перенумерация, список, редакции законов
    renumber_sources(doc)


def main() -> None:
    old = docx.Document(sys.argv[1])
    doc = docx.Document(DOC)
    round_2026_11_29(doc, old)
    doc.save(DOC)
    print(f"сохранено: {DOC}")


if __name__ == "__main__":
    main()
