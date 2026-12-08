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
    # Встроенные стили хранятся в XML со строчной буквы («heading 1»), python-docx показывает «Heading 1».
    for s in doc.styles.element.findall(qn("w:style")):
        n = s.find(qn("w:name"))
        if n is not None and n.get(qn("w:val")).lower() == name.lower():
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


# ---------------------------------------------------------------- помощники раунда 08.12.2026

def bold_run(label: str):
    t = label.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
    return parse_xml(f'<w:r {W}><w:rPr><w:b/><w:bCs/></w:rPr><w:t xml:space="preserve">{t}</w:t></w:r>')


def prepend_bold(p, label: str) -> None:
    """Жирная метка отдельным фрагментом в начале абзаца («Лекции (…). »)."""
    first = p._p.find(qn("w:r"))
    if first is None:
        sys.exit(f"в абзаце «{p.text[:60]}» нет фрагментов текста")
    first.addprevious(bold_run(label + " "))


def remove_prefix(p, prefix: str) -> None:
    text = ptext(p._p)
    if not text.startswith(prefix):
        sys.exit(f"абзац начинается не с «{prefix}»: «{text[:80]}»")
    replace_span(p._p, 0, len(prefix), "")


def labeled_para(doc, style_name: str, label: str, text: str):
    el = new_para(doc, style_name, text)
    el.find(qn("w:r")).addprevious(bold_run(label))
    return el


def insert_chain(anchor_el, elements) -> None:
    for el in elements:
        anchor_el.addnext(el)
        anchor_el = el


def heading_names(doc) -> set[str]:
    return {"2 ур", "Заг_с_цифрой", "Heading 1", "heading 1", "Body Text", "Заголовок без содержания"}


def delete_section(doc, title: str) -> int:
    """Удалить подраздел «2 ур» с заголовком title и всё содержимое до следующего заголовка."""
    head = find_para(doc, title, style="2 ур")._p
    if ptext(head).strip() != title:
        sys.exit(f"заголовок «{title}» не совпал точно")
    names = {s.get(qn("w:styleId")): s.find(qn("w:name")).get(qn("w:val"))
             for s in doc.styles.element.findall(qn("w:style")) if s.find(qn("w:name")) is not None}
    stop = heading_names(doc)
    removed = 0
    el = head.getnext()
    while el is not None and el.tag != qn("w:sectPr"):
        if el.tag == qn("w:p"):
            st = el.find(qn("w:pPr") + "/" + qn("w:pStyle"))
            if st is not None and names.get(st.get(qn("w:val"))) in stop:
                break
        nxt = el.getnext()
        el.getparent().remove(el)
        removed += 1
        el = nxt
    head.getparent().remove(head)
    return removed + 1


def ensure_style(doc, name: str, base_name: str, ppr_xml: str = "", rpr_xml: str = "") -> str:
    for s in doc.styles.element.findall(qn("w:style")):
        n = s.find(qn("w:name"))
        if n is not None and n.get(qn("w:val")) == name:
            return s.get(qn("w:styleId"))
    sid = "st" + str(abs(hash(name)) % 10**8)
    doc.styles.element.append(parse_xml(
        f'<w:style {W} w:type="paragraph" w:customStyle="1" w:styleId="{sid}"><w:name w:val="{name}"/>'
        f'<w:basedOn w:val="{style_id(doc, base_name)}"/><w:next w:val="{style_id(doc, "Normal")}"/><w:qFormat/>'
        f'<w:pPr>{ppr_xml}</w:pPr><w:rPr>{rpr_xml}</w:rPr></w:style>'))
    return sid


def set_style(p, sid: str) -> None:
    ppr = p._p.find(qn("w:pPr"))
    ppr.find(qn("w:pStyle")).set(qn("w:val"), sid)


def renumber_listing_refs(doc, mapping: dict[str, str]) -> int:
    """Сдвинуть номера листингов в подписях и ссылках («Листинг 3.2», «в Листинге 3.4») за один проход."""
    rx = re.compile(r"(Листинг\w*\s+)(" + "|".join(re.escape(k) for k in mapping) + r")(?!\d)")
    count = 0
    for p in doc.paragraphs:
        if p.style.name == "Листинг. Код":
            continue
        text = ptext(p._p)
        for m in reversed(list(rx.finditer(text))):
            replace_span(p._p, m.start(2), m.end(2), mapping[m.group(2)])
            count += 1
    return count


def listing_block(doc, caption: str, lines: list[str]):
    out = [new_para(doc, "Листинг. Надпись", caption)]
    for line in lines:
        out.append(new_para(doc, "Листинг. Код", line.replace("ё", "е").replace("Ё", "Е")))
    return out


# ---------------------------------------------------------------- раунд правок 08.12.2026 (эталон)

def round_2026_12_08(doc, git_log_reverse: list[str], git_log_desc: list[str]) -> None:
    # 1 — подразделы «Вывод по … этапу»
    for title in ("Вывод по исследовательскому этапу", "Вывод по аналитическому этапу",
                  "Вывод по организационному этапу", "Вывод по проектному этапу"):
        print(f"удалено «{title}»: {delete_section(doc, title)} элементов")

    # 2 — метки «Лекции (…)» и «Практика (…)» в подразделах БФТ
    prepend_bold(find_para(doc, "DevOps для этой задачи означает"), "Лекции (DevOps, Linux).")
    p = find_para(doc, "Практикум по Linux повторен")
    replace_in(p, "Практикум по Linux повторен", "Практикум повторен")
    prepend_bold(p, "Практика (Linux).")
    p = find_para(doc, "Из лекций БФТ об окружениях, CI/CD и архитектуре")
    replace_in(p, "Из лекций БФТ об окружениях, CI/CD и архитектуре к индивидуальному",
               "К индивидуальному")
    prepend_bold(p, "Лекции (окружения, CI/CD, архитектура).")
    p = find_para(doc, "Занятие по PostgreSQL повторено")
    replace_in(p, "Занятие по PostgreSQL повторено", "Занятие повторено")
    prepend_bold(p, "Практика (PostgreSQL).")
    p = find_para(doc, "Практикумы по Docker и Ansible повторены")
    replace_in(p, "Практикумы по Docker и Ansible повторены", "Практикумы повторены")
    prepend_bold(p, "Практика (виртуализация, Docker, Ansible).")
    p = find_para(doc, "Из лекций по IaC, мониторингу и Consul/etcd")
    replace_in(p, "Из лекций по IaC, мониторингу и Consul/etcd к предлагаемой", "К предлагаемой")
    prepend_bold(p, "Лекции (IaC, мониторинг, Consul/etcd).")
    p = find_para(doc, "Практикум по балансировке повторен")
    replace_in(p, "Практикум по балансировке повторен", "Практикум повторен")
    prepend_bold(p, "Практика (балансировка).")
    p = find_para(doc, "По лекциям о PostgreSQL, Patroni и Kubernetes")
    replace_in(p, "По лекциям о PostgreSQL, Patroni и Kubernetes для предлагаемого", "Для предлагаемого")
    prepend_bold(p, "Лекции (PostgreSQL, Patroni, Kubernetes).")

    # 3 — оговорка «проект»
    replace_in(find_para(doc, "Предлагаемая модель процесса (TO-BE) показана на Рисунке 4.1."),
               "показана на Рисунке 4.1. ", "показана на Рисунке 4.1. Это проект: в организации модель не внедрена. ")

    # 4 — подписи рисунков
    replace_in(find_para(doc, "Рисунок 2.1 —"), "обслуживания узлов. Красным", "обслуживания узлов AS-IS. Красным")
    replace_in(find_para(doc, "Рисунок 4.1 —"), "обслуживания узлов. Зеленым", "обслуживания узлов TO-BE. Зеленым")

    # 5 — ABSTRACT и ГЛОССАРИЙ вне оглавления
    no_toc = ensure_style(doc, "Заголовок без содержания", "Heading 1", '<w:outlineLvl w:val="9"/>')
    for title in ("ABSTRACT", "ГЛОССАРИЙ"):
        set_style(next(p for p in doc.paragraphs if p.text.strip() == title and p.style.name == "Heading 1"), no_toc)

    # 6 — ключевые слова
    find_para(doc, "The report contains")._p.addnext(new_para(doc, "Normal",
        "Keywords: managed services, preventive maintenance, decision support, BPMN, PostgreSQL, Docker, "
        "Ansible, load balancing, service availability."))

    # 7 — проблема в 1.1 по схеме преподавателя; введение
    anchor = find_para(doc, "Постановка задачи практики.")._p
    insert_chain(anchor, [
        labeled_para(doc, "Normal", "Срок существования проблемы. ",
            "Задача выбрать, какие узлы и когда выводить в обслуживание, существует столько же, сколько "
            "эксплуатация вычислительной техники специализированными организациями — со времен вычислительных "
            "центров, обслуживавших многих потребителей (подраздел 1.3). Острее она стала с переходом к "
            "обслуживанию по договору: у провайдера много клиентов со своими окнами обслуживания и уровнями SLA, "
            "и ручное сопоставление сроков, состояния узлов и окон превратилось в узкое место."),
        labeled_para(doc, "Normal", "Современный статус. ",
            "Системы мониторинга собирают метрики и позволяют на время работ приостанавливать оповещения [7], "
            "но не определяют, какие узлы нуждаются в обслуживании. Крупные аварии по-прежнему обходятся дорого, "
            "а ведущая причина аварий по вине персонала — невыполнение установленных процедур [1, 2]."),
        labeled_para(doc, "Normal", "Ранее применявшиеся способы", " закрывают задачу лишь частично:"),
        new_para(doc, "марк_список", "планирование по календарю учитывает регламентный интервал, но не состояние "
                                     "узла: деградирующий узел ждет срока;"),
        new_para(doc, "марк_список", "реактивное обслуживание по оповещениям мониторинга начинается, когда отказ "
                                     "уже близок или произошел, и расходует бюджет простоя;"),
        new_para(doc, "марк_список", "прогноз отказов моделями машинного обучения требует накопленной и очищенной "
                                     "истории отказов, которой у небольшого провайдера нет."),
        new_para(doc, "Normal", "Подробное сравнение подходов приведено в подразделе 1.3."),
        labeled_para(doc, "Normal", "Предлагаемое решение",
            " ставится между мониторингом и планированием работ. Компонент оценивает риск каждого узла по сроку "
            "ТО и признакам состояния, объясняет рекомендацию и распределяет работы по окнам с учетом их емкости "
            "и состава кластеров, а утверждает план человек. Текущее состояние процесса показано диаграммой AS-IS "
            "в подразделе 2.1, предлагаемое — диаграммой TO-BE в подразделе 4.1."),
    ])
    find_para(doc, "Цель практики —")._p.addprevious(new_para(doc, "Normal",
        "Главный результат работы — пара моделей процесса AS-IS и TO-BE (подразделы 2.1 и 4.1) и программный "
        "компонент, поддерживающий переход к модели TO-BE."))

    # 8 — разбор диаграмм по дорожкам
    old = find_para(doc, "В модели два контура.")._p
    insert_chain(old, [new_para(doc, "Normal", t) for t in (
        "Модель читается слева направо и содержит два контура. Плановый контур занимает дорожки руководителя и "
        "инженера. Он начинается таймерным событием «Начало месяца»: руководитель выполняет задачу «Выгрузить "
        "сроки ТО из реестра (Excel)», затем на дорожке инженера идут задачи «Вручную просмотреть метрики и "
        "журналы узлов» и «Составить список узлов для ТО по опыту». Список возвращается к руководителю на задачу "
        "«Утвердить список работ».",
        "Далее руководитель выполняет задачу «Согласовать окно обслуживания по почте»: запрос окна уходит клиенту "
        "сообщением, ответ клиента возвращается обратно. Шлюз «Окно согласовано?» по ветви «нет» возвращает "
        "процесс к согласованию. Это цикл без срока и без учета причин отказа. Ветвь «да» опускается на дорожку "
        "инженера к задачам «Выполнить ТО в окне обслуживания» и «Вручную отметить выполнение в реестре» и "
        "завершается событием «ТО выполнено».",
        "Реактивный контур занимает две нижние дорожки. Условное стартовое событие «Превышен порог метрики» "
        "запускает задачу системы мониторинга «Сформировать оповещение». Дежурная смена выполняет задачу "
        "«Разобрать оповещение вручную», и шлюз «Нужен ремонт?» ведет либо к событию «Оповещение закрыто», либо к "
        "задаче «Устранить отказ (внеплановый простой)» и событию «Сервис восстановлен». Время этой задачи — "
        "внеплановый простой, который расходует допустимый по договору SLA бюджет простоя. Красным выделены семь "
        "задач, которые выполняются вручную и без единого критерия: это узкие места процесса.")])
    old.getparent().remove(old)
    old = find_para(doc, "Плановый контур запускается еженедельно")._p
    insert_chain(old, [new_para(doc, "Normal", t) for t in (
        "Модель TO-BE также читается слева направо. Плановый контур запускается таймерным событием «Начало "
        "недели» на дорожке системы: задачи «Собрать метрики, инциденты и историю ТО», «Рассчитать риск-балл "
        "узлов» и «Сформировать проект плана по окнам». Проект поднимается на дорожку инженера к задаче «Проверить "
        "рекомендации и их причины», затем к руководителю — «Утвердить план ТО». Цикл стал еженедельным, а не "
        "ежемесячным: подготовка проекта плана больше не требует ручного труда.",
        "После утверждения система выполняет задачу «Уведомить клиента и запросить подтверждение окна» и "
        "обменивается с клиентом сообщениями. Шлюз «Клиент согласен?» по ветви «нет» ведет к задаче системы "
        "«Перенести работу в следующее окно» и снова к уведомлению, по ветви «да» — на дорожку инженера к задачам "
        "«Выполнить ТО в окне обслуживания» и «Отметить выполнение». Контур завершают задача системы «Обновить "
        "историю ТО и отчет по SLA» и событие «ТО выполнено».",
        "Реактивный контур сохранен, но связан с плановым: задача «Записать метрики и сформировать оповещение» "
        "пишет данные в хранилище «БД метрик и инцидентов (PostgreSQL)», откуда их читает первая задача системы. "
        "Если дежурная смена выполняет задачу «Восстановить работу узла и зарегистрировать инцидент», "
        "произошедший отказ повышает риск-балл узла при следующем планировании. Зеленым выделены шесть задач, "
        "которые берет на себя система.")])
    old.getparent().remove(old)

    # 9 — подпункты 2.3.1–2.3.3
    lvl2 = doc.styles["2 ур"].element.find(qn("w:pPr")).find(qn("w:numPr")).find(qn("w:numId")).get(qn("w:val"))
    h3 = ensure_style(doc, "3 ур", "2 ур",
                      f'<w:numPr><w:ilvl w:val="2"/><w:numId w:val="{lvl2}"/></w:numPr><w:outlineLvl w:val="9"/>',
                      '<w:b/><w:bCs/><w:sz w:val="28"/><w:szCs w:val="28"/>')
    for prefix, title in (
            ("Управление версиями, конфигурациями, окружениями и данными. ",
             "Управление версиями, конфигурациями, окружениями и данными"),
            ("Ценностно-этические, общественные и коммуникативные аспекты. ",
             "Ценностно-этические, общественные и коммуникативные аспекты"),
            ("Инженерный расчет: доступность сервиса по простоям. ",
             "Инженерный расчет доступности сервиса по простоям")):
        p = find_para(doc, prefix.strip())
        remove_prefix(p, prefix)
        head = new_para(doc, "Normal", title)
        head.find(qn("w:pPr")).find(qn("w:pStyle")).set(qn("w:val"), h3)
        p._p.addprevious(head)

    # 10 — журнал коммитов в 3.1, сдвиг номеров листингов раздела 3
    n = renumber_listing_refs(doc, {"3.4": "3.5", "3.3": "3.4", "3.2": "3.3"})
    print(f"сдвинуто номеров листингов раздела 3: {n}")
    p = find_para(doc, "журнал коммитов — в Приложении Д.")
    replace_in(p, "журнал коммитов — в Приложении Д.",
               "журнал коммитов — в Листинге 3.2 (полностью — в Приложении Д).")
    insert_chain(p._p, listing_block(doc, "Листинг 3.2 — Журнал коммитов репозитория",
                                     ["$ git log --oneline --reverse"] + git_log_reverse))
    cap = find_para(doc, "Листинг Д.1 —")
    el = cap._p.getnext()
    code_id = style_id(doc, "Листинг. Код")
    while el is not None and el.tag == qn("w:p") and \
            (el.find(qn("w:pPr") + "/" + qn("w:pStyle")) is not None and
             el.find(qn("w:pPr") + "/" + qn("w:pStyle")).get(qn("w:val")) == code_id):
        nxt = el.getnext()
        el.getparent().remove(el)
        el = nxt
    insert_chain(cap._p, listing_block(doc, "", ["$ git log --oneline"] + git_log_desc)[1:])

    renumber_sources(doc)


def main() -> None:
    doc = docx.Document(DOC)
    if len(sys.argv) > 1 and sys.argv[1] == "round-1208":
        log_desc = Path(sys.argv[2]).read_text(encoding="utf-8").splitlines()
        round_2026_12_08(doc, list(reversed(log_desc)), log_desc)
    else:
        round_2026_11_29(doc, docx.Document(sys.argv[1]))
    doc.save(DOC)
    print(f"сохранено: {DOC}")


if __name__ == "__main__":
    main()
