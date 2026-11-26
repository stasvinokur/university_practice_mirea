"""Готовит рабочий документ отчёта из шаблона преподавателя (запускается один раз).

Что делает:
1. Берёт `base/Шаблон_с_комментариями.docx` (стили, нумерация заголовков, тема) и убирает комментарии и ВКР-заглушки.
2. Переносит из диплома Зименкова (`base/Диплом_Зименков_ИС.docx`) блоки, которых нет в шаблоне:
   оглавление (TOC), колонтитул с номером страницы, стили «рисунок», «ГДЕ», «марк_список» с нумерацией, стили оглавления.
3. Точечно правит расхождения шаблона с ПРАВИЛАМИ_ОФОРМЛЕНИЯ и добавляет стили подписей таблиц, листингов, формул.
4. Ставит каркас разделов по Инструкции по учебной практике с пометками IN_PROGRESS.

Готовый документ дальше правится только точечно (fill_section.py и руками в Word), поэтому повторный запуск
без --force не перезапишет существующий файл.

Запуск из каталога 2026/: uv run --with python-docx python report/tools/prepare_base.py [--force]
"""

import copy
import random
import sys
from pathlib import Path

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm

REPORT = Path(__file__).resolve().parents[1]
TEMPLATE = REPORT / "base" / "Шаблон_с_комментариями.docx"
DONOR = REPORT / "base" / "Диплом_Зименков_ИС.docx"
OUT = REPORT / "Отчет_Винокур_ИКБО-40-24.docx"

TEXT_WIDTH = 9638  # 210 − 30 − 10 мм в twips
W = nsdecls("w")

# Порядок дочерних элементов по схеме WordprocessingML — Word требует его соблюдать.
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
    "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
    "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
    "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
    "sectPr", "pPrChange",
]
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline",
    "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText",
    "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath",
]
LVL_ORDER = ["start", "numFmt", "lvlRestart", "pStyle", "isLgl", "suff", "lvlText", "lvlPicBulletId",
             "legacy", "lvlJc", "pPr", "rPr"]


# ---------------------------------------------------------------- XML-помощники

def put(parent, tag: str, order: list[str], attrs: dict | None = None):
    """Возвращает дочерний элемент `w:tag`, создавая его на правильной позиции; выставляет атрибуты."""
    el = parent.find(qn(f"w:{tag}"))
    if el is None:
        el = parse_xml(f"<w:{tag} {W}/>")
        pos = order.index(tag)
        anchor = None
        for child in parent:
            local = child.tag.split("}")[1]
            if local in order and order.index(local) > pos:
                anchor = child
                break
        if anchor is None:
            parent.append(el)
        else:
            anchor.addprevious(el)
    for k, v in (attrs or {}).items():
        el.set(qn(f"w:{k}"), str(v))
    return el


def drop(parent, tag: str) -> None:
    el = parent.find(qn(f"w:{tag}"))
    if el is not None:
        parent.remove(el)


def style_by_name(doc, name: str):
    for st in doc.styles.element.findall(qn("w:style")):
        n = st.find(qn("w:name"))
        if n is not None and n.get(qn("w:val")) == name:
            return st
    raise KeyError(name)


def ppr(style_el):
    el = style_el.find(qn("w:pPr"))
    if el is None:
        el = parse_xml(f"<w:pPr {W}/>")
        anchor = style_el.find(qn("w:rPr"))
        if anchor is not None:
            anchor.addprevious(el)
        else:
            style_el.append(el)
    return el


def rpr(style_el):
    el = style_el.find(qn("w:rPr"))
    if el is None:
        el = parse_xml(f"<w:rPr {W}/>")
        style_el.append(el)
    return el


def strip_noise(el):
    """Убирает rsid- и w14-атрибуты из скопированного XML донора."""
    for node in el.iter():
        for attr in list(node.attrib):
            if "rsid" in attr or attr.startswith("{http://schemas.microsoft.com/office/word/2010/wordml}"):
                del node.attrib[attr]
    for r in list(el.iter(qn("w:rsid"))):
        r.getparent().remove(r)
    return el


TNR = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'


def add_style(doc, xml_body: str) -> None:
    doc.styles.element.append(parse_xml(xml_body.replace("<w:style ", f"<w:style {W} ", 1)))


# ---------------------------------------------------------------- шаги

def remove_comments(doc) -> None:
    body = doc.element.body
    for tag in ("w:commentRangeStart", "w:commentRangeEnd"):
        for el in list(body.iter(qn(tag))):
            el.getparent().remove(el)
    for ref in list(body.iter(qn("w:commentReference"))):
        run = ref.getparent()
        run.getparent().remove(run)
    tails = ("/comments", "/commentsExtended", "/commentsIds", "/commentsExtensible", "/people")
    for rid, rel in list(doc.part.rels.items()):
        if rel.reltype.endswith(tails):
            doc.part.rels.pop(rid)


def fix_template_styles(doc) -> None:
    """Точечные правки стилей шаблона под ПРАВИЛА_ОФОРМЛЕНИЯ."""
    # Основной текст: интервал после 0 (в шаблоне наследовалось 8 пт из docDefaults).
    normal = style_by_name(doc, "Normal")
    put(ppr(normal), "spacing", PPR_ORDER, {"after": 0, "line": 360, "lineRule": "auto"})
    put(rpr(normal), "rFonts", RPR_ORDER, {"ascii": "Times New Roman", "hAnsi": "Times New Roman",
                                           "cs": "Times New Roman"})

    # Заголовок раздела с номером: с новой страницы, не отрывать от следующего, уровень 1 оглавления.
    h_num = style_by_name(doc, "Заг_с_цифрой")
    p = ppr(h_num)
    put(p, "keepNext", PPR_ORDER)
    put(p, "pageBreakBefore", PPR_ORDER)
    put(p, "outlineLvl", PPR_ORDER, {"val": 0})

    # Подраздел: в шаблоне outlineLvl=9 (не попадает в оглавление) → уровень 2.
    put(ppr(style_by_name(doc, "2 ур")), "outlineLvl", PPR_ORDER, {"val": 1})

    # Нумерованный список (источники): 16 пт → 14 пт основного текста.
    num_list = rpr(style_by_name(doc, "Нумерован"))
    put(num_list, "sz", RPR_ORDER, {"val": 28})
    put(num_list, "szCs", RPR_ORDER, {"val": 28})


def fix_heading_numbering(doc) -> None:
    """После автономера заголовка — пробел, а не табуляция (п. 2.1.2 ПРАВИЛ)."""
    numbering = doc.part.numbering_part.element
    h_num = style_by_name(doc, "Заг_с_цифрой")
    num_id = h_num.find(qn("w:pPr")).find(qn("w:numPr")).find(qn("w:numId")).get(qn("w:val"))
    num = next(n for n in numbering.findall(qn("w:num")) if n.get(qn("w:numId")) == num_id)
    abstract_id = num.find(qn("w:abstractNumId")).get(qn("w:val"))
    abstract = next(a for a in numbering.findall(qn("w:abstractNum"))
                    if a.get(qn("w:abstractNumId")) == abstract_id)
    for lvl in abstract.findall(qn("w:lvl"))[:3]:
        put(lvl, "suff", LVL_ORDER, {"val": "space"})


def import_donor_styles(doc, donor) -> None:
    """Стили-блоки из диплома Зименкова; свойства приведены к ПРАВИЛАМ."""
    # Стили оглавления: в шаблоне Calibri, курсив, выравнивание по центру — заменяем донорскими (TNR).
    for name, bold in (("toc 1", False), ("toc 2", False)):
        mine = style_by_name(doc, name)
        theirs = strip_noise(copy.deepcopy(style_by_name(donor, name)))
        for tag in ("pPr", "rPr"):
            drop(mine, tag)
            mine.append(copy.deepcopy(theirs.find(qn(f"w:{tag}"))))
        tabs = mine.find(qn("w:pPr")).find(qn("w:tabs"))
        for tab in tabs.findall(qn("w:tab")):
            if tab.get(qn("w:val")) == "right":
                tab.set(qn("w:pos"), str(TEXT_WIDTH))
        # Содержание — основной текст без абзацного отступа (п. 3.3).
        put(mine.find(qn("w:pPr")), "ind", PPR_ORDER, {"left": 0, "firstLine": 0})
        r = mine.find(qn("w:rPr"))
        put(r, "sz", RPR_ORDER, {"val": 28})
        put(r, "szCs", RPR_ORDER, {"val": 28})
        if not bold:
            drop(r, "b")
            drop(r, "bCs")

    # «рисунок» — абзац с изображением и подпись к нему (Таблица 7.1: 12 пт, полужирный, по центру, после 6 пт).
    add_style(doc, f"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="ris">
        <w:name w:val="рисунок"/><w:basedOn w:val="a2"/><w:qFormat/>
        <w:pPr><w:keepLines/><w:spacing w:before="0" w:after="120" w:line="240" w:lineRule="auto"/>
          <w:ind w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="center"/></w:pPr>
        <w:rPr>{TNR}<w:b/><w:bCs/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>""")
    add_style(doc, """<w:style w:type="paragraph" w:customStyle="1" w:styleId="risimg">
        <w:name w:val="рисунок_изображение"/><w:basedOn w:val="ris"/><w:next w:val="ris"/><w:qFormat/>
        <w:pPr><w:keepNext/><w:spacing w:before="120" w:after="0"/></w:pPr></w:style>""")

    # «ГДЕ» — пояснение к формуле без абзацного отступа (п. 5.8), из донора.
    gde = strip_noise(copy.deepcopy(style_by_name(donor, "ГДЕ")))
    gde.set(qn("w:styleId"), "gde")
    drop(gde, "link")
    gde.insert(1, parse_xml(f'<w:basedOn {W} w:val="a2"/>'))
    put(ppr(gde), "ind", PPR_ORDER, {"left": 0, "firstLine": 0})
    put(ppr(gde), "contextualSpacing", PPR_ORDER, {"val": 0})
    doc.styles.element.append(gde)

    # «марк_список» — маркированный список; нумерация копируется из донора, маркер «–» (Таблица 4.1).
    numbering = doc.part.numbering_part.element
    d_numbering = donor.part.numbering_part.element
    d_style = style_by_name(donor, "марк_список")
    d_num_id = d_style.find(qn("w:pPr")).find(qn("w:numPr")).find(qn("w:numId")).get(qn("w:val"))
    d_num = next(n for n in d_numbering.findall(qn("w:num")) if n.get(qn("w:numId")) == d_num_id)
    d_abs_id = d_num.find(qn("w:abstractNumId")).get(qn("w:val"))
    d_abs = next(a for a in d_numbering.findall(qn("w:abstractNum"))
                 if a.get(qn("w:abstractNumId")) == d_abs_id)

    new_abs_id = 1 + max(int(a.get(qn("w:abstractNumId"))) for a in numbering.findall(qn("w:abstractNum")))
    new_num_id = 1 + max(int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num")))
    abs_el = strip_noise(copy.deepcopy(d_abs))
    abs_el.set(qn("w:abstractNumId"), str(new_abs_id))
    for tag in ("nsid", "tmpl"):
        put(abs_el, tag, ["nsid", "multiLevelType", "tmpl", "name", "styleLink", "numStyleLink", "lvl"],
            {"val": f"{random.Random(new_abs_id + len(tag)).getrandbits(32):08X}"})
    lvl0 = abs_el.find(qn("w:lvl"))
    put(lvl0, "pStyle", LVL_ORDER, {"val": "marklist"})
    put(lvl0, "lvlText", LVL_ORDER, {"val": "–"})
    put(lvl0, "pPr", LVL_ORDER)
    put(lvl0.find(qn("w:pPr")), "ind", PPR_ORDER, {"left": 1276, "hanging": 567})
    lvl_rpr = put(lvl0, "rPr", LVL_ORDER)
    for child in list(lvl_rpr):
        lvl_rpr.remove(child)
    lvl_rpr.append(parse_xml(TNR.replace("<w:rFonts ", f"<w:rFonts {W} ", 1)))
    numbering.findall(qn("w:abstractNum"))[-1].addnext(abs_el)
    # w:num идут сразу за последним w:num (после них в шаблоне стоит w:numIdMacAtCleanup).
    numbering.findall(qn("w:num"))[-1].addnext(
        parse_xml(f'<w:num {W} w:numId="{new_num_id}"><w:abstractNumId w:val="{new_abs_id}"/></w:num>'))

    add_style(doc, f"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="marklist">
        <w:name w:val="марк_список"/><w:basedOn w:val="a2"/><w:qFormat/>
        <w:pPr><w:numPr><w:numId w:val="{new_num_id}"/></w:numPr><w:ind w:left="1276" w:hanging="567"/></w:pPr>
        </w:style>""")


def add_rule_styles(doc) -> None:
    """Стили, которых нет ни в шаблоне, ни у донора, — по таблицам 6.1 и 8.1 ПРАВИЛ и разделу 5."""
    add_style(doc, f"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="tblcap">
        <w:name w:val="Надпись. Таблица"/><w:basedOn w:val="a2"/><w:next w:val="tbltext"/><w:qFormat/>
        <w:pPr><w:keepNext/><w:spacing w:before="120" w:after="0" w:line="240" w:lineRule="auto"/>
          <w:ind w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="both"/></w:pPr>
        <w:rPr>{TNR}<w:i/><w:iCs/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>""")
    add_style(doc, f"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="tbltext">
        <w:name w:val="Таблица. Текст"/><w:basedOn w:val="a2"/><w:qFormat/>
        <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
          <w:ind w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/></w:pPr>
        <w:rPr>{TNR}<w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>""")
    add_style(doc, """<w:style w:type="paragraph" w:customStyle="1" w:styleId="tblhead">
        <w:name w:val="Таблица. Заголовок"/><w:basedOn w:val="tbltext"/><w:qFormat/>
        <w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:bCs/></w:rPr></w:style>""")
    add_style(doc, f"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="lstcap">
        <w:name w:val="Листинг. Надпись"/><w:basedOn w:val="a2"/><w:next w:val="lstcode"/><w:qFormat/>
        <w:pPr><w:keepNext/><w:spacing w:before="120" w:after="0" w:line="240" w:lineRule="auto"/>
          <w:ind w:firstLine="0"/><w:contextualSpacing w:val="0"/><w:jc w:val="left"/></w:pPr>
        <w:rPr>{TNR}<w:i/><w:iCs/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>""")
    add_style(doc, """<w:style w:type="paragraph" w:customStyle="1" w:styleId="lstcode">
        <w:name w:val="Листинг. Код"/><w:basedOn w:val="a2"/><w:qFormat/>
        <w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="auto"/>
          <w:left w:val="single" w:sz="4" w:space="4" w:color="auto"/>
          <w:bottom w:val="single" w:sz="4" w:space="1" w:color="auto"/>
          <w:right w:val="single" w:sz="4" w:space="4" w:color="auto"/></w:pBdr>
          <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
          <w:ind w:firstLine="0"/><w:jc w:val="left"/></w:pPr>
        <w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New"/>
          <w:noProof/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>""")
    # Формула по центру, номер «(2.1)» у правого края; до и после — интервал в одну строку (п. 5.2–5.6).
    add_style(doc, f"""<w:style w:type="paragraph" w:customStyle="1" w:styleId="formula">
        <w:name w:val="Формула"/><w:basedOn w:val="a2"/><w:next w:val="gde"/><w:qFormat/>
        <w:pPr><w:keepNext/><w:tabs><w:tab w:val="center" w:pos="{TEXT_WIDTH // 2}"/>
          <w:tab w:val="right" w:pos="{TEXT_WIDTH}"/></w:tabs>
          <w:spacing w:before="420" w:after="420"/><w:ind w:firstLine="0"/>
          <w:contextualSpacing w:val="0"/><w:jc w:val="left"/></w:pPr></w:style>""")


def setup_section(doc, donor) -> None:
    sec = doc.sections[0]
    sec.right_margin = Mm(10)  # в шаблоне 15 мм
    sec.left_margin, sec.top_margin, sec.bottom_margin = Mm(30), Mm(20), Mm(20)

    # Колонтитул с номером страницы по центру — блок из донора.
    d_footer = donor.sections[0].footer._element
    sdt = strip_noise(copy.deepcopy(d_footer.find(qn("w:sdt"))))
    sec.footer.is_linked_to_previous = False
    ftr = sec.footer._element
    for child in list(ftr):
        ftr.remove(child)
    ftr.append(sdt)


def enable_field_update(doc) -> None:
    """Word обновит оглавление при открытии документа."""
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is not None:
        return
    successors = {"hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr",
                  "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
                  "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
                  "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags",
                  "decimalSymbol", "listSeparator"}
    el = parse_xml(f'<w:updateFields {W} w:val="true"/>')
    for child in settings:
        if child.tag.split("}")[1] in successors:
            child.addprevious(el)
            return
    settings.append(el)


# ---------------------------------------------------------------- каркас разделов

SKELETON = [
    ("h1", "ABSTRACT", "Аннотация на английском, 150–200 слов: что создано → зачем и кому → что получилось "
                       "(конкретная реализация) → объём отчёта → по 1 строке на каждый этап. Пишется в конце."),
    ("h1", "ГЛОССАРИЙ", "15–20 профессиональных терминов: термин (RU) — term (EN) — краткое пояснение."),
    ("toc", "СОДЕРЖАНИЕ", None),
    ("h1", "ВВЕДЕНИЕ", "Проблема и её актуальность (со ссылками), профиль ИСППР и вариант 5, цель и задачи, "
                       "разграничение индивидуальной работы и занятий БФТ, ожидаемые результаты."),
    ("hn", "ИССЛЕДОВАТЕЛЬСКИЙ ЭТАП", "Вводный абзац: что сделано на этапе."),
    ("h2", "Предметная область и постановка задачи",
     "ОКВЭД 62.03, учебная организация, услуги; цель и границы процесса «Обслуживание управляемой "
     "вычислительной инфраструктуры», участники, входы, выходы, операции, требования и ограничения; "
     "таблица характеристик процесса."),
    ("h2", "Технический контекст выбранной темы",
     "Точки применения программной автоматизации и исходные данные (метрики, инциденты, регламенты ТО)."),
    ("h2", "Источники, профессиональная среда и исторический контекст",
     "Обзор источников (≥1 иностранный), история области в России в мировом контексте, "
     "настройка рабочей среды и git с реальными подтверждениями."),
    ("h2", "Материалы БФТ: основы DevOps и Linux",
     "3–5 предложений о DevOps и Linux для темы; 1–2 команды Linux с результатами."),
    ("h2", "Вывод по исследовательскому этапу", "Перечень действий этапа и их конкретных итогов."),
    ("hn", "АНАЛИТИЧЕСКИЙ ЭТАП", "Вводный абзац: что сделано на этапе."),
    ("h2", "Модель бизнес-процесса и анализ его работы",
     "BPMN AS-IS, ограничения процесса, операции, целесообразные для автоматизации."),
    ("h2", "Информационные потоки и модель данных",
     "Логическая ER-диаграмма с ключами и кратностями, DFD уровня 0, базовые операции в СУБД."),
    ("h2", "Инструменты, анализ влияния и инженерный расчёт",
     "Управление версиями, окружениями и данными; ценностно-этические аспекты; расчёт доступности по простоям."),
    ("h2", "Материалы БФТ: управление разработкой и PostgreSQL",
     "Абзац о применимости окружений, CI/CD и архитектуры; 1–2 SQL-команды с результатами."),
    ("h2", "Вывод по аналитическому этапу", "Перечень действий этапа и их конкретных итогов."),
    ("hn", "ОРГАНИЗАЦИОННЫЙ ЭТАП", "Вводный абзац: что сделано на этапе."),
    ("h2", "Средства автоматизации и организация разработки",
     "Инструменты конфигурации, развёртывания и контроля состояния; структура репозитория и история изменений."),
    ("h2", "Разработка и тестирование программного компонента",
     "Назначение, входные и выходные данные, алгоритм, запуск, тестовые случаи и фактические результаты."),
    ("h2", "Командное взаимодействие и профессиональное развитие",
     "Обсуждение и рецензирование результатов, роли специалистов, направления развития компетенций."),
    ("h2", "Материалы БФТ: виртуализация, Docker, Ansible и инфраструктурные подходы",
     "По одному ключевому результату для Docker и Ansible; 3–5 предложений про IaC, мониторинг, Consul/etcd."),
    ("h2", "Вывод по организационному этапу", "Перечень действий этапа и их конкретных итогов."),
    ("hn", "ПРОЕКТНЫЙ ЭТАП", "Вводный абзац: что сделано на этапе."),
    ("h2", "Предлагаемый вариант улучшения процесса",
     "BPMN TO-BE, сравнение с AS-IS; модель предлагаемая, не внедрённая."),
    ("h2", "Программная инфраструктура и развёртывание",
     "Компонентная схема; контейнеризация, мониторинг, хранение, развёртывание и восстановление; "
     "что проверено, а что проект."),
    ("h2", "Обоснование решения и итоговые выводы",
     "Обоснование СУБД и структуры хранения; итоговые выводы по истории, этике и инженерному расчёту."),
    ("h2", "Материалы БФТ: балансировка, PostgreSQL и Kubernetes",
     "Один результат проверки балансировки; нужны ли репликация, кластеризация и оркестрация."),
    ("h2", "Вывод по проектному этапу", "Перечень действий этапа и их конкретных итогов."),
    ("h1", "ЗАКЛЮЧЕНИЕ", "Результаты этапов 1–4 по пунктам и приобретённые навыки; все задачи выполнены."),
    ("src", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "Не менее 7 источников, ≥1 иностранный, в порядке упоминания."),
    ("h1", "ПРИЛОЖЕНИЯ", "Перечень приложений; каждое приложение с новой страницы, на каждое есть ссылка в тексте."),
]

STYLE_ID = {"h1": "1a", "hn": "a0", "h2": "23", "toc": "af8", "src": "1a"}


def paragraph(style_id: str, text: str = "", note: bool = False, page_break: bool = False):
    run_pr = '<w:rPr><w:highlight w:val="yellow"/></w:rPr>' if note else ""
    pbb = "<w:pageBreakBefore/>" if page_break else ""
    run = f'<w:r>{run_pr}<w:t xml:space="preserve">{text}</w:t></w:r>' if text else ""
    return parse_xml(f'<w:p {W}><w:pPr><w:pStyle w:val="{style_id}"/>{pbb}</w:pPr>{run}</w:p>')


def toc_field():
    return parse_xml(
        f'<w:p {W}><w:pPr><w:pStyle w:val="a2"/><w:ind w:firstLine="0"/></w:pPr>'
        '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>'
        '<w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr>'
        '<w:t>Оглавление: в Word щёлкните здесь и нажмите F9.</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
    )


def build_skeleton(doc) -> None:
    body = doc.element.body
    sect = body.find(qn("w:sectPr"))
    for child in list(body):
        if child is not sect:
            body.remove(child)

    def add(el):
        sect.addprevious(el)

    for kind, title, note in SKELETON:
        if kind == "toc":
            add(paragraph(STYLE_ID[kind], title, page_break=True))
            add(toc_field())
            continue
        add(paragraph(STYLE_ID[kind], title))
        note_style = "a" if kind == "src" else "a2"
        add(paragraph(note_style, f"IN_PROGRESS: {note}", note=True))


def main() -> None:
    if OUT.exists() and "--force" not in sys.argv:
        sys.exit(f"{OUT.name} уже существует; он правится точечно. Перезапись только с --force.")

    doc = docx.Document(TEMPLATE)
    donor = docx.Document(DONOR)

    remove_comments(doc)
    fix_template_styles(doc)
    fix_heading_numbering(doc)
    import_donor_styles(doc, donor)
    add_rule_styles(doc)
    setup_section(doc, donor)
    enable_field_update(doc)
    build_skeleton(doc)

    doc.core_properties.author = "Винокур С.Е."
    doc.core_properties.title = "Отчёт по учебной практике"
    doc.save(OUT)
    print(f"готово: {OUT}")


if __name__ == "__main__":
    main()
