"""DFD уровня 0 (нотация Гейна — Сарсона) для системы поддержки планирования ТО — SVG с ручной раскладкой.

Внешние сущности — прямоугольники с тенью, процессы — скруглённые прямоугольники с номером,
хранилища — открытые справа прямоугольники с идентификатором D1…D4.

Запуск: python3 diagrams/tools/dfd_gen.py  (пишет diagrams/png/dfd0.svg; PNG — render_svg.py)
"""

from pathlib import Path
from xml.sax.saxutils import escape

OUT = Path(__file__).resolve().parents[1] / "png" / "dfd0.svg"
W, H = 2200, 800
FONT = "Arial, sans-serif"

ENT = {  # id: (cx, cy, текст)
    "E1": (150, 100, "Система мониторинга"),
    "E3": (1060, 100, "Руководитель службы эксплуатации"),
    "E4": (1650, 100, "Клиент"),
    "E2": (2060, 640, "Инженер эксплуатации"),
}
PROC = {  # id: (cx, cy, номер, текст)
    "P1": (150, 370, "1", "Сбор и нормализация данных"),
    "P2": (730, 370, "2", "Оценка риска узлов"),
    "P3": (1060, 370, "3", "Формирование проекта плана ТО"),
    "P4": (1390, 370, "4", "Согласование окон и уведомление"),
    "P5": (1720, 640, "5", "Выдача нарядов и учёт выполнения"),
}
STORE = {  # id: (cx, cy, текст)
    "D2": (420, 370, "Метрики и инциденты"),
    "D1": (510, 640, "Реестр узлов и регламенты ТО"),
    "D4": (1060, 640, "Договоры SLA и окна"),
    "D3": (1390, 640, "План и история ТО"),
}
EW, EH = 190, 70
PW, PH = 190, 110
SW, SH = 200, 46

FLOWS = [  # (точки, подпись, позиция подписи (x, y), выравнивание)
    ([(150, 135), (150, 315)], "метрики, события", (160, 230), "start"),
    ([(245, 370), (320, 370)], "запись", (282, 358), "middle"),
    ([(520, 370), (635, 370)], "чтение", (577, 358), "middle"),
    ([(510, 617), (510, 520), (690, 520), (690, 425)], "узлы, регламенты", (520, 510), "start"),
    ([(1390, 663), (1390, 740), (770, 740), (770, 425)], "даты последнего ТО", (1080, 730), "middle"),
    ([(825, 370), (965, 370)], "риски, причины", (895, 358), "middle"),
    ([(1060, 617), (1060, 425)], "окна, ёмкость, SLA", (1070, 560), "start"),
    ([(1060, 315), (1060, 135)], "проект плана с причинами", (1070, 230), "start"),
    ([(1155, 100), (1390, 100), (1390, 315)], "утверждённый план", (1400, 210), "start"),
    ([(1485, 355), (1630, 355), (1630, 135)], "уведомление", (1492, 345), "start"),
    ([(1670, 135), (1670, 390), (1485, 390)], "ответ клиента", (1578, 410), "middle"),
    ([(1390, 425), (1390, 617)], "согласованные работы", (1400, 560), "start"),
    ([(1490, 628), (1625, 628)], "работы к выдаче", (1557, 616), "middle"),
    ([(1625, 655), (1490, 655)], "факт выполнения", (1557, 678), "middle"),
    ([(1815, 625), (1965, 625)], "наряд на работы", (1890, 613), "middle"),
    ([(1965, 655), (1815, 655)], "результат работ", (1890, 680), "middle"),
    ([(1720, 585), (1720, 135)], "отчёт по SLA", (1730, 500), "start"),
]
EXTRA_LABELS = []


def wrap(text: str, width: int) -> list[str]:
    words, lines, cur = text.split(), [], ""
    for w in words:
        if len(cur) + len(w) + 1 > width and cur:
            lines.append(cur)
            cur = w
        else:
            cur = f"{cur} {w}".strip()
    return lines + [cur]


def text_block(cx, cy, text, width, size=15, weight="normal"):
    lines = wrap(text, width)
    y0 = cy - (len(lines) - 1) * size * 0.6
    return "".join(
        f'<text x="{cx}" y="{y0 + i * size * 1.2 + size * 0.35}" font-size="{size}" font-weight="{weight}" '
        f'text-anchor="middle" font-family="{FONT}">{escape(line)}</text>' for i, line in enumerate(lines))


def main() -> None:
    s = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">',
         '<defs><marker id="arr" markerWidth="10" markerHeight="10" refX="9" refY="5" orient="auto">'
         '<path d="M0,0 L10,5 L0,10 z" fill="#222"/></marker></defs>',
         f'<rect width="{W}" height="{H}" fill="#fff"/>']
    for pts, label, pos, anchor in FLOWS:
        d = " ".join(f"{'M' if i == 0 else 'L'}{x},{y}" for i, (x, y) in enumerate(pts))
        s.append(f'<path d="{d}" fill="none" stroke="#222" stroke-width="1.8" marker-end="url(#arr)"/>')
        if label:
            s.append(f'<text x="{pos[0]}" y="{pos[1]}" font-size="14" font-style="italic" text-anchor="{anchor}" '
                     f'font-family="{FONT}" fill="#333">{escape(label)}</text>')
    for (x, y), label in EXTRA_LABELS:
        s.append(f'<text x="{x}" y="{y}" font-size="13" font-style="italic" text-anchor="middle" '
                 f'font-family="{FONT}" fill="#333">{label}</text>')
    for cx, cy, text in ENT.values():
        x, y = cx - EW / 2, cy - EH / 2
        s.append(f'<rect x="{x + 6}" y="{y + 6}" width="{EW}" height="{EH}" fill="#90a4ae"/>')
        s.append(f'<rect x="{x}" y="{y}" width="{EW}" height="{EH}" fill="#eceff1" stroke="#37474f" stroke-width="2"/>')
        s.append(text_block(cx, cy, text, 20, weight="bold"))
    for cx, cy, num, text in PROC.values():
        x, y = cx - PW / 2, cy - PH / 2
        s.append(f'<rect x="{x}" y="{y}" width="{PW}" height="{PH}" rx="14" fill="#e3f2fd" stroke="#1565c0" '
                 f'stroke-width="2"/>')
        s.append(f'<line x1="{x}" y1="{y + 28}" x2="{x + PW}" y2="{y + 28}" stroke="#1565c0" stroke-width="1.5"/>')
        s.append(f'<text x="{cx}" y="{y + 20}" font-size="15" font-weight="bold" text-anchor="middle" '
                 f'font-family="{FONT}">{num}</text>')
        s.append(text_block(cx, cy + 14, text, 20))
    for sid, (cx, cy, text) in STORE.items():
        x, y = cx - SW / 2, cy - SH / 2
        s.append(f'<rect x="{x}" y="{y}" width="{SW}" height="{SH}" fill="#fff8e1" stroke="none"/>')
        s.append(f'<path d="M{x + SW},{y} L{x},{y} L{x},{y + SH} L{x + SW},{y + SH}" fill="none" stroke="#6d4c41" '
                 f'stroke-width="2"/>')
        s.append(f'<line x1="{x + 40}" y1="{y}" x2="{x + 40}" y2="{y + SH}" stroke="#6d4c41" stroke-width="1.5"/>')
        s.append(f'<text x="{x + 20}" y="{cy + 5}" font-size="14" font-weight="bold" text-anchor="middle" '
                 f'font-family="{FONT}">{sid}</text>')
        s.append(text_block(cx + 20, cy, text, 20, size=14))
    s.append("</svg>")
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text("\n".join(s), encoding="utf-8")
    print(OUT.name)


if __name__ == "__main__":
    main()
