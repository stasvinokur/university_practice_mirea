"""Генерация BPMN 2.0 (AS-IS и TO-BE) с разметкой DI для bpmn-js.

Модель описывается компактно: дорожки, элементы в сетке «дорожка × колонка», потоки с правилом трассировки.
Красным выделяются узкие места текущего процесса, зелёным — операции, которые берёт на себя система.

Запуск: python3 diagrams/tools/bpmn_gen.py  (пишет diagrams/src/bpmn_as_is.bpmn и bpmn_to_be.bpmn)
"""

from pathlib import Path
from xml.sax.saxutils import escape

OUT = Path(__file__).resolve().parents[1] / "src"

COL, X0 = 180, 250  # шаг колонок и центр первой колонки
LANE_H, POOL_Y = 160, 150  # высота дорожки, верх пула исполнителя
TASK_W, TASK_H, EV, GW = 140, 90, 36, 50
CLIENT_Y, CLIENT_H = 30, 70
RED = ('#c62828', '#ffcdd2')
GREEN = ('#2e7d32', '#c8e6c9')
GREY = ('#37474f', '#eceff1')


def X(col: float) -> float:
    return X0 + col * COL


class Model:
    def __init__(self, pid: str, pool_name: str, lanes: list[tuple[str, str]], client: str):
        self.pid, self.pool_name, self.lanes, self.client = pid, pool_name, lanes, client
        self.nodes: dict[str, dict] = {}
        self.flows: list[dict] = []
        self.msgs: list[dict] = []
        self.assocs: list[dict] = []

    def lane_y(self, lane: str) -> float:
        idx = [k for k, _ in self.lanes].index(lane)
        return POOL_Y + idx * LANE_H + LANE_H / 2

    def add(self, nid, kind, lane, col, name="", color=None, sub=None, label="auto"):
        self.nodes[nid] = dict(id=nid, kind=kind, lane=lane, col=col, name=name, color=color, sub=sub,
                               label=label)

    def flow(self, src, tgt, name="", route="auto", via=None):
        self.flows.append(dict(src=src, tgt=tgt, name=name, route=route, via=via))

    def msg(self, node, direction, name, dx):
        self.msgs.append(dict(node=node, dir=direction, name=name, dx=dx))

    def assoc(self, src, tgt):
        self.assocs.append(dict(src=src, tgt=tgt))

    # ---------------------------------------------------------------- геометрия
    def box(self, nid):
        n = self.nodes[nid]
        cx, cy = X(n["col"]), self.lane_y(n["lane"])
        w, h = {"task": (TASK_W, TASK_H), "gateway": (GW, GW), "store": (60, 54)}.get(n["kind"], (EV, EV))
        return cx - w / 2, cy - h / 2, w, h

    def anchor(self, nid, side):
        x, y, w, h = self.box(nid)
        return {"l": (x, y + h / 2), "r": (x + w, y + h / 2), "t": (x + w / 2, y), "b": (x + w / 2, y + h)}[side]

    def route(self, f):
        s, t = f["src"], f["tgt"]
        if f["via"]:
            return [self.anchor(s, f["via"][0])] + f["via"][1:-1] + [self.anchor(t, f["via"][-1])]
        sl, tl = self.nodes[s]["lane"], self.nodes[t]["lane"]
        (sx, sy), (tx, ty) = self.anchor(s, "r"), self.anchor(t, "l")
        r = f["route"]
        if r == "auto" and sl == tl:
            return [(sx, sy), (tx, ty)]
        if r == "auto":  # вправо — вертикально посередине между колонками — вправо
            xm = (sx + tx) / 2
            return [(sx, sy), (xm, sy), (xm, ty), (tx, ty)]
        if r in ("up", "down"):  # выход из вершины шлюза, затем вправо к цели
            gx, gy = self.anchor(s, "t" if r == "up" else "b")
            return [(gx, gy), (gx, ty), (tx, ty)]
        if r in ("right_up", "right_down"):  # вправо до центра цели, затем к её низу или верху
            cx, _ = self.anchor(t, "t")
            end = self.anchor(t, "b" if r == "right_up" else "t")
            return [(sx, sy), (cx, sy), end]
        if r == "loop_under":  # возврат назад под элементами дорожки
            (bx, by), (ex, ey) = self.anchor(s, "b"), self.anchor(t, "b")
            y = self.lane_y(sl) + LANE_H / 2 - 12
            return [(bx, by), (bx, y), (ex, y), (ex, ey)]
        if r == "straight_down":
            return [self.anchor(s, "b"), self.anchor(t, "t")]
        if r == "straight_up":
            return [self.anchor(s, "t"), self.anchor(t, "b")]
        raise ValueError(r)

    # ---------------------------------------------------------------- XML
    def xml(self) -> str:
        last_col = max(n["col"] for n in self.nodes.values())
        pool_x, pool_w = X0 - 160, (X(last_col) + 110) - (X0 - 160)
        pool_h = LANE_H * len(self.lanes)
        incoming = {k: [] for k in self.nodes}
        outgoing = {k: [] for k in self.nodes}
        for i, f in enumerate(self.flows):
            f["id"] = f"Flow_{i + 1}"
            outgoing[f["src"]].append(f["id"])
            incoming[f["tgt"]].append(f["id"])

        p = []
        p.append('<?xml version="1.0" encoding="UTF-8"?>')
        p.append('<bpmn:definitions xmlns:bpmn="http://www.omg.org/spec/BPMN/20100524/MODEL" '
                 'xmlns:bpmndi="http://www.omg.org/spec/BPMN/20100524/DI" '
                 'xmlns:dc="http://www.omg.org/spec/DD/20100524/DC" xmlns:di="http://www.omg.org/spec/DD/20100524/DI" '
                 'xmlns:bioc="http://bpmn.io/schema/bpmn/biocolor/1.0" '
                 'xmlns:color="http://www.omg.org/spec/BPMN/non-normative/color/1.0" '
                 f'id="Defs_{self.pid}" targetNamespace="http://bpmn.io/schema/bpmn" '
                 'exporter="maintplan bpmn_gen" exporterVersion="1.0">')
        p.append(f'<bpmn:collaboration id="Collab_{self.pid}">')
        p.append(f'<bpmn:participant id="P_client" name="{escape(self.client)}"/>')
        p.append(f'<bpmn:participant id="P_main" name="{escape(self.pool_name)}" processRef="Proc_{self.pid}"/>')
        for i, m in enumerate(self.msgs):
            m["id"] = f"Msg_{i + 1}"
            src, tgt = (m["node"], "P_client") if m["dir"] == "out" else ("P_client", m["node"])
            p.append(f'<bpmn:messageFlow id="{m["id"]}" name="{escape(m["name"])}" sourceRef="{src}" targetRef="{tgt}"/>')
        p.append('</bpmn:collaboration>')

        p.append(f'<bpmn:process id="Proc_{self.pid}" isExecutable="false">')
        p.append(f'<bpmn:laneSet id="LaneSet_{self.pid}">')
        for key, name in self.lanes:
            p.append(f'<bpmn:lane id="Lane_{key}" name="{escape(name)}">')
            for n in self.nodes.values():
                if n["lane"] == key:
                    p.append(f'<bpmn:flowNodeRef>{n["id"]}</bpmn:flowNodeRef>')
            p.append('</bpmn:lane>')
        p.append('</bpmn:laneSet>')

        for n in self.nodes.values():
            tag = {"start": "startEvent", "end": "endEvent", "task": "task", "gateway": "exclusiveGateway",
                   "store": "dataStoreReference"}[n["kind"]]
            body = "".join(f"<bpmn:incoming>{x}</bpmn:incoming>" for x in incoming[n["id"]])
            body += "".join(f"<bpmn:outgoing>{x}</bpmn:outgoing>" for x in outgoing[n["id"]])
            if n["kind"] == "task":
                ins = [a for a in self.assocs if a["tgt"] == n["id"]]
                outs = [a for a in self.assocs if a["src"] == n["id"]]
                if ins:
                    body += f'<bpmn:property id="Prop_{n["id"]}" name="__targetRef_placeholder"/>'
                for k, a in enumerate(ins):
                    a["id"] = f'DIA_{n["id"]}_{k}'
                    body += (f'<bpmn:dataInputAssociation id="{a["id"]}"><bpmn:sourceRef>{a["src"]}</bpmn:sourceRef>'
                             f'<bpmn:targetRef>Prop_{n["id"]}</bpmn:targetRef></bpmn:dataInputAssociation>')
                for k, a in enumerate(outs):
                    a["id"] = f'DOA_{n["id"]}_{k}'
                    body += (f'<bpmn:dataOutputAssociation id="{a["id"]}"><bpmn:targetRef>{a["tgt"]}</bpmn:targetRef>'
                             '</bpmn:dataOutputAssociation>')
            if n["sub"] == "timer":
                body += f'<bpmn:timerEventDefinition id="Timer_{n["id"]}"/>'
            elif n["sub"] == "conditional":
                body += (f'<bpmn:conditionalEventDefinition id="Cond_{n["id"]}">'
                         '<bpmn:condition xsi:type="bpmn:tFormalExpression" '
                         'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"/></bpmn:conditionalEventDefinition>')
            p.append(f'<bpmn:{tag} id="{n["id"]}" name="{escape(n["name"])}">{body}</bpmn:{tag}>')
        for f in self.flows:
            p.append(f'<bpmn:sequenceFlow id="{f["id"]}" name="{escape(f["name"])}" '
                     f'sourceRef="{f["src"]}" targetRef="{f["tgt"]}"/>')
        p.append('</bpmn:process>')

        # ------------------------------------------------ DI
        p.append(f'<bpmndi:BPMNDiagram id="Diagram_{self.pid}"><bpmndi:BPMNPlane id="Plane_{self.pid}" '
                 f'bpmnElement="Collab_{self.pid}">')
        p.append(f'<bpmndi:BPMNShape id="P_client_di" bpmnElement="P_client" isHorizontal="true">'
                 f'<dc:Bounds x="{pool_x}" y="{CLIENT_Y}" width="{pool_w}" height="{CLIENT_H}"/></bpmndi:BPMNShape>')
        p.append(f'<bpmndi:BPMNShape id="P_main_di" bpmnElement="P_main" isHorizontal="true">'
                 f'<dc:Bounds x="{pool_x}" y="{POOL_Y}" width="{pool_w}" height="{pool_h}"/></bpmndi:BPMNShape>')
        for i, (key, _) in enumerate(self.lanes):
            p.append(f'<bpmndi:BPMNShape id="Lane_{key}_di" bpmnElement="Lane_{key}" isHorizontal="true">'
                     f'<dc:Bounds x="{pool_x + 30}" y="{POOL_Y + i * LANE_H}" width="{pool_w - 30}" '
                     f'height="{LANE_H}"/></bpmndi:BPMNShape>')
        for n in self.nodes.values():
            x, y, w, h = self.box(n["id"])
            col = ""
            if n["color"]:
                stroke, fill = n["color"]
                col = (f' bioc:stroke="{stroke}" bioc:fill="{fill}" color:background-color="{fill}" '
                       f'color:border-color="{stroke}"')
            label = ""
            if n["kind"] in ("start", "end", "gateway", "store"):
                lw = 170 if n["kind"] == "gateway" else 120
                lx = x + w / 2 - lw / 2
                pos = n["label"] if n["label"] != "auto" else ("above" if n["kind"] == "gateway" else "below")
                ly = {"above": y - 40, "below": y + h + 4}.get(pos, y + h / 2 - 25)
                if pos == "right":
                    lx = x + w + 8
                elif pos == "left":
                    lx = x - lw - 8
                label = (f'<bpmndi:BPMNLabel><dc:Bounds x="{lx}" y="{ly}" width="{lw}" '
                         f'height="34"/></bpmndi:BPMNLabel>')
            gw = ' isMarkerVisible="true"' if n["kind"] == "gateway" else ""
            p.append(f'<bpmndi:BPMNShape id="{n["id"]}_di" bpmnElement="{n["id"]}"{gw}{col}>'
                     f'<dc:Bounds x="{x}" y="{y}" width="{w}" height="{h}"/>{label}</bpmndi:BPMNShape>')
        for f in self.flows:
            pts = self.route(f)
            wp = "".join(f'<di:waypoint x="{px}" y="{py}"/>' for px, py in pts)
            label = ""
            if f["name"]:
                (ax, ay), (bx, by) = pts[0], pts[1]
                lx, ly = (ax + bx) / 2 + 4, (ay + by) / 2 - 22
                label = f'<bpmndi:BPMNLabel><dc:Bounds x="{lx}" y="{ly}" width="30" height="16"/></bpmndi:BPMNLabel>'
            p.append(f'<bpmndi:BPMNEdge id="{f["id"]}_di" bpmnElement="{f["id"]}">{wp}{label}</bpmndi:BPMNEdge>')
        for m in self.msgs:
            x, y, w, h = self.box(m["node"])
            mx = x + w / 2 + m["dx"]
            a, b = (y, CLIENT_Y + CLIENT_H) if m["dir"] == "out" else (CLIENT_Y + CLIENT_H, y)
            p.append(f'<bpmndi:BPMNEdge id="{m["id"]}_di" bpmnElement="{m["id"]}">'
                     f'<di:waypoint x="{mx}" y="{a}"/><di:waypoint x="{mx}" y="{b}"/>'
                     f'<bpmndi:BPMNLabel><dc:Bounds x="{mx + 8 if m["dir"] == "in" else mx - 178}" '
                     f'y="{(a + b) / 2 - 10}" width="170" height="16"/>'
                     '</bpmndi:BPMNLabel></bpmndi:BPMNEdge>')
        for a in self.assocs:
            if a["tgt"] in self.nodes and self.nodes[a["tgt"]]["kind"] == "task":
                pts = [self.anchor(a["src"], "t"), self.anchor(a["tgt"], "b")]
            else:
                pts = [self.anchor(a["src"], "t"), self.anchor(a["tgt"], "b")]
            wp = "".join(f'<di:waypoint x="{px}" y="{py}"/>' for px, py in pts)
            p.append(f'<bpmndi:BPMNEdge id="{a["id"]}_di" bpmnElement="{a["id"]}">{wp}</bpmndi:BPMNEdge>')
        p.append('</bpmndi:BPMNPlane></bpmndi:BPMNDiagram></bpmn:definitions>')
        return "\n".join(p)


def as_is() -> Model:
    m = Model("asis", "Провайдер управляемой инфраструктуры (учебная организация): обслуживание узлов — AS-IS",
              [("mgr", "Руководитель службы эксплуатации"), ("eng", "Инженер эксплуатации"),
               ("duty", "Дежурная смена"), ("mon", "Система мониторинга")],
              "Клиент (владелец обслуживаемой инфраструктуры)")
    # плановый контур
    m.add("S1", "start", "mgr", 0, "Начало месяца", sub="timer")
    m.add("T1", "task", "mgr", 1, "Выгрузить сроки ТО из реестра (Excel)", RED)
    m.add("T2", "task", "eng", 2, "Вручную просмотреть метрики и журналы узлов", RED)
    m.add("T3", "task", "eng", 3, "Составить список узлов для ТО по опыту", RED)
    m.add("T4", "task", "mgr", 4, "Утвердить список работ")
    m.add("T5", "task", "mgr", 5, "Согласовать окно обслуживания по почте", RED)
    m.add("G1", "gateway", "mgr", 6, "Окно согласовано?")
    m.add("T6", "task", "eng", 7, "Выполнить ТО в окне обслуживания")
    m.add("T7", "task", "eng", 8, "Вручную отметить выполнение в реестре", RED)
    m.add("E1", "end", "eng", 9, "ТО выполнено")
    for a, b in [("S1", "T1"), ("T1", "T2"), ("T2", "T3"), ("T3", "T4"), ("T4", "T5"), ("T5", "G1"),
                 ("T6", "T7"), ("T7", "E1")]:
        m.flow(a, b)
    m.flow("G1", "T6", "да", route="right_down")
    m.flow("G1", "T5", "нет", route="loop_under")
    m.msg("T5", "out", "запрос окна", -25)
    m.msg("T5", "in", "ответ клиента", 25)
    # реактивный контур
    m.add("S2", "start", "mon", 0, "Превышен порог метрики", sub="conditional")
    m.add("T8", "task", "mon", 1, "Сформировать оповещение")
    m.add("T9", "task", "duty", 2, "Разобрать оповещение вручную", RED)
    m.add("G2", "gateway", "duty", 3, "Нужен ремонт?")
    m.add("T10", "task", "duty", 4, "Устранить отказ (внеплановый простой)", RED)
    m.add("E3", "end", "duty", 5, "Сервис восстановлен")
    m.add("E2", "end", "mon", 3, "Оповещение закрыто")
    for a, b in [("S2", "T8"), ("T8", "T9"), ("T9", "G2"), ("T10", "E3")]:
        m.flow(a, b)
    m.flow("G2", "T10", "да")
    m.flow("G2", "E2", "нет", route="straight_down")
    return m


def to_be() -> Model:
    m = Model("tobe", "Провайдер управляемой инфраструктуры (учебная организация): обслуживание узлов — TO-BE",
              [("mgr", "Руководитель службы эксплуатации"), ("eng", "Инженер эксплуатации"),
               ("sys", "Система maintplan"),
               ("duty", "Дежурная смена"), ("mon", "Система мониторинга")],
              "Клиент (владелец обслуживаемой инфраструктуры)")
    m.add("S1", "start", "sys", 0, "Начало недели", sub="timer")
    m.add("T1", "task", "sys", 1, "Собрать метрики, инциденты и историю ТО", GREEN)
    m.add("T2", "task", "sys", 2, "Рассчитать риск-балл узлов", GREEN)
    m.add("T3", "task", "sys", 3, "Сформировать проект плана по окнам", GREEN)
    m.add("T4", "task", "eng", 4, "Проверить рекомендации и их причины")
    m.add("T5", "task", "mgr", 5, "Утвердить план ТО")
    m.add("T6", "task", "sys", 6, "Уведомить клиента и запросить подтверждение окна", GREEN)
    m.add("G1", "gateway", "sys", 7, "Клиент согласен?", label="below")
    m.add("T7", "task", "sys", 8, "Перенести работу в следующее окно", GREEN)
    m.add("T8", "task", "eng", 8, "Выполнить ТО в окне обслуживания")
    m.add("T9", "task", "eng", 9, "Отметить выполнение")
    m.add("T10", "task", "sys", 10, "Обновить историю ТО и отчёт по SLA", GREEN)
    m.add("E1", "end", "sys", 11, "ТО выполнено")
    for a, b in [("S1", "T1"), ("T1", "T2"), ("T2", "T3"), ("T3", "T4"), ("T4", "T5"), ("T5", "T6"),
                 ("T6", "G1"), ("T8", "T9"), ("T9", "T10"), ("T10", "E1")]:
        m.flow(a, b)
    m.flow("G1", "T8", "да", route="up")
    m.flow("G1", "T7", "нет")
    m.flow("T7", "T6", route="loop_under")
    m.msg("T6", "out", "уведомление об окне", -25)
    m.msg("T6", "in", "ответ клиента", 25)
    # реактивный контур и данные
    m.add("S2", "start", "mon", 0, "Превышен порог метрики", sub="conditional")
    m.add("T11", "task", "mon", 1, "Записать метрики и сформировать оповещение")
    m.add("DS", "store", "duty", 1, "БД метрик и инцидентов (PostgreSQL)", GREY, label="left")
    m.add("T12", "task", "duty", 2, "Разобрать оповещение")
    m.add("G2", "gateway", "duty", 3, "Нужен ремонт?")
    m.add("T13", "task", "duty", 4, "Восстановить работу узла и зарегистрировать инцидент")
    m.add("E3", "end", "duty", 5, "Сервис восстановлен")
    m.add("E2", "end", "mon", 3, "Оповещение закрыто")
    for a, b in [("S2", "T11"), ("T11", "T12"), ("T12", "G2"), ("T13", "E3")]:
        m.flow(a, b)
    m.flow("G2", "T13", "да")
    m.flow("G2", "E2", "нет", route="straight_down")
    m.assoc("T11", "DS")
    m.assoc("DS", "T1")
    return m


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    for name, model in (("bpmn_as_is", as_is()), ("bpmn_to_be", to_be())):
        (OUT / f"{name}.bpmn").write_text(model.xml(), encoding="utf-8")
        print(f"{name}.bpmn")
