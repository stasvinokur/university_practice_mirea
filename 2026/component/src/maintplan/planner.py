"""Распределение работ ТО по окнам обслуживания (жадный алгоритм).

Узлы обрабатываются по убыванию риска. Узел ставится в самое раннее окно своего клиента, если:
- в окне хватает оставшейся ёмкости (часы работ инженеров);
- в этом окне ещё нет другого узла того же кластера — так кластер сохраняет резерв во время работ.
"""

from collections import defaultdict

from .model import NodeState, Plan, RiskScore, Window

THRESHOLD = 0.35  # ниже этого балла работа не предлагается, если срок ТО ещё не наступил


def needs_maintenance(rs: RiskScore) -> bool:
    return rs.score >= THRESHOLD or rs.factors["overdue"] >= 1 / 1.5  # наступил срок по регламенту


def build_plan(ranked: list[RiskScore], windows: list[Window]) -> Plan:
    plan = Plan()
    left = {w.window_id: w.capacity_h for w in windows}
    clusters_in_window: dict[int, set[int]] = defaultdict(set)
    by_client: dict[int, list[Window]] = defaultdict(list)
    for w in sorted(windows, key=lambda w: (w.starts_at, w.window_id)):
        by_client[w.client_id].append(w)

    for rs in ranked:
        if not needs_maintenance(rs):
            continue
        node: NodeState = rs.node
        options = by_client.get(node.client_id, [])
        if not options:
            plan.unscheduled.append((rs, "у клиента нет окон обслуживания на горизонте планирования"))
            continue
        chosen = None
        for w in options:
            if left[w.window_id] + 1e-9 < node.duration_h:
                continue
            if node.cluster_id in clusters_in_window[w.window_id]:
                continue
            chosen = w
            break
        if chosen is None:
            plan.unscheduled.append((rs, "не хватает ёмкости окон или все окна заняты узлами этого кластера"))
            continue
        left[chosen.window_id] -= node.duration_h
        clusters_in_window[chosen.window_id].add(node.cluster_id)
        plan.scheduled.append((rs, chosen))
    return plan
