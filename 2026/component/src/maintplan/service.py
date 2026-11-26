"""Сценарии использования компонента: построение плана и статистика для инженерного расчёта."""

from dataclasses import dataclass
from datetime import date

from . import availability as av
from .data import AS_OF, node_states, windows
from .model import Plan
from .planner import build_plan
from .risk import rank


def make_plan(tables: dict, as_of: date = AS_OF, horizon_days: int = 14) -> Plan:
    return build_plan(rank(node_states(tables, as_of), as_of), windows(tables, as_of, horizon_days))


def plan_to_dict(plan: Plan, as_of: date) -> dict:
    return {
        "as_of": as_of.isoformat(),
        "scheduled": [
            {"hostname": rs.node.hostname, "role": rs.node.role, "score": rs.score,
             "window_start": w.starts_at.isoformat(sep=" ", timespec="minutes"),
             "duration_h": rs.node.duration_h, "reasons": rs.reasons()}
            for rs, w in plan.scheduled],
        "unscheduled": [{"hostname": rs.node.hostname, "score": rs.score, "reason": why}
                        for rs, why in plan.unscheduled],
    }


@dataclass(frozen=True)
class DatasetStats:
    nodes: int
    incidents: int
    days: int
    mttr_h: float  # среднее время восстановления по инцидентам
    failures_per_node_30d: float
    planned_h_per_node_30d: float  # средняя нагрузка регламентного ТО на узел


def dataset_stats(t: dict, days: int = 90) -> DatasetStats:
    durations = [(i["resolved_at"] - i["started_at"]).total_seconds() / 3600 for i in t["incident"]]
    rules = {r["id"]: r for r in t["maintenance_rule"]}
    planned = [float(rules[n["rule_id"]]["duration_h"]) * 30 / int(rules[n["rule_id"]]["interval_days"])
               for n in t["node"]]
    n = len(t["node"])
    return DatasetStats(
        nodes=n, incidents=len(durations), days=days,
        mttr_h=sum(durations) / len(durations) if durations else 0.0,
        failures_per_node_30d=len(durations) / n * 30 / days,
        planned_h_per_node_30d=sum(planned) / n,
    )


def availability_scenarios(stats: DatasetStats, reduction: float, period_h: float = 720.0) -> list[av.Scenario]:
    """AS-IS — реактивное обслуживание без регламентных окон.
    TO-BE — плановое ТО в окнах снижает число внеплановых отказов на долю `reduction` (допущение расчёта),
    но добавляет плановые работы; варианты различаются учётом окон в SLA и резервированием."""
    f, mttr, planned = stats.failures_per_node_30d, stats.mttr_h, stats.planned_h_per_node_30d
    f2 = f * (1 - reduction)
    return [
        av.Scenario("1 AS-IS", period_h, f, mttr, 0.0),
        av.Scenario("2 TO-BE, окна вне SLA", period_h, f2, mttr, planned, planned_counted=False),
        av.Scenario("3 TO-BE, полный учёт", period_h, f2, mttr, planned, planned_counted=True),
        av.Scenario("4 TO-BE + резерв", period_h, f2, mttr, planned, planned_counted=True, redundant_edges=True),
    ]
