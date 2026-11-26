"""Инженерный расчёт доступности сервиса по простоям (вариант 5).

Формулы:
    A = (T − Tпр) / T                       — доступность по простоям за период T;
    A = MTBF / (MTBF + MTTR)                — через среднюю наработку на отказ и среднее время восстановления;
    Tдоп = T · (1 − A_SLA)                  — допустимый простой по договору;
    A_посл = Π Aᵢ                           — элементы, соединённые последовательно;
    A_пар = 1 − Π (1 − Aᵢ)                  — резервированные (параллельные) элементы.
"""

import math
from dataclasses import dataclass
from functools import reduce


def availability(period_h: float, downtime_h: float) -> float:
    if period_h <= 0 or not 0 <= downtime_h <= period_h:
        raise ValueError("нужно T > 0 и 0 ≤ Tпр ≤ T")
    return (period_h - downtime_h) / period_h


def from_mtbf(mtbf_h: float, mttr_h: float) -> float:
    if mtbf_h <= 0 or mttr_h < 0:
        raise ValueError("нужно MTBF > 0 и MTTR ≥ 0")
    return mtbf_h / (mtbf_h + mttr_h)


def allowed_downtime(period_h: float, sla: float) -> float:
    if not 0 < sla <= 1:
        raise ValueError("SLA задаётся долей: 0 < SLA ≤ 1")
    return period_h * (1 - sla)


def series(*a: float) -> float:
    return reduce(lambda x, y: x * y, a, 1.0)


def parallel(*a: float) -> float:
    return 1 - reduce(lambda x, y: x * (1 - y), a, 1.0)


def nines(a: float) -> float:
    """Число «девяток»: −log10(1 − A)."""
    return math.inf if a >= 1 else -math.log10(1 - a)


@dataclass(frozen=True)
class Scenario:
    """Исходные данные расчёта для схемы сервиса «балансировщик → 2 реплики приложения → СУБД».

    planned_counted — учитывается ли плановое ТО как простой (договоры SLA часто исключают согласованные окна);
    redundant_edges — зарезервированы ли балансировщик и СУБД (тогда ТО проводится поочерёдно, без простоя).
    """

    name: str
    period_h: float  # T
    failures: float  # число внеплановых отказов узла за T
    mttr_h: float  # среднее время восстановления
    planned_h: float  # плановые работы ТО на узле за T
    planned_counted: bool = True
    redundant_edges: bool = False

    def node_unplanned(self) -> float:
        return availability(self.period_h, self.failures * self.mttr_h)

    def node_total(self) -> float:
        planned = self.planned_h if self.planned_counted else 0.0
        return availability(self.period_h, self.failures * self.mttr_h + planned)

    def service(self) -> float:
        """Реплики приложения обслуживаются поочерёдно, поэтому их ТО сервис не замечает.
        Незарезервированные балансировщик и СУБД на время ТО останавливают сервис."""
        pair = parallel(self.node_unplanned(), self.node_unplanned())
        edge = pair if self.redundant_edges else self.node_total()
        return series(edge, pair, edge)


def table(scenarios: list[Scenario], sla: float) -> list[dict[str, float | str]]:
    rows = []
    for s in scenarios:
        a_srv = s.service()
        rows.append({
            "сценарий": s.name,
            "отказов_за_T": s.failures,
            "Tпр_узла_ч": s.failures * s.mttr_h + (s.planned_h if s.planned_counted else 0.0),
            "A_узла": s.node_total(),
            "A_сервиса": a_srv,
            "простой_сервиса_мин": (1 - a_srv) * s.period_h * 60,
            "допустимо_мин": allowed_downtime(s.period_h, sla) * 60,
            "девятки": nines(a_srv),
        })
    return rows
