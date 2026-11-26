"""Структуры данных компонента."""

from dataclasses import dataclass, field
from datetime import date, datetime

CRITICALITY = {"standard": 0.4, "business": 0.7, "critical": 1.0}


@dataclass(frozen=True)
class NodeState:
    """Состояние узла на дату расчёта: всё, что нужно для оценки риска."""

    node_id: int
    hostname: str
    client_id: int
    cluster_id: int
    role: str
    sla_tier: str
    interval_days: int  # межрегламентный интервал ТО
    duration_h: float  # длительность работ ТО
    last_maintenance: date | None
    incidents_90d: int
    disk_peak_pct: float  # пиковое заполнение диска за 30 дней
    smart_growth: int  # прирост переназначенных секторов SMART за 30 дней


@dataclass(frozen=True)
class Window:
    window_id: int
    client_id: int
    starts_at: datetime
    ends_at: datetime
    capacity_h: float


@dataclass(frozen=True)
class RiskScore:
    node: NodeState
    score: float
    factors: dict[str, float]  # нормированные значения факторов 0..1

    def reasons(self, top: int = 2) -> list[str]:
        """Объяснение рекомендации для администратора: факторы с наибольшим вкладом wᵢ·fᵢ.

        Причиной считается только выраженный фактор (fᵢ ≥ 0,5), иначе, например, критичность клиента
        уровня standard попадала бы в причины только потому, что она не равна нулю.
        """
        from .risk import WEIGHTS, FACTOR_TITLES

        contrib = sorted(self.factors.items(), key=lambda kv: kv[1] * WEIGHTS[kv[0]], reverse=True)
        strong = [k for k, v in contrib if v >= 0.5]
        return [FACTOR_TITLES[k] for k in (strong or [contrib[0][0]])[:top]]


@dataclass
class Plan:
    scheduled: list[tuple[RiskScore, Window]] = field(default_factory=list)
    unscheduled: list[tuple[RiskScore, str]] = field(default_factory=list)
