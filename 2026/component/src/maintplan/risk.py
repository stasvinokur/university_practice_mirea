"""Оценка риска узлов методом взвешенной суммы (SAW).

Каждый фактор нормируется в диапазон [0, 1]; риск-балл R = Σ wᵢ·fᵢ, Σ wᵢ = 1.
"""

from datetime import date

from .model import CRITICALITY, NodeState, RiskScore

WEIGHTS = {
    "overdue": 0.30,  # доля прошедшего межрегламентного интервала
    "incidents": 0.20,  # инциденты за 90 дней
    "disk": 0.15,  # пиковое заполнение диска
    "smart": 0.20,  # рост ошибок SMART
    "criticality": 0.15,  # критичность по договору SLA
}
FACTOR_TITLES = {
    "overdue": "приближается или просрочен срок ТО",
    "incidents": "частые инциденты",
    "disk": "диск почти заполнен",
    "smart": "растут ошибки SMART",
    "criticality": "высокая критичность по SLA",
}

INCIDENTS_CAP = 4  # 4 и более инцидента за 90 дней — максимум фактора
DISK_LOW, DISK_HIGH = 70.0, 95.0  # %, ниже — риска нет, выше — максимум
SMART_CAP = 40  # секторов за 30 дней
OVERDUE_CAP = 1.5  # 150 % интервала и более — максимум


def clamp01(x: float) -> float:
    return max(0.0, min(1.0, x))


def factors(node: NodeState, as_of: date) -> dict[str, float]:
    if node.last_maintenance is None:
        overdue_ratio = OVERDUE_CAP
    else:
        overdue_ratio = (as_of - node.last_maintenance).days / node.interval_days
    return {
        "overdue": clamp01(overdue_ratio / OVERDUE_CAP),
        "incidents": clamp01(node.incidents_90d / INCIDENTS_CAP),
        "disk": clamp01((node.disk_peak_pct - DISK_LOW) / (DISK_HIGH - DISK_LOW)),
        "smart": clamp01(node.smart_growth / SMART_CAP),
        "criticality": CRITICALITY[node.sla_tier],
    }


def score(node: NodeState, as_of: date) -> RiskScore:
    f = factors(node, as_of)
    r = sum(WEIGHTS[k] * v for k, v in f.items())
    return RiskScore(node=node, score=round(r, 4), factors=f)


def rank(nodes: list[NodeState], as_of: date) -> list[RiskScore]:
    """Узлы по убыванию риска; при равенстве — по имени, чтобы порядок был воспроизводимым."""
    return sorted((score(n, as_of) for n in nodes), key=lambda s: (-s.score, s.node.hostname))
