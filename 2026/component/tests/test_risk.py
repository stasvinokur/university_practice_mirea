import pytest

from conftest import make_node
from maintplan import risk


def test_weights_sum_to_one():
    assert sum(risk.WEIGHTS.values()) == pytest.approx(1.0)


def test_factors_are_clamped(as_of):
    f = risk.factors(make_node(last_days_ago=10_000, incidents=50, disk=120, smart=10_000), as_of)
    assert all(0.0 <= v <= 1.0 for v in f.values())
    assert f["overdue"] == f["incidents"] == f["disk"] == f["smart"] == 1.0


def test_no_maintenance_history_counts_as_overdue(as_of):
    assert risk.factors(make_node(last_days_ago=None), as_of)["overdue"] == 1.0


def test_disk_below_threshold_gives_no_risk(as_of):
    assert risk.factors(make_node(disk=60), as_of)["disk"] == 0.0


def test_ranking_puts_degrading_node_first(as_of):
    healthy = make_node(node_id=1, last_days_ago=30)
    degrading = make_node(node_id=2, last_days_ago=30, smart=30, incidents=2)
    ranked = risk.rank([healthy, degrading], as_of)
    assert [r.node.node_id for r in ranked] == [2, 1]
    assert "растут ошибки SMART" in ranked[0].reasons()


def test_weak_factors_are_not_reported_as_reasons(as_of):
    overdue_only = risk.score(make_node(last_days_ago=300, tier="standard"), as_of)
    assert overdue_only.reasons() == ["приближается или просрочен срок ТО"]


def test_ranking_is_deterministic_on_ties(as_of):
    a, b = make_node(node_id=2), make_node(node_id=1)
    assert [r.node.hostname for r in risk.rank([a, b], as_of)] == ["n01", "n02"]
