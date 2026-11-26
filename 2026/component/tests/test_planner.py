from conftest import make_node, make_window
from maintplan.planner import build_plan
from maintplan.risk import rank


def test_empty_input_gives_empty_plan():
    plan = build_plan([], [])
    assert plan.scheduled == [] and plan.unscheduled == []


def test_low_risk_node_is_not_scheduled(as_of):
    fresh = make_node(last_days_ago=5)
    plan = build_plan(rank([fresh], as_of), [make_window()])
    assert plan.scheduled == [] and plan.unscheduled == []


def test_window_capacity_is_respected(as_of):
    nodes = [make_node(node_id=i, cluster_id=i, duration=2.0) for i in range(1, 4)]  # 3 × 2 ч
    plan = build_plan(rank(nodes, as_of), [make_window(window_id=1, capacity=4.0),
                                           make_window(window_id=2, day=30, capacity=4.0)])
    per_window = {}
    for rs, w in plan.scheduled:
        per_window[w.window_id] = per_window.get(w.window_id, 0) + rs.node.duration_h
    assert len(plan.scheduled) == 3
    assert all(h <= 4.0 for h in per_window.values())


def test_one_node_per_cluster_in_a_window(as_of):
    nodes = [make_node(node_id=1, cluster_id=7), make_node(node_id=2, cluster_id=7)]
    plan = build_plan(rank(nodes, as_of), [make_window(window_id=1), make_window(window_id=2, day=30)])
    assert {w.window_id for _, w in plan.scheduled} == {1, 2}


def test_node_without_client_windows_is_reported(as_of):
    plan = build_plan(rank([make_node(client_id=9)], as_of), [make_window(client_id=1)])
    assert plan.scheduled == []
    assert "нет окон" in plan.unscheduled[0][1]


def test_higher_risk_gets_earlier_window(as_of):
    risky = make_node(node_id=1, cluster_id=1, smart=40, duration=3.0)
    normal = make_node(node_id=2, cluster_id=2, duration=3.0)
    plan = build_plan(rank([normal, risky], as_of), [make_window(window_id=1, day=28),
                                                     make_window(window_id=2, day=30)])
    first = {rs.node.node_id: w.window_id for rs, w in plan.scheduled}
    assert first == {1: 1, 2: 2}
