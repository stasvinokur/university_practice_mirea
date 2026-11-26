from maintplan.data import AS_OF, generate, load_csv, node_states, windows, write_csv
from maintplan.service import make_plan


def test_generator_is_deterministic():
    assert generate() == generate()


def test_dataset_shape():
    t = generate()
    assert len(t["node"]) == 28
    assert len(t["metric_daily"]) == 28 * 90
    assert all(w["capacity_h"] == 4.0 for w in t["maintenance_window"])


def test_csv_roundtrip_keeps_node_states(tmp_path):
    t = generate()
    write_csv(t, tmp_path)
    assert node_states(load_csv(tmp_path), AS_OF) == node_states(t, AS_OF)


def test_windows_inside_horizon():
    ws = windows(generate(), AS_OF, horizon_days=7)
    assert ws and all(0 < (w.starts_at.date() - AS_OF).days <= 7 for w in ws)


def test_plan_on_sample_never_puts_two_nodes_of_a_cluster_in_one_window():
    plan = make_plan(generate(), AS_OF)
    seen = set()
    for rs, w in plan.scheduled:
        key = (w.window_id, rs.node.cluster_id)
        assert key not in seen
        seen.add(key)
