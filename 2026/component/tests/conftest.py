from datetime import date, datetime

import pytest

from maintplan.model import NodeState, Window

AS_OF = date(2026, 11, 26)


def make_node(node_id=1, cluster_id=1, client_id=1, last_days_ago=200, interval=180, incidents=0,
              disk=50.0, smart=0, tier="standard", duration=1.0) -> NodeState:
    last = None if last_days_ago is None else date.fromordinal(AS_OF.toordinal() - last_days_ago)
    return NodeState(node_id=node_id, hostname=f"n{node_id:02d}", client_id=client_id, cluster_id=cluster_id,
                     role="app", sla_tier=tier, interval_days=interval, duration_h=duration,
                     last_maintenance=last, incidents_90d=incidents, disk_peak_pct=disk, smart_growth=smart)


def make_window(window_id=1, client_id=1, day=28, capacity=4.0) -> Window:
    start = datetime(2026, 11, day, 2, 0)
    return Window(window_id=window_id, client_id=client_id, starts_at=start,
                  ends_at=start.replace(hour=6), capacity_h=capacity)


@pytest.fixture
def as_of():
    return AS_OF
