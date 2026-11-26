import math

import pytest

from maintplan import availability as av


def test_availability_by_downtime():
    # 0,72 ч простоя за 720 ч — ровно 99,9 %
    assert av.availability(720, 0.72) == pytest.approx(0.999)


def test_availability_from_mtbf_mttr():
    assert av.from_mtbf(999, 1) == pytest.approx(0.999)


def test_allowed_downtime_for_sla_999():
    # 30 сут. при SLA 99,9 % — 43,2 мин допустимого простоя
    assert av.allowed_downtime(720, 0.999) * 60 == pytest.approx(43.2)


def test_series_and_parallel():
    assert av.series(0.99, 0.99) == pytest.approx(0.9801)
    assert av.parallel(0.9, 0.9) == pytest.approx(0.99)
    assert av.series() == 1.0


def test_nines():
    assert av.nines(0.999) == pytest.approx(3.0)
    assert math.isinf(av.nines(1.0))


@pytest.mark.parametrize("args", [(0, 0), (720, -1), (720, 721)])
def test_availability_rejects_bad_input(args):
    with pytest.raises(ValueError):
        av.availability(*args)


def test_planned_work_outside_sla_is_not_downtime():
    s = av.Scenario("x", 720, failures=0.1, mttr_h=2, planned_h=1, planned_counted=False)
    assert s.node_total() == pytest.approx(s.node_unplanned())


def test_redundant_edges_hide_planned_work():
    base = dict(period_h=720, failures=0.1, mttr_h=2, planned_h=2)
    single = av.Scenario("a", **base)
    redundant = av.Scenario("b", **base, redundant_edges=True)
    assert redundant.service() > single.service()
