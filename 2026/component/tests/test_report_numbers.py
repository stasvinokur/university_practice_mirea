"""Числа инженерного расчёта, приведённые в отчёте (подраздел 2.3, Таблицы 2.2 и 2.3), совпадают с расчётом кода."""

import pytest

from maintplan import availability as av
from maintplan.data import generate
from maintplan.service import availability_scenarios, dataset_stats


@pytest.fixture(scope="module")
def stats():
    return dataset_stats(generate())


def test_table_2_2_inputs(stats):
    assert (stats.nodes, stats.incidents) == (28, 9)
    assert round(stats.failures_per_node_30d, 3) == 0.107
    assert round(stats.mttr_h, 2) == 2.15
    assert round(stats.planned_h_per_node_30d, 3) == 0.381


def test_table_2_3_results(stats):
    rows = av.table(availability_scenarios(stats, 0.3), 0.999)
    expected = [  # простой узла, ч; A сервиса; простой сервиса, мин; девятки
        (0.230, 0.999361, 27.6, 3.19),
        (0.161, 0.999552, 19.3, 3.35),
        (0.542, 0.998495, 65.0, 2.82),
        (0.542, None, 0.0, 6.82),
    ]
    for row, (node_h, a, minutes, n9) in zip(rows, expected):
        assert round(row["Tпр_узла_ч"], 3) == node_h
        if a is not None:
            assert round(row["A_сервиса"], 6) == a
        assert round(row["простой_сервиса_мин"], 1) == minutes
        assert round(row["девятки"], 2) == n9
    assert rows[0]["допустимо_мин"] == pytest.approx(43.2)


@pytest.mark.parametrize("r, minutes", [(0.1, 24.9), (0.5, 13.8)])
def test_sensitivity_scenario_2(stats, r, minutes):
    assert round(av.table(availability_scenarios(stats, r), 0.999)[1]["простой_сервиса_мин"], 1) == minutes


@pytest.mark.parametrize("r, minutes", [(0.1, 70.5), (0.5, 59.5)])
def test_sensitivity_scenario_3(stats, r, minutes):
    assert round(av.table(availability_scenarios(stats, r), 0.999)[2]["простой_сервиса_мин"], 1) == minutes
