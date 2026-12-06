import math

import pytest

from wfm.erlang import (
    agents_required, average_speed_of_answer, erlang_b, erlang_c, scheduled_agents, service_level,
)


def erlang_c_closed_form(n: int, a: float) -> float:
    """Textbook formula with factorials, as an independent check of the recursion."""
    top = a**n / math.factorial(n) * n / (n - a)
    bottom = sum(a**k / math.factorial(k) for k in range(n)) + top
    return top / bottom


@pytest.mark.parametrize("n,a", [(2, 0.4), (3, 1.0), (11, 10.0), (14, 10.0), (25, 20.5)])
def test_recursion_matches_closed_form(n, a):
    assert math.isclose(erlang_c(n, a), erlang_c_closed_form(n, a), rel_tol=1e-12)


def test_textbook_example_100_calls_180s():
    # 100 calls per 30 minutes, AHT 180 s: 10 Erlangs. 13 agents give 79.6%, 14 give 88.8%.
    a = 100 * 180 / 1800
    assert service_level(13, a, 180, 20) < 0.80 < service_level(14, a, 180, 20)
    assert agents_required(100, 180, 0.80, 20, 1800) == 14
    assert math.isclose(service_level(14, a, 180, 20), 0.88835, abs_tol=1e-5)
    assert math.isclose(average_speed_of_answer(14, a, 180), 7.836, abs_tol=1e-3)


def test_this_centre_needs_two_agents_per_interval():
    # About 3.2 calls per 30 minutes at 226 s AHT: 1 agent gives ~64%, 2 give ~95%.
    assert agents_required(3.2, 226, 0.80, 20, 1800, 0.85) == 2


def test_occupancy_cap_can_bind():
    # 100 calls at 180 s is 10 Erlangs: a 70% occupancy cap needs ceil(10 / 0.7) = 15 agents.
    assert agents_required(100, 180, 0.80, 20, 1800, max_occupancy=0.70) == 15


def test_edge_cases():
    assert agents_required(0, 180) == 0
    assert agents_required(5, 0) == 0
    assert agents_required(float("nan"), 180) == 0
    assert erlang_c(1, 2.0) == 1.0 and service_level(1, 2.0, 180, 20) == 0.0
    assert erlang_b(0, 1.0) == 1.0


def test_service_level_rises_with_agents():
    a = 7.5
    levels = [service_level(n, a, 240, 20) for n in range(8, 20)]
    assert all(x < y for x, y in zip(levels, levels[1:]))


@pytest.mark.parametrize("req,shrink,heads", [(2, 0.30, 3), (7, 0.30, 10), (10, 0.0, 10), (0, 0.3, 0), (14, 0.30, 20)])
def test_scheduled_agents(req, shrink, heads):
    # 7 / 0.7 is 10.000000000000002 in floating point and must still give 10 heads
    assert scheduled_agents(req, shrink) == heads
