"""Erlang C queueing formulas for call-centre staffing.

Traffic intensity A (Erlangs) = calls per interval x AHT / interval length.
For N agents (N > A) the probability that a call waits is Erlang C, computed
here through the numerically stable Erlang B recursion:

    B(0) = 1,  B(k) = A * B(k-1) / (k + A * B(k-1))
    C(N) = N * B(N) / (N - A * (1 - B(N)))

    Service level  SL(t) = 1 - C(N) * exp(-(N - A) * t / AHT)
    Average speed of answer  ASA = C(N) * AHT / (N - A)
    Occupancy = A / N
"""
from __future__ import annotations

import math


def traffic_erlangs(calls: float, aht_s: float, interval_s: float) -> float:
    return calls * aht_s / interval_s


def erlang_b(agents: int, traffic: float) -> float:
    """Blocking probability (Erlang B); Excel: POISSON(N,A,FALSE)/POISSON(N,A,TRUE)."""
    if traffic <= 0:
        return 0.0
    b = 1.0
    for k in range(1, agents + 1):
        b = traffic * b / (k + traffic * b)
    return b


def erlang_c(agents: int, traffic: float) -> float:
    """Probability that an arriving call has to wait."""
    if traffic <= 0:
        return 0.0
    if agents <= traffic:
        return 1.0
    b = 1.0
    for k in range(1, agents + 1):
        b = traffic * b / (k + traffic * b)
    return agents * b / (agents - traffic * (1 - b))


def service_level(agents: int, traffic: float, aht_s: float, target_s: float) -> float:
    """Share of calls answered within target_s seconds."""
    if traffic <= 0:
        return 1.0
    if agents <= traffic:
        return 0.0
    return 1 - erlang_c(agents, traffic) * math.exp(-(agents - traffic) * target_s / aht_s)


def average_speed_of_answer(agents: int, traffic: float, aht_s: float) -> float:
    if traffic <= 0:
        return 0.0
    if agents <= traffic:
        return math.inf
    return erlang_c(agents, traffic) * aht_s / (agents - traffic)


def agents_required(
    calls: float,
    aht_s: float,
    sl_target: float = 0.80,
    target_s: float = 20,
    interval_s: float = 1800,
    max_occupancy: float = 1.0,
) -> int:
    """Smallest number of agents that meets the service level and occupancy cap."""
    if not calls or not aht_s or calls <= 0 or aht_s <= 0:
        return 0
    if math.isnan(calls) or math.isnan(aht_s):
        return 0
    traffic = traffic_erlangs(calls, aht_s, interval_s)
    agents = math.floor(traffic) + 1
    while (
        service_level(agents, traffic, aht_s, target_s) < sl_target
        or traffic / agents > max_occupancy
    ):
        agents += 1
        if agents > 100_000:
            raise RuntimeError("Erlang C did not converge; check the inputs")
    return agents


def scheduled_agents(required: int, shrinkage: float) -> int:
    """Heads to schedule so that `required` are available after shrinkage."""
    if required <= 0:
        return 0
    heads = required / (1 - shrinkage)
    whole = math.floor(heads)
    return whole + 1 if heads - whole > 1e-9 else whole  # ceiling, ignoring float dust
