"""Test the search for where trains stop, which skips most of the simulation `simulate` runs."""

import dataclasses
from concurrent.futures import ThreadPoolExecutor

import pytest

from platform_crowd_model import _core, model


def stopping_positions(scenario: model.CoreScenario) -> list[float]:
    """Every position the search chooses from, from the platform's east end west."""
    slack = abs(scenario.platform_length - scenario.train_length)
    steps = int(slack // scenario.stopping_position_step)
    if scenario.train_length > scenario.platform_length:
        steps = 0
    return [
        scenario.platform_east_end - step * scenario.stopping_position_step
        for step in range(steps + 1)
    ]


def score(scenario: model.CoreScenario, train_east_end: float) -> tuple[float, int, int]:
    """The most occupants at once, and the longest and total dwells, per the whole simulation."""
    result = _core.simulate_core(scenario, train_east_end, record_time_series=False)
    assert result.finished
    dwells = [dwell for dwell in result.dwells if dwell is not None]
    return result.max_occupants, max(dwells), sum(dwells)


def simulated_best(scenario: model.CoreScenario) -> float:
    """The best position per `model.best_stopping_position`, simulating all of them."""
    positions = stopping_positions(scenario)
    scores = [(*score(scenario, position), position) for position in positions]
    shortest = min(longest for _, longest, _, _ in scores)
    allowed = [s for s in scores if s[1] <= shortest + scenario.stopping_dwell_tolerance]
    fewest = min(occupants for occupants, _, _, _ in allowed)
    tied = [s for s in allowed if s[0] <= fewest + scenario.stopping_occupants_tolerance]
    # `min` returns the first of any tied, the easternmost.
    return min(tied, key=lambda s: (s[1], s[2]))[3]


def test_search_finds_the_best_simulated_position() -> None:
    """The search's shortcuts choose the same position as simulating every one in full."""
    scenarios = [model.core_scenario(params) for params in model.scenarios()]
    with ThreadPoolExecutor() as executor:
        expected = list(executor.map(simulated_best, scenarios))
        found = list(executor.map(_core.best_stopping_position, scenarios))
    assert found == expected


@pytest.mark.parametrize("departing_pax", [0, 1200, 3000])
@pytest.mark.parametrize("cars", [2, 4, 12])
def test_search_with_other_trains(departing_pax: int, cars: int) -> None:
    """
    The search's shortcuts work with nobody or very many departing, not only our scenarios.
    Each of these once missed the most occupants, never finished, or found no train departing.
    """

    def check(params: model.Params) -> None:
        assumptions = dataclasses.replace(
            params.assumptions, departing_pax_per_train=departing_pax, max_train_cars=cars
        )
        scenario = dataclasses.replace(
            model.core_scenario(dataclasses.replace(params, assumptions=assumptions)),
            stopping_position_step=25,
        )
        found = score(scenario, _core.best_stopping_position(scenario))
        assert found == score(scenario, simulated_best(scenario))

    with ThreadPoolExecutor() as executor:
        list(executor.map(check, model.scenarios()))


def test_unfinished_is_an_error() -> None:
    """The search gives up on trains that can never depart, instead of simulating them forever."""
    params = model.scenarios()[0]
    never = dataclasses.replace(model.core_scenario(params), roles=["up" for _ in params.vces])
    position = _core.best_stopping_position(never)
    assert not _core.simulate_core(never, position, record_time_series=False).finished


def test_too_long_a_walk_is_an_error() -> None:
    """Walks longer than the core's arrays hold are refused, not cut short."""
    scenario = dataclasses.replace(model.core_scenario(model.scenarios()[0]), walking_speed=0.5)
    with pytest.raises(ValueError, match="walk"):
        _core.best_stopping_position(scenario)


def test_too_many_vces_is_an_error() -> None:
    """The core's arrays have a fixed size, so more VCEs than that are refused, not dropped."""
    scenario = model.core_scenario(model.scenarios()[0])
    scenario = dataclasses.replace(scenario, vce_capacities=[1.0] * 17)
    with pytest.raises(ValueError, match="17 VCEs"):
        _core.best_stopping_position(scenario)
