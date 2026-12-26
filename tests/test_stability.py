"""Test that tiny differences in the model's inputs only make small differences in its results."""

import dataclasses
import random

from platform_crowd_model import _core, model

MAX_DWELL_CHANGE = 3
"""The most seconds a dwell can change, over the 2 s at most measured at every position."""


def test_tiny_changes_dont_cascade() -> None:
    """
    Changing every VCE's capacity by up to 0.01% barely changes any train's dwell.
    When stairs could fill up and let nobody down, it could change one by minutes.
    """
    rng = random.Random(0)
    for params in model.scenarios():
        scenario = model.core_scenario(params)
        changes = [1 + rng.uniform(-1e-4, 1e-4) for _ in scenario.vce_capacities]
        changed = dataclasses.replace(
            scenario,
            vce_capacities=[
                capacity * change
                for capacity, change in zip(scenario.vce_capacities, changes, strict=True)
            ],
        )
        # A few positions from the east end, whether or not they're the best.
        slack = max(scenario.platform_length - scenario.train_length, 0)
        for fraction in (0, 0.25, 0.5, 0.75, 1):
            position = scenario.platform_east_end - fraction * slack
            before = _core.simulate_core(scenario, position, record_time_series=False).dwells
            after = _core.simulate_core(changed, position, record_time_series=False).dwells
            for dwell, changed_dwell in zip(before, after, strict=True):
                assert dwell is not None and changed_dwell is not None
                assert abs(changed_dwell - dwell) <= MAX_DWELL_CHANGE, params.name
