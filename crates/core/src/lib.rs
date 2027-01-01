//! The model's core: each second of `platform_crowd_model.model.simulate`,
//! and the search for where trains should stop.
//!
//! Python turns a scenario's `Params` into a `CoreScenario` of plain numbers.
//! From it, this lays out each stopping position's doors and cars,
//! simulates them, and returns a `CoreResult`,
//! which Python turns back into a `Summary` and a `TimeSeries`.
//!
//! - `rules` has the scenario's numbers, in units that add up exactly.
//! - `layout` has how far each stopping position's doors and cars are from each VCE.
//! - `arriving` and `departing` have what passengers do each step.
//! - `simulate` runs every step of one stopping position, and reports everything about it.
//! - `score` finds only what the search needs, much faster.
//! - `search` finds the best stopping position.

// Index loops keep each VCE's and car's parallel arrays in step.
#![allow(clippy::needless_range_loop)]

mod arriving;
mod departing;
mod layout;
mod rules;
mod scenario;
mod score;
mod search;
mod simulate;

use pyo3::pymodule;

#[pymodule(name = "_core")]
mod python {
    use pyo3::PyResult;
    use pyo3::Python;
    use pyo3::exceptions::PyValueError;
    use pyo3::pyfunction;

    use crate::rules::Rules;
    use crate::scenario::Scenario;
    use crate::search;
    use crate::simulate::CoreResult;
    use crate::simulate::simulate;

    fn rules(scenario: Scenario) -> PyResult<Rules> {
        Rules::new(scenario).map_err(PyValueError::new_err)
    }

    /// Simulate `scenario` with its trains stopped with their east ends at `train_east_end`,
    /// without holding the GIL.
    #[pyfunction]
    fn simulate_core(
        py: Python<'_>,
        scenario: Scenario,
        train_east_end: f64,
        record_time_series: bool,
    ) -> PyResult<CoreResult> {
        let rules = rules(scenario)?;
        Ok(py.detach(|| simulate(&rules, train_east_end, record_time_series)))
    }

    /// Where `scenario`'s trains should stop, per `search::best_stopping_position`,
    /// without holding the GIL.
    #[pyfunction]
    fn best_stopping_position(py: Python<'_>, scenario: Scenario) -> PyResult<f64> {
        let rules = rules(scenario)?;
        Ok(py.detach(|| search::best_stopping_position(&rules)))
    }
}
