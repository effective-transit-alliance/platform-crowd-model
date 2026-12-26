//! One scenario, as Python sends it.

use pyo3::Borrowed;
use pyo3::FromPyObject;
use pyo3::PyAny;
use pyo3::PyErr;
use pyo3::PyResult;
use pyo3::exceptions::PyValueError;

/// What a VCE does, like Python's `Role`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum Role {
    Stair,
    Up,
    Down,
    Reversible,
}

impl<'a, 'py> FromPyObject<'a, 'py> for Role {
    type Error = PyErr;

    fn extract(obj: Borrowed<'a, 'py, PyAny>) -> PyResult<Self> {
        match obj.extract::<&str>()? {
            "stair" => Ok(Role::Stair),
            "up" => Ok(Role::Up),
            "down" => Ok(Role::Down),
            "reversible" => Ok(Role::Reversible),
            role => Err(PyValueError::new_err(format!("unknown VCE role {role:?}"))),
        }
    }
}

/// One scenario, as plain numbers, read from Python's `CoreScenario` by attribute.
/// Times are in whole seconds, and distances in feet along the platform.
#[derive(FromPyObject, Clone)]
pub struct Scenario {
    pub trains: usize,
    pub tracks: usize,
    pub headway: i64,
    /// When each train's departing passengers start coming down.
    pub release_times: Vec<i64>,
    pub arriving_pax_per_train: f64,
    pub departing_pax_per_train: f64,
    pub usable_area: f64,
    /// Each VCE's capacity in one direction (pax/s).
    pub vce_capacities: Vec<f64>,
    /// How much of it others coming down take while anyone is (pax/s).
    pub counterflow_lanes: Vec<f64>,
    pub roles: Vec<Role>,
    pub vce_west_ends: Vec<f64>,
    pub vce_east_ends: Vec<f64>,
    pub vce_choice_nearest: bool,
    /// Passengers (pax) at which a car counts as close to full.
    pub car_full: f64,
    /// Passengers (pax) still alighting below which reversible escalators go down.
    pub escalator_reversal_pax: f64,
    pub max_pax_in_stair_queues: f64,
    /// Steps after which the simulation gives up.
    pub max_steps: i64,

    pub platform_east_end: f64,
    pub platform_length: f64,
    pub train_length: f64,
    pub cars: usize,
    pub car_length: f64,
    pub doors_per_car: usize,
    pub doors_per_train: usize,
    /// Each door's flow rate (pax/s), alighting or boarding.
    pub door_flow_rate: f64,
    pub walking_speed: f64,

    /// Distance between the stopping positions `best_stopping_position` tries.
    pub stopping_position_step: f64,
    /// How much longer than the shortest a position's longest dwell can be.
    pub stopping_dwell_tolerance: i64,
    /// How far apart (pax) most occupants at once count as tied.
    pub stopping_occupants_tolerance: f64,
}
