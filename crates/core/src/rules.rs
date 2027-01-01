//! What a scenario fixes for every stopping position, in the units the simulation counts in.

use crate::layout::MAX_WALK;
use crate::scenario::Role;
use crate::scenario::Scenario;

/// Passengers, in units of 1 / `PAX` of one, so adding and subtracting them is exact:
/// everyone who arrives is accounted for, and no rounding errors decide the model's choices.
pub type Pax = i32;

/// One passenger. A `Pax` holds 65,535 of them, about 32 trains' worth.
pub const PAX: Pax = 1 << 15;

/// The most VCEs a platform can have, so each step's loops over them are over whole SIMD registers.
/// It must be a power of 2, for `VCE_MASK`.
pub const MAX_VCES: usize = 16;

/// The most cars a train can have, a power of 2, too.
pub const MAX_CARS: usize = 16;

/// Something for each VCE, padded with VCEs nobody can use.
pub type PerVce<T> = [T; MAX_VCES];

/// Something for each car, padded with cars nobody can walk to.
pub type PerCar<T> = [T; MAX_CARS];

/// Bits of a time key below its time, which hold which VCE or car it's for.
const INDEX_BITS: u32 = MAX_VCES.ilog2();
const _: () = assert!(MAX_VCES.is_power_of_two() && MAX_CARS == MAX_VCES);

/// Time keys per second, i.e. they count about a millisecond each.
const KEYS_PER_SECOND: u32 = 1 << 10;

/// A time key is a time to get to a VCE or car with its index in the low bits,
/// so the least key is the soonest, and the westernmost of any tied,
/// which one `min` finds instead of comparing times and then indices.
pub type TimeKey = u32;

/// The key of walking to `index` in `seconds`.
pub fn walk_key(seconds: u32, index: usize) -> TimeKey {
    ((seconds * KEYS_PER_SECOND) << INDEX_BITS) | index as u32
}

/// The whole seconds in `key`.
pub fn key_seconds(key: TimeKey) -> usize {
    (key >> (INDEX_BITS + KEYS_PER_SECOND.ilog2())) as usize
}

/// Which VCE or car `key` is for.
pub fn key_index(key: TimeKey) -> usize {
    key as usize % MAX_VCES
}

/// The longest wait (s) for a VCE that's sure to be sooner than `NEVER_KEY`.
const MAX_WAIT: f64 = 100_000.0;

/// The most different times departing passengers can be released at,
/// a bit for each in `Departing::sharing`.
const MAX_RELEASES: usize = u64::BITS as usize;

/// Later than any other time, for what nobody can use.
pub const NEVER_KEY: TimeKey = 1 << 31;

/// All ones if `condition`, or else all zeros, to select with `&` in loops over every VCE.
pub fn mask(condition: bool) -> i32 {
    -i32::from(condition)
}

fn pax(value: f64) -> Pax {
    (value * f64::from(PAX)).round() as Pax
}

/// `pax` as a number of passengers.
pub fn to_f64(pax: Pax) -> f64 {
    f64::from(pax) / f64::from(PAX)
}

/// How fast passengers go up.
pub struct Upward {
    /// The most going up each VCE each step.
    pub capacities: PerVce<Pax>,
    /// How much later (in time keys, before `INDEX_BITS`) each passenger ahead makes the next go up.
    wait_per_pax: PerVce<f32>,
}

impl Upward {
    /// How long each VCE takes to take `pax` up, as time keys without an index.
    pub fn waits(&self, pax: &PerVce<Pax>) -> PerVce<TimeKey> {
        std::array::from_fn(|vce| {
            ((pax[vce] as f32 * self.wait_per_pax[vce]) as i32 as TimeKey) << INDEX_BITS
        })
    }
}

/// A scenario's numbers in the simulation's units.
pub struct Rules {
    pub scenario: Scenario,
    pub vces: usize,
    /// Each VCE's capacity in one direction each step.
    pub capacities: PerVce<Pax>,
    /// Going up while nobody's coming down, and while anyone is.
    upward: [Upward; 2],
    /// Masks of each VCE's role.
    pub stairs: PerVce<i32>,
    pub reversible: PerVce<i32>,
    pub always_down: PerVce<i32>,
    pub any_reversible: bool,
    pub arriving_per_train: Pax,
    pub departing_per_train: Pax,
    /// The most each door lets through each step, alighting or boarding.
    pub door_rate: Pax,
    pub car_full: Pax,
    pub escalator_reversal: Pax,
}

impl Rules {
    /// `scenario`'s rules, or why it's too big to simulate.
    pub fn new(scenario: Scenario) -> Result<Self, String> {
        let vces = scenario.vce_capacities.len();
        if vces > MAX_VCES || scenario.cars > MAX_CARS {
            return Err(format!(
                "{vces} VCEs and {} cars are more than `MAX_VCES`, {MAX_VCES}, or `MAX_CARS`, {MAX_CARS}",
                scenario.cars
            ));
        }
        let everyone = scenario.trains as f64
            * (scenario.arriving_pax_per_train + scenario.departing_pax_per_train);
        if everyone > to_f64(Pax::MAX) {
            return Err(format!("{everyone} passengers are more than `Pax` holds"));
        }
        let lanes = scenario.counterflow_lanes.iter();
        let up = scenario.vce_capacities.iter().zip(lanes);
        let slowest = up.map(|(capacity, lane)| capacity - lane);
        let slowest = slowest.fold(f64::INFINITY, f64::min);
        if slowest <= 0.0 || everyone / slowest > MAX_WAIT {
            return Err(format!("a VCE's capacity, {slowest} pax/s, is too low"));
        }
        if pax(scenario.door_flow_rate) <= 0 || scenario.doors_per_train == 0 {
            return Err("nobody can get through the doors".to_string());
        }
        let mut releases = scenario.release_times.clone();
        releases.sort_unstable();
        releases.dedup();
        if releases.len() > MAX_RELEASES {
            return Err(format!(
                "{} release times are more than `MAX_RELEASES`, {MAX_RELEASES}",
                releases.len()
            ));
        }
        let longest_walk = scenario.longest_walk() / scenario.walking_speed;
        if longest_walk.round_ties_even() >= MAX_WALK as f64 {
            return Err(format!(
                "a {longest_walk:.0} s walk isn't less than `MAX_WALK`, {MAX_WALK}"
            ));
        }
        let per_vce = |value: &dyn Fn(usize) -> i32| -> PerVce<i32> {
            std::array::from_fn(|vce| if vce < vces { value(vce) } else { 0 })
        };
        let role = |role: Role| per_vce(&|vce| mask(scenario.roles[vce] == role));
        let capacities = per_vce(&|vce| pax(scenario.vce_capacities[vce]));
        let against_counterflow =
            per_vce(&|vce| capacities[vce] - pax(scenario.counterflow_lanes[vce]));
        let upward = |capacities: PerVce<Pax>| Upward {
            capacities,
            wait_per_pax: std::array::from_fn(|vce| {
                if vce >= vces || scenario.vce_choice_nearest {
                    0.0
                } else {
                    KEYS_PER_SECOND as f32 / capacities[vce] as f32
                }
            }),
        };
        let reversible = role(Role::Reversible);
        Ok(Self {
            vces,
            capacities,
            upward: [upward(capacities), upward(against_counterflow)],
            stairs: role(Role::Stair),
            reversible,
            always_down: role(Role::Down),
            any_reversible: reversible.contains(&mask(true)),
            arriving_per_train: pax(scenario.arriving_pax_per_train),
            departing_per_train: pax(scenario.departing_pax_per_train),
            door_rate: pax(scenario.door_flow_rate),
            car_full: pax(scenario.car_full),
            escalator_reversal: pax(scenario.escalator_reversal_pax),
            scenario,
        })
    }

    /// How fast passengers go up while others are coming down (`counterflow`) or not.
    pub fn upward(&self, counterflow: bool) -> &Upward {
        &self.upward[usize::from(counterflow)]
    }

    /// When each train's scheduled to arrive.
    pub fn scheduled(&self, train: usize) -> i64 {
        train as i64 * self.scenario.headway
    }

    /// Steps each train takes to alight.
    pub fn alighting_steps(&self) -> i64 {
        let rate = self.door_rate * self.scenario.doors_per_train as Pax;
        i64::from((self.arriving_per_train + rate - 1) / rate)
    }

    /// The shortest any train could dwell,
    /// with nobody boarding, or with its departing passengers waiting at every door.
    pub fn shortest_dwell(&self) -> i64 {
        if self.departing_per_train < PAX {
            return self.alighting_steps();
        }
        let boarding = (self.departing_per_train - PAX).max(0)
            / (self.door_rate * self.scenario.doors_per_train as Pax);
        self.alighting_steps() + 1 + i64::from(boarding)
    }

    /// When the simulation starts: when the first departing passengers come down,
    /// or the first train arrives.
    pub fn start_time(&self) -> i64 {
        self.scenario
            .release_times
            .iter()
            .copied()
            .fold(0, i64::min)
    }
}
