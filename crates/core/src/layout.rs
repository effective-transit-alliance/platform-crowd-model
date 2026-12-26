//! Where a train's doors and cars are, stopped at one position.

use crate::rules::MAX_CARS;
use crate::rules::NEVER_KEY;
use crate::rules::PerCar;
use crate::rules::PerVce;
use crate::rules::Rules;
use crate::rules::TimeKey;
use crate::rules::key_index;
use crate::rules::key_seconds;
use crate::rules::walk_key;
use crate::scenario::Scenario;

/// Steps ahead that walks can end, which `Rules::new` checks, a power of 2, so `Arriving` can wrap with a mask.
/// At 250 ft/min, it's over 2,000', twice the longest platform.
pub const MAX_WALK: usize = 512;

/// How long passengers take to walk between each door or car and each VCE,
/// with the trains stopped at one position.
#[derive(Clone)]
pub struct Layout {
    /// Each door's time key to walk to each VCE.
    pub door_walks: Vec<PerVce<TimeKey>>,
    /// Each VCE's time key to walk to from its nearest door.
    pub nearest_door_walks: PerVce<TimeKey>,
    /// Each VCE's time key to walk to each car, from its nearest door.
    car_walks: PerVce<PerCar<TimeKey>>,
    /// Each car's maximum boarding rate each step.
    pub board_rates: PerCar<i32>,
}

impl Layout {
    /// The train's doors spread evenly along it, stopped with its east end at `train_east_end`.
    pub fn new(rules: &Rules, train_east_end: f64) -> Self {
        let scenario = &rules.scenario;
        let train_west_end = train_east_end - scenario.train_length;
        let door_spacing = scenario.car_length / scenario.doors_per_car as f64;
        let mut west_ends = PerVce::<f64>::default();
        let mut east_ends = PerVce::<f64>::default();
        west_ends[..rules.vces].copy_from_slice(&scenario.vce_west_ends);
        east_ends[..rules.vces].copy_from_slice(&scenario.vce_east_ends);
        let door_walks: Vec<PerVce<TimeKey>> = (0..scenario.doors_per_train)
            .map(|door| {
                let position = train_west_end + (door as f64 + 0.5) * door_spacing;
                std::array::from_fn(|vce| {
                    let distance = (west_ends[vce] - position)
                        .max(position - east_ends[vce])
                        .max(0.0);
                    let seconds = (distance / scenario.walking_speed).round_ties_even();
                    walk_key(seconds as i32 as u32, vce)
                })
            })
            .collect();

        let mut car_walks = [[NEVER_KEY; MAX_CARS]; _];
        let mut board_rates = [0; MAX_CARS];
        let car_doors = door_walks.chunks(scenario.doors_per_car);
        for (car, doors) in car_doors.enumerate().take(scenario.cars) {
            board_rates[car] = doors.len() as i32 * rules.door_rate;
            for (vce, walks) in car_walks.iter_mut().enumerate().take(rules.vces) {
                let nearest = doors.iter().map(|door| door[vce]).min().expect("a door");
                walks[car] = walk_key(key_seconds(nearest) as u32, car);
            }
        }
        let nearest_door_walks = std::array::from_fn(|vce| {
            let walks = door_walks.iter().map(|walks| walks[vce]);
            walks.min().unwrap_or(NEVER_KEY)
        });
        Self {
            door_walks,
            nearest_door_walks,
            car_walks,
            board_rates,
        }
    }

    /// The car passengers coming down `vce` walk to:
    /// the nearest that isn't `full` yet, or the nearest if they all are.
    pub fn choose_car(&self, vce: usize, loads: &PerCar<i32>, full: i32) -> usize {
        let walks = &self.car_walks[vce];
        let mut nearest = TimeKey::MAX;
        let mut nearest_open = TimeKey::MAX;
        for car in 0..MAX_CARS {
            nearest = nearest.min(walks[car]);
            let open = if loads[car] < full {
                walks[car]
            } else {
                NEVER_KEY
            };
            nearest_open = nearest_open.min(open);
        }
        key_index(if nearest_open < NEVER_KEY {
            nearest_open
        } else {
            nearest
        })
    }

    /// How long (s) `car` takes to walk to from `vce`.
    pub fn car_walk(&self, vce: usize, car: usize) -> i64 {
        key_seconds(self.car_walks[vce][car]) as i64
    }
}

impl Scenario {
    /// Farther (ft) than anyone could walk between a door and a VCE, wherever the trains stop.
    pub fn longest_walk(&self) -> f64 {
        let length = self.platform_length.max(self.train_length);
        let west_ends = self.vce_west_ends.iter().copied();
        let east_ends = self.vce_east_ends.iter().copied();
        let west_end = west_ends.fold(self.platform_east_end - length, f64::min);
        east_ends.fold(self.platform_east_end, f64::max) - west_end
    }

    /// Every stopping position with the train on the platform, from its east end west,
    /// letting a train longer than the platform overhang its west end.
    pub fn stopping_positions(&self) -> Vec<f64> {
        let platform_west_end = self.platform_east_end - self.platform_length;
        let overhang = (self.train_length - self.platform_length).max(0.0);
        let mut positions = Vec::new();
        let mut train_east_end = self.platform_east_end;
        while train_east_end - self.train_length >= platform_west_end - overhang {
            positions.push(train_east_end);
            train_east_end -= self.stopping_position_step;
        }
        positions
    }
}
