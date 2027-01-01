//! The whole simulation of one stopping position, one step at a time, with everything it reports.
//!
//! `score` finds the dwells and most occupants alone much faster, from the same rules,
//! and `tests/test_stopping_positions.py` checks that they agree.

use pyo3::pyclass;

use crate::arriving::Arriving;
use crate::arriving::Doors;
use crate::departing::Boarding;
use crate::departing::Departing;
use crate::layout::Layout;
use crate::rules::PAX;
use crate::rules::Pax;
use crate::rules::Rules;
use crate::rules::to_f64;

/// What `simulate_core` returns: the summary, the conservation totals,
/// and with `record_time_series`, each second's values, by column.
#[pyclass(get_all, frozen)]
#[derive(Default)]
pub struct CoreResult {
    /// Whether the last train departed and the platform cleared before `max_steps`.
    pub finished: bool,
    pub max_up_rate: f64,
    pub time_at_capacity: i64,
    pub taper_time: Option<i64>,
    pub clear_time: Option<i64>,
    pub arrival_times: Vec<Option<i64>>,
    pub dwells: Vec<Option<i64>>,
    pub boarded_time: Option<i64>,
    pub max_pax_on_platform: f64,
    pub max_occupants: f64,
    pub min_space_per_pax: f64,
    pub vce_gone_up: Vec<f64>,
    pub vce_empty_times: Vec<Option<i64>>,

    pub gone_up: f64,
    pub still_aboard: f64,
    pub arriving_pax_on_platform: f64,
    pub boarded: f64,
    pub still_upstairs: f64,
    pub still_walking_to_cars: f64,
    pub still_waiting_at_cars: f64,

    pub times: Vec<i64>,
    pub arriving_pax_waiting_on_platform: Vec<f64>,
    pub off_rate: Vec<f64>,
    pub on_rate: Vec<f64>,
    pub down_rate: Vec<f64>,
    pub departing_pax_on_platform: Vec<f64>,
    pub total_pax_on_platform: Vec<f64>,
    pub platform_crowding: Vec<f64>,
    pub up_rate: Vec<f64>,
    pub net_pax_flow_rate: Vec<f64>,
    /// Each second, each VCE's queue (pax) and upward flow (pax/s).
    pub vces: Vec<Vec<[f64; 2]>>,
    /// Each second, each train's `TRAIN_COLUMNS`.
    pub train_values: Vec<Vec<[f64; 4]>>,
}

fn calc_space_per_pax(pax_on_platform: Pax, area: f64) -> f64 {
    if pax_on_platform > 0 {
        area / to_f64(pax_on_platform)
    } else {
        area
    }
}

/// One train and its departing passengers.
struct Train {
    arrival: Option<i64>,
    dwell: Option<i64>,
    /// Which `Departing` its passengers come down with.
    group: usize,
    /// Arriving passengers still aboard.
    remaining: Pax,
    /// Arriving passengers alighting this step.
    off: Pax,
    /// Departing passengers coming down this step.
    down: Pax,
    /// Departing passengers boarding this step.
    on: Pax,
    /// Departing passengers on the platform.
    on_platform: Pax,
    boarding: Boarding,
}

impl Train {
    fn boarded(&self, rules: &Rules) -> Pax {
        rules.departing_per_train - self.boarding.left
    }

    /// Whether it's there before anything happens at `time`.
    fn arrived_before(&self, time: i64) -> bool {
        self.arrival.is_some_and(|arrival| arrival < time)
    }

    fn arrived_by(&self, time: i64) -> bool {
        self.arrived_before(time + 1)
    }
}

/// Simulate `rules` with its trains stopped with their east ends at `train_east_end`.
pub fn simulate(rules: &Rules, train_east_end: f64, record: bool) -> CoreResult {
    let scenario = &rules.scenario;
    let vces = 0..rules.vces;
    let layout = Layout::new(rules, train_east_end);
    let mut doors = Doors::<1>::new(rules);
    doors.set_layout(0, &layout);
    let door_rate = rules.door_rate * scenario.doors_per_train as Pax;
    let (mut groups, group_of) = Departing::groups(rules, &layout);
    let start_time = rules.start_time();
    let mut trains: Vec<Train> = group_of
        .iter()
        .enumerate()
        .map(|(train, &group)| Train {
            arrival: (train < scenario.tracks).then(|| rules.scheduled(train)),
            dwell: None,
            group,
            remaining: rules.arriving_per_train,
            off: 0,
            down: 0,
            on: 0,
            on_platform: 0,
            boarding: Boarding::new(rules, &groups[group], start_time),
        })
        .collect();
    let mut arriving = Arriving::new();
    let last_release = scenario.release_times.iter().copied().max().unwrap_or(0);

    let mut vce_gone_up = vec![0_i64; rules.vces];
    let (mut max_up, mut max_on_platform, mut max_occupants) = (0, 0, 0);
    let mut summary = CoreResult {
        min_space_per_pax: calc_space_per_pax(0, scenario.usable_area),
        vce_empty_times: vec![None; rules.vces],
        ..CoreResult::default()
    };

    for time in start_time..start_time + scenario.max_steps {
        for train in &mut trains {
            let alighting = train.arrived_before(time);
            train.off = if alighting {
                train.remaining.min(door_rate)
            } else {
                0
            };
        }
        let still_alighting = arriving.on_platform
            + trains
                .iter()
                .filter(|train| train.arrived_by(time))
                .map(|train| train.remaining)
                .sum::<Pax>();
        arriving.set_directions(rules, still_alighting);
        arriving.counterflow = Departing::any_coming_down(&groups, time);
        let off: Pax = trains.iter().map(|train| train.off).sum();
        if off > 0 {
            doors.choose_vces(rules, [(&mut arriving, off)]);
        }
        let up = arriving.go_up(rules);

        // Departing passengers come down each VCE in proportion to the capacity it has left,
        // and walk from it to a car.
        let capacities = arriving.down_capacities(rules);
        let (all_upstairs, sharing) = Departing::sharing(&groups, time);
        let mut downs = vec![0; groups.len()];
        for (group, down) in groups.iter_mut().zip(&mut downs) {
            if group.coming_down(time) {
                *down = group.come_down(rules, &layout, time, &capacities, all_upstairs, sharing);
            }
        }

        for train in &mut trains {
            train.down = downs[train.group];
            // Each car boards through its own doors,
            // once its train has arrived and everyone has alighted from it.
            let boarding = train.arrived_before(time) && train.off == 0;
            train.on = train.boarding.step(&layout, &groups[train.group], boarding);
            train.on_platform += train.down - train.on;
            train.remaining -= train.off;
        }
        let all_down: Pax = trains.iter().map(|train| train.down).sum();

        max_up = max_up.max(up);
        // Capacity going up now, not counting escalators going down or stairs' lanes for others.
        let capacities = &rules.upward(arriving.counterflow).capacities;
        let capacity: Pax = vces
            .clone()
            .filter(|&vce| arriving.down[vce] == 0)
            .map(|vce| capacities[vce])
            .sum();
        if up >= capacity {
            summary.time_at_capacity += 1;
        }
        for vce in vces.clone() {
            vce_gone_up[vce] += i64::from(arriving.up[vce]);
            if arriving.up[vce] > 0 && arriving.queues[vce] == 0 {
                summary.vce_empty_times[vce] = Some(time);
            }
        }
        if to_f64(arriving.on_platform) > scenario.max_pax_in_stair_queues {
            summary.taper_time = Some(time);
        }
        if summary.clear_time.is_none()
            && trains
                .iter()
                .all(|train| train.arrived_before(time) && train.remaining == 0)
            && arriving.on_platform < PAX
        {
            summary.clear_time = Some(time);
        }
        let departing_on_platform: Pax = trains.iter().map(|train| train.on_platform).sum();
        let upstairs: Pax = groups
            .iter()
            .map(|group| group.upstairs * group.trains)
            .sum();
        if summary.boarded_time.is_none()
            && time >= last_release
            && upstairs + departing_on_platform < PAX
        {
            summary.boarded_time = Some(time);
        }
        for train in 0..trains.len() {
            let Train {
                arrival: Some(arrival),
                dwell: None,
                remaining,
                ref boarding,
                ..
            } = trains[train]
            else {
                continue;
            };
            if time > arrival && remaining == 0 && boarding.done() {
                trains[train].dwell = Some(time - arrival);
                // The next train on its track arrives once it's scheduled and this one departs.
                if let Some(next) = trains.get_mut(train + scenario.tracks) {
                    next.arrival = Some(rules.scheduled(train + scenario.tracks).max(time));
                }
            }
        }

        let on_platform = arriving.on_platform + departing_on_platform;
        let aboard: Pax = trains
            .iter()
            .filter(|train| train.arrived_by(time) && train.dwell.is_none())
            .map(|train| train.remaining + train.boarded(rules))
            .sum();
        max_on_platform = max_on_platform.max(on_platform);
        max_occupants = max_occupants.max(on_platform + aboard);
        let space_per_pax = calc_space_per_pax(on_platform, scenario.usable_area);
        summary.min_space_per_pax = summary.min_space_per_pax.min(space_per_pax);

        if record {
            let on: Pax = trains.iter().map(|train| train.on).sum();
            summary.times.push(time);
            summary
                .arriving_pax_waiting_on_platform
                .push(to_f64(arriving.on_platform));
            summary.off_rate.push(to_f64(off));
            summary.on_rate.push(to_f64(on));
            summary.down_rate.push(to_f64(all_down));
            summary
                .departing_pax_on_platform
                .push(to_f64(departing_on_platform));
            summary.total_pax_on_platform.push(to_f64(on_platform));
            summary.platform_crowding.push(space_per_pax);
            summary.up_rate.push(to_f64(up));
            summary
                .net_pax_flow_rate
                .push(to_f64(all_down + off - up - on));
            summary.vces.push(
                vces.clone()
                    .map(|vce| [to_f64(arriving.queues[vce]), to_f64(arriving.up[vce])])
                    .collect(),
            );
            summary.train_values.push(
                trains
                    .iter()
                    .map(|train| {
                        [
                            to_f64(train.remaining + train.boarded(rules)),
                            to_f64(train.off),
                            to_f64(train.on),
                            to_f64(train.on_platform),
                        ]
                    })
                    .collect(),
            );
        }

        // Stop once the last train has departed and the platform has cleared.
        if summary.clear_time.is_some()
            && summary.boarded_time.is_some()
            && trains.iter().all(|train| train.dwell.is_some())
        {
            summary.finished = true;
            break;
        }
    }

    let vce_gone_up = vce_gone_up.into_iter();
    summary.vce_gone_up = vce_gone_up
        .map(|gone_up| gone_up as f64 / f64::from(PAX))
        .collect();
    summary.max_up_rate = to_f64(max_up);
    summary.max_pax_on_platform = to_f64(max_on_platform);
    summary.max_occupants = to_f64(max_occupants);
    summary.arrival_times = trains.iter().map(|train| train.arrival).collect();
    summary.dwells = trains.iter().map(|train| train.dwell).collect();
    summary.gone_up = summary.vce_gone_up.iter().sum();
    summary.arriving_pax_on_platform = to_f64(arriving.on_platform);
    let sum = |pax: &dyn Fn(&Train) -> Pax| to_f64(trains.iter().map(pax).sum());
    summary.still_aboard = sum(&|train| train.remaining);
    summary.boarded = sum(&|train| train.boarded(rules));
    summary.still_walking_to_cars = sum(&|train| train.on_platform - train.boarding.waiting());
    summary.still_waiting_at_cars = sum(&|train| train.boarding.waiting());
    summary.still_upstairs = trains
        .iter()
        .map(|train| to_f64(groups[train.group].upstairs))
        .sum();
    summary
}
