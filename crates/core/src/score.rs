//! Scores one stopping position: how long its trains dwell, and the most occupants at once.
//!
//! It follows the same rules as `simulate`, but skips whatever can't change the score:
//!
//! - Steps where nothing happens, or the same thing does again, run all at once.
//! - Once a train's departing passengers are all down, nobody else affects how it boards,
//!   so it boards right away, which gives when it departs and the next arrives.
//! - When trains arrive on a platform that's cleared, their passengers do the same
//!   as the first's to do so did, so that's replayed, unless anyone's coming down against them.
//! - Once every train's departure is known and the last has arrived,
//!   the platform only empties, so nothing's left to find.

use crate::arriving::Arriving;
use crate::departing::Boarding;
use crate::departing::Departing;
use crate::layout::Layout;
use crate::rules::PAX;
use crate::rules::Pax;
use crate::rules::PerVce;
use crate::rules::Rules;
use crate::rules::key_seconds;

/// A time that never comes.
const NEVER: i64 = i64::MAX;

/// How good one stopping position is, or, before it's done, the best it could be.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Score {
    /// The longest and total dwells (s).
    pub longest: i64,
    pub total: i64,
    /// The most passengers on the platform or aboard its trains at once.
    pub occupants: Pax,
}

impl Score {
    /// Worse than any other, for trains that never depart, as `simulate` gives up on them.
    const UNFINISHED: Self = Self {
        longest: i64::MAX,
        total: i64::MAX,
        occupants: Pax::MAX / 2,
    };
}

/// One train, as far as the score needs.
struct Train {
    /// When it arrives, or `NEVER` until that's known, and the same for when it departs.
    arrival: i64,
    departure: i64,
    /// The first step its passengers count as alighting in:
    /// when it arrives, or the step after if it had to wait for the last to depart.
    counts_from: i64,
    /// Whether it's counted in `Scorer::occupants` yet.
    arrived: bool,
    /// Arriving passengers still aboard.
    remaining: Pax,
    /// Which `Departing` its passengers come down with.
    group: usize,
    /// How far it's boarded, once its passengers are nearly all down.
    boarding: Option<Boarding>,
    /// Departing passengers counted in `Scorer::occupants` once they've come down.
    departing: Pax,
}

/// What the arriving passengers do each step from when `trains` alight on an empty platform,
/// until it's empty again, with nobody coming down.
struct Burst {
    trains: usize,
    /// How many go up each VCE, and which escalators go down, each step.
    steps: Vec<(PerVce<Pax>, PerVce<i32>)>,
}

/// Where what the arriving passengers do comes from.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Source {
    Simulated,
    /// Simulated, and recorded in `Scorer::burst`.
    Recorded,
    /// Replayed from this step of `Scorer::burst`.
    Replayed(usize),
}

/// One stopping position being scored.
pub struct Scorer<'a> {
    rules: &'a Rules,
    pub layout: &'a Layout,
    pub arriving: Arriving,
    departing: Vec<Departing>,
    trains: Vec<Train>,
    time: i64,
    /// When to give up, like `simulate`.
    deadline: i64,
    /// Passengers alighting, who have to choose a VCE before the step continues.
    pub alighting: Pax,
    /// Arriving passengers aboard trains that count as alighting.
    aboard: Pax,
    /// Passengers on the platform or aboard its trains.
    occupants: Pax,
    most_occupants: Pax,
    source: Source,
    burst: Option<Burst>,
    /// The next time a train arrives or starts to alight, or departing passengers are released.
    next_event: i64,
    /// The next time a train could depart or have more leave aboard it.
    next_departure: i64,
}

impl<'a> Scorer<'a> {
    pub fn new(rules: &'a Rules, layout: &'a Layout) -> Self {
        let (departing, group_of) = Departing::groups(rules, layout);
        let trains = group_of
            .into_iter()
            .enumerate()
            .map(|(train, group)| {
                let scheduled = rules.scheduled(train);
                let arrival = if train < rules.scenario.tracks {
                    scheduled
                } else {
                    NEVER
                };
                Train {
                    arrival,
                    departure: NEVER,
                    counts_from: arrival,
                    arrived: false,
                    remaining: rules.arriving_per_train,
                    group,
                    boarding: None,
                    departing: rules.departing_per_train,
                }
            })
            .collect();
        let time = rules.start_time();
        Self {
            rules,
            layout,
            arriving: Arriving::new(),
            departing,
            trains,
            time,
            deadline: time + rules.scenario.max_steps,
            alighting: 0,
            aboard: 0,
            occupants: 0,
            most_occupants: 0,
            source: Source::Simulated,
            burst: None,
            next_event: time,
            // With nobody to come down, trains depart once they've alighted.
            next_departure: if rules.departing_per_train < PAX {
                time
            } else {
                NEVER
            },
        }
    }

    /// Simulate until any passengers alight and have to choose a VCE with `Doors::choose_vces`,
    /// or it's done, returning its score.
    pub fn advance(&mut self) -> Option<Score> {
        if self.alighting > 0 {
            self.alighting = 0;
            self.finish_step();
        }
        while !self.done() {
            if self.time >= self.deadline {
                return Some(Score::UNFINISHED);
            }
            if self.time >= self.next_event {
                self.arrive();
            }
            self.alighting = self.alight();
            if self.alighting > 0 {
                return None;
            }
            self.finish_step();
        }
        Some(self.bound())
    }

    /// Whether nothing left can change the score,
    /// since every train has arrived, and it's known when they depart.
    fn done(&self) -> bool {
        let decided = |train: &Train| train.arrived && train.departure != NEVER;
        self.trains.last().is_none_or(decided) && self.trains.iter().all(decided)
    }

    /// Everything after passengers alight.
    fn finish_step(&mut self) {
        let up = self.go_up();
        self.occupants -= up;
        let next = self.come_down(up);
        if next > self.next_departure {
            self.depart(next - 1);
        }
        self.most_occupants = self.most_occupants.max(self.occupants);
        self.time = self.skip_to_next(next);
    }

    /// Count any trains arriving or starting to alight.
    fn arrive(&mut self) {
        let mut next = NEVER;
        for train in &mut self.trains {
            if train.arrival <= self.time && !train.arrived {
                train.arrived = true;
                self.occupants += train.remaining;
            }
            if train.counts_from == self.time {
                self.aboard += train.remaining;
            }
            for time in [train.arrival, train.counts_from] {
                next = next.min(if time > self.time { time } else { NEVER });
            }
        }
        for group in &self.departing {
            if group.release_time > self.time {
                next = next.min(group.release_time);
            }
        }
        self.next_event = next;
    }

    /// Passengers alight, returning how many,
    /// unless they're replayed, so they don't need to choose a VCE.
    fn alight(&mut self) -> Pax {
        let mut alighting = 0;
        if self.aboard > 0 {
            let door_rate = self.rules.door_rate * self.rules.scenario.doors_per_train as Pax;
            let (mut trains, mut starting) = (0, 0);
            for train in &mut self.trains {
                if train.arrival < self.time && train.remaining > 0 {
                    trains += 1;
                    starting += usize::from(train.remaining == self.rules.arriving_per_train);
                    let off = train.remaining.min(door_rate);
                    train.remaining -= off;
                    alighting += off;
                }
            }
            if starting > 0 {
                self.start_burst(starting, starting == trains);
            }
        }
        self.arriving.counterflow = Departing::any_coming_down(&self.departing, self.time);
        if let Source::Replayed(_) = self.source {
            self.aboard -= alighting;
            self.arriving.on_platform += alighting;
            return 0;
        }
        let still_alighting = self.arriving.on_platform + self.aboard;
        self.arriving.set_directions(self.rules, still_alighting);
        self.aboard -= alighting;
        alighting
    }

    /// `trains` start alighting, `alone` or while others still are.
    /// Replay the last time as many did on an empty platform if it'd be the same,
    /// or record this time if it could be again.
    fn start_burst(&mut self, trains: usize, alone: bool) {
        if self.source == Source::Recorded {
            // Others alighted before the platform was empty again.
            self.burst = None;
        }
        self.source = Source::Simulated;
        if !alone || self.arriving.on_platform > 0 {
            return;
        }
        // When the next departing passengers come down against them.
        let next_down = self
            .departing
            .iter()
            .filter(|group| group.upstairs > 0)
            .map(|group| group.release_time.max(self.time))
            .min()
            .unwrap_or(NEVER);
        // The next train to interrupt it, at the earliest.
        let next_arrival = self
            .trains
            .iter()
            .enumerate()
            .filter(|(_, train)| train.arrival >= self.time)
            .map(|(index, train)| match train.arrival {
                NEVER => self.rules.scheduled(index),
                arrival => arrival,
            })
            .min()
            .unwrap_or(NEVER);
        if let Some(burst) = &self.burst
            && burst.trains == trains
        {
            if next_arrival.min(next_down) >= self.time + burst.steps.len() as i64 {
                self.source = Source::Replayed(0);
            }
        } else if (self.time + 1..NEVER).contains(&next_arrival) {
            self.burst = Some(Burst {
                trains,
                steps: Vec::with_capacity(256),
            });
            self.source = Source::Recorded;
        }
    }

    /// Arriving passengers go up, returning how many do.
    fn go_up(&mut self) -> Pax {
        match (self.source, &mut self.burst) {
            (Source::Replayed(step), Some(burst)) => {
                (self.arriving.up, self.arriving.down) = burst.steps[step];
                let up = self.arriving.up.iter().sum();
                self.arriving.on_platform -= up;
                self.replay_from(step + 1);
                up
            }
            (Source::Recorded, _) if self.arriving.counterflow => {
                self.burst = None;
                self.source = Source::Simulated;
                self.arriving.go_up(self.rules)
            }
            (Source::Recorded, Some(burst)) => {
                let up = self.arriving.go_up(self.rules);
                burst.steps.push((self.arriving.up, self.arriving.down));
                if self.aboard == 0 && self.arriving.on_platform == 0 {
                    self.source = Source::Simulated;
                }
                up
            }
            _ if self.arriving.on_platform > 0 => self.arriving.go_up(self.rules),
            _ => {
                self.arriving.up = [0; _];
                0
            }
        }
    }

    /// Replay `burst` from `step` next, unless that's its end.
    fn replay_from(&mut self, step: usize) {
        self.source = match &self.burst {
            Some(burst) if step < burst.steps.len() => Source::Replayed(step),
            _ => Source::Simulated,
        };
    }

    /// Departing passengers come down, this step and any more that would be the same,
    /// returning the step after.
    fn come_down(&mut self, up: Pax) -> i64 {
        let time = self.time;
        let mut next = time + 1;
        let (all_upstairs, sharing) = Departing::sharing(&self.departing, time);
        if sharing == 0 {
            return next;
        }
        let capacities = self.arriving.down_capacities(self.rules);
        let idle = up == 0 && self.arriving.on_platform == 0 && self.aboard == 0;
        let mut nearly_down = false;
        for group in &mut self.departing {
            if !group.coming_down(time) {
                continue;
            }
            let (rules, layout) = (self.rules, self.layout);
            let mut down = group.come_down(rules, layout, time, &capacities, all_upstairs, sharing);
            if idle && sharing.is_power_of_two() {
                // Until anything else happens, everyone keeps coming down the same way,
                // but stop before a train departs, since the most occupants could be just before.
                let until = self.next_event.min(self.next_departure).max(next);
                let (steps, more) = group.repeat_alone(until - next);
                next += steps;
                down += more;
            }
            self.occupants += down * group.trains;
            nearly_down |= group.upstairs < PAX;
        }
        if nearly_down {
            self.next_departure = time;
        }
        next
    }

    /// Trains whose passengers are nearly all down board and depart,
    /// and the next on their tracks arrive,
    /// with everyone who's left aboard them by `time` no longer occupants.
    fn depart(&mut self, time: i64) {
        self.next_departure = NEVER;
        for index in 0..self.trains.len() {
            let train = &mut self.trains[index];
            let group = &self.departing[train.group];
            if train.arrival == NEVER || group.upstairs >= PAX {
                continue;
            }
            let start = train.arrival + self.rules.alighting_steps() + 1;
            let all_down = group.upstairs == 0;
            if !all_down && start > time {
                self.next_departure = self.next_departure.min(start);
                continue;
            }
            let boarding = train
                .boarding
                .get_or_insert_with(|| Boarding::new(self.rules, group, start));
            // Until everyone's down, it can only board as far as those who are.
            while !boarding.done() && (all_down || boarding.time <= time) {
                boarding.step(self.layout, group, true);
            }
            if boarding.done() && train.departure == NEVER {
                train.departure = boarding.time - 1;
                let departure = train.departure;
                if let Some(next) = self.trains.get_mut(index + self.rules.scenario.tracks) {
                    let scheduled = self.rules.scheduled(index + self.rules.scenario.tracks);
                    next.arrival = scheduled.max(departure);
                    next.counts_from = next.arrival + i64::from(departure >= scheduled);
                    if next.arrival == time {
                        next.arrived = true;
                        self.occupants += next.remaining;
                    }
                    self.next_event = self.next_event.min(if next.arrived {
                        next.counts_from
                    } else {
                        next.arrival
                    });
                }
            }
            let train = &mut self.trains[index];
            let boarding = train.boarding.as_mut().expect("it's boarding");
            if train.departure > time {
                // It's still waiting for passengers to come down or to depart.
                self.next_departure = self.next_departure.min(match train.departure {
                    NEVER => time + 1,
                    departure => departure,
                });
                continue;
            }
            // Those left behind keep boarding.
            while boarding.left > 0 && boarding.time <= time {
                boarding.step(self.layout, group, true);
            }
            self.occupants -= train.departing - boarding.left;
            train.departing = boarding.left;
            if boarding.left > 0 {
                self.next_departure = self.next_departure.min(time + 1);
            }
        }
    }

    /// Skip from `next` to when anything but going up happens, if nothing else is happening.
    fn skip_to_next(&mut self, next: i64) -> i64 {
        if self.aboard > 0
            || self.next_event == NEVER
            || Departing::any_coming_down(&self.departing, next - 1)
        {
            return next;
        }
        let steps = self.next_event - next;
        let up = match (self.source, &self.burst) {
            (Source::Replayed(step), Some(burst)) => {
                let steps = &burst.steps[step..];
                let steps = &steps[..steps.len().min((self.next_event - next) as usize)];
                let up = steps.iter().map(|(up, _)| up.iter().sum::<Pax>()).sum();
                let end = step + steps.len();
                self.arriving.on_platform -= up;
                self.replay_from(end);
                up
            }
            _ if self.arriving.on_platform == 0 => 0,
            (Source::Simulated, _) if self.arriving.all_queued() => {
                self.arriving.go_up_for(self.rules, steps)
            }
            _ => return next,
        };
        self.occupants -= up;
        self.next_event
    }

    /// The best the score could still turn out to be, which is the score once it's done.
    pub fn bound(&self) -> Score {
        let shortest = self.rules.shortest_dwell();
        let mut bound = Score {
            longest: 0,
            total: 0,
            occupants: self.most_occupants,
        };
        for train in &self.trains {
            let dwell = match train.departure {
                NEVER => shortest,
                departure => departure - train.arrival,
            };
            bound.longest = bound.longest.max(dwell);
            bound.total += dwell;
        }
        if self.trains.iter().all(|train| train.arrived) {
            return bound;
        }
        // The first step anyone could go up each VCE.
        let first_up: PerVce<i64> = std::array::from_fn(|vce| {
            if self.arriving.heading[vce] > 0 {
                self.time
            } else {
                self.time + key_seconds(self.layout.nearest_door_walks[vce]) as i64
            }
        });
        for train in &self.trains {
            if train.arrived || train.arrival == NEVER {
                continue;
            }
            let arrival = train.arrival;
            // The most who could be gone when it arrives.
            let mut gone: i64 = (0..self.rules.vces)
                .filter(|&vce| self.rules.always_down[vce] == 0)
                .map(|vce| {
                    i64::from(self.rules.capacities[vce]) * (arrival + 1 - first_up[vce]).max(0)
                })
                .sum();
            for other in &self.trains {
                if !other.arrived && other.arrival <= arrival {
                    gone -= i64::from(other.remaining);
                }
                if other.departure < arrival {
                    gone += i64::from(other.departing);
                } else if other.departure == arrival
                    && let Some(boarding) = &other.boarding
                {
                    gone += i64::from(other.departing - boarding.left);
                }
            }
            let occupants = (i64::from(self.occupants) - gone) as Pax;
            bound.occupants = bound.occupants.max(occupants);
        }
        bound
    }
}
