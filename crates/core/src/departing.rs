//! Departing passengers: come down whatever VCEs have room, walk to a car, and board.

use crate::layout::Layout;
use crate::layout::MAX_WALK;
use crate::rules::MAX_CARS;
use crate::rules::MAX_VCES;
use crate::rules::PAX;
use crate::rules::Pax;
use crate::rules::PerCar;
use crate::rules::PerVce;
use crate::rules::Rules;

/// The departing passengers of the trains released together,
/// who all do the same until they board, so one train's stand for the rest's.
pub struct Departing {
    pub release_time: i64,
    /// How many trains they stand for.
    pub trains: Pax,
    /// One train's passengers still upstairs.
    pub upstairs: Pax,
    /// One train's passengers walking to, waiting at, or aboard each car.
    loads: PerCar<Pax>,
    /// The car those coming down each VCE walk to now.
    cars: PerVce<usize>,
    /// One train's passengers coming down each VCE each step, as of the last,
    /// and the car they walk to and how long it takes.
    flows: PerVce<Flow>,
    /// How the last step came down, which the next repeats if nothing changes.
    last: Step,
    /// How many more (or fewer) of one train's passengers reach each car each step than the last,
    /// from `release_time`, so a steady flow only changes it where it starts and ends.
    reaching_changes: Vec<PerCar<Pax>>,
}

/// How one step came down.
#[derive(Clone, Copy, Default)]
struct Step {
    /// The VCEs' capacities, and their total.
    capacities: PerVce<Pax>,
    capacity: Pax,
    /// Who was coming down, per `Departing::come_down`.
    sharing: u64,
    /// One train's share of the capacity.
    share: f64,
    /// How many of one train's passengers went to each car, and their total.
    car_rates: PerCar<Pax>,
    down: Pax,
    /// How many more steps can repeat it before one fills a car or runs out.
    repeats: Pax,
}

/// Passengers coming down one VCE.
#[derive(Clone, Copy, Default)]
struct Flow {
    rate: Pax,
    car: usize,
    walk: i64,
}

impl Departing {
    /// Each group of trains released together, and which group each train is in.
    pub fn groups(rules: &Rules, layout: &Layout) -> (Vec<Self>, Vec<usize>) {
        let mut cars = [0; _];
        for (vce, car) in cars.iter_mut().enumerate().take(rules.vces) {
            *car = layout.choose_car(vce, &[0; _], rules.car_full);
        }
        let mut groups: Vec<Self> = Vec::with_capacity(rules.scenario.trains);
        let mut group_of = Vec::with_capacity(rules.scenario.trains);
        for &release_time in &rules.scenario.release_times {
            let group = groups
                .iter()
                .position(|group| group.release_time == release_time)
                .unwrap_or_else(|| {
                    groups.push(Self {
                        release_time,
                        trains: 0,
                        upstairs: rules.departing_per_train,
                        loads: [0; _],
                        cars,
                        flows: [Flow::default(); _],
                        last: Step::default(),
                        reaching_changes: Vec::new(),
                    });
                    groups.len() - 1
                });
            groups[group].trains += 1;
            group_of.push(group);
        }
        (groups, group_of)
    }

    /// Whether any are coming down at `time`.
    pub fn coming_down(&self, time: i64) -> bool {
        self.release_time <= time && self.upstairs > 0
    }

    /// Whether any of `groups` are coming down at `time`.
    pub fn any_coming_down(groups: &[Self], time: i64) -> bool {
        groups.iter().any(|group| group.coming_down(time))
    }

    /// How many of `groups` are upstairs and coming down at `time`, and a bit for each that is.
    pub fn sharing(groups: &[Self], time: i64) -> (Pax, u64) {
        let (mut all_upstairs, mut sharing) = (0, 0);
        for (index, group) in groups.iter().enumerate() {
            if group.coming_down(time) {
                all_upstairs += group.upstairs * group.trains;
                sharing |= 1 << index;
            }
        }
        (all_upstairs, sharing)
    }

    /// Come down the VCEs at `time` in proportion to the `capacities` they have left,
    /// sharing them with everyone `all_upstairs` in proportion to how many there are,
    /// and return how many of one train's do.
    /// `sharing` has a bit for each group coming down, i.e. those in `all_upstairs`.
    pub fn come_down(
        &mut self,
        rules: &Rules,
        layout: &Layout,
        time: i64,
        capacities: &PerVce<Pax>,
        all_upstairs: Pax,
        sharing: u64,
    ) -> Pax {
        if self.last.repeats > 0
            && self.last.sharing == sharing
            && self.last.capacities == *capacities
            && all_upstairs > self.last.capacity
        {
            return self.repeat(1);
        }
        let capacity: Pax = capacities.iter().sum();
        if capacity == 0 {
            self.stop(time);
            self.last.capacities = [0; _];
            self.last.repeats = 0;
            return 0;
        }
        if self.last.sharing != sharing {
            // As long as the same groups come down, each one's share stays the same.
            self.last.sharing = sharing;
            self.last.share = f64::from(self.upstairs) / f64::from(all_upstairs);
        }
        let share = if all_upstairs <= capacity {
            f64::from(self.upstairs) / f64::from(capacity)
        } else {
            self.last.share
        };
        self.reserve(time);
        let mut car_rates = [0; MAX_CARS];
        let mut filled = false;
        // Round the running total, so what each VCE takes adds up to exactly the share of them all.
        let (mut capacity_so_far, mut down) = (0, 0);
        for vce in 0..rules.vces.min(MAX_VCES) {
            if capacities[vce] == 0 && self.flows[vce].rate == 0 {
                continue;
            }
            capacity_so_far += capacities[vce];
            let down_so_far = (f64::from(capacity_so_far) * share).round_ties_even() as Pax;
            let down_so_far = down_so_far.min(self.upstairs);
            let rate = down_so_far - down;
            down = down_so_far;
            let car = self.cars[vce] % MAX_CARS;
            self.change_flow(layout, time, vce, car, rate);
            car_rates[car] += rate;
            let load = self.loads[car];
            self.loads[car] += rate;
            if load < rules.car_full && self.loads[car] >= rules.car_full {
                self.fill_car(rules, layout, car);
                filled = true;
            }
        }
        self.upstairs -= down;
        if self.upstairs == 0 {
            self.stop(time + 1);
        }
        let repeats = if filled || down == 0 || self.upstairs == 0 {
            0
        } else {
            let mut repeats = (self.upstairs - 1) / down;
            for car in 0..MAX_CARS {
                let room = rules.car_full - self.loads[car];
                if car_rates[car] > 0 && room > 0 {
                    repeats = repeats.min((room - 1) / car_rates[car]);
                }
            }
            repeats
        };
        self.last = Step {
            capacities: *capacities,
            capacity,
            car_rates,
            down,
            repeats,
            ..self.last
        };
        down
    }

    /// Repeat the last step for up to `steps` more, with nobody else coming down.
    /// Return how many steps it did, and how many of one train's come down.
    pub fn repeat_alone(&mut self, steps: i64) -> (i64, Pax) {
        let all_repeats = (self.upstairs * self.trains - 1).max(0) / self.last.capacity.max(1);
        // Stop with at least one passenger upstairs, before their train could depart.
        let waiting_repeats = (self.upstairs - PAX).max(0) / self.last.down.max(1);
        let repeats = self.last.repeats.min(all_repeats).min(waiting_repeats);
        let steps = steps.min(i64::from(repeats));
        (steps, self.repeat(steps as Pax))
    }

    /// Repeat the last step for `steps` more, and return how many of one train's come down.
    fn repeat(&mut self, steps: Pax) -> Pax {
        for car in 0..MAX_CARS {
            self.loads[car] += self.last.car_rates[car] * steps;
        }
        let down = self.last.down * steps;
        self.last.repeats -= steps;
        self.upstairs -= down;
        down
    }

    /// `rate` start coming down `vce` each step from `time` and walking to `car`.
    fn change_flow(&mut self, layout: &Layout, time: i64, vce: usize, car: usize, rate: Pax) {
        let flow = self.flows[vce];
        if flow.car == car {
            if flow.rate != rate {
                self.flows[vce].rate = rate;
                // A new flow doesn't have its walk yet.
                let walk = layout.car_walk(vce, car);
                self.flows[vce].walk = walk;
                self.change_reaching(time + walk, car, rate - flow.rate);
            }
            return;
        }
        let walk = layout.car_walk(vce, car);
        self.change_reaching(time + flow.walk, flow.car, -flow.rate);
        self.change_reaching(time + walk, car, rate);
        self.flows[vce] = Flow { rate, car, walk };
    }

    /// Nobody comes down from `time`.
    fn stop(&mut self, time: i64) {
        for vce in 0..MAX_VCES {
            let flow = self.flows[vce];
            if flow.rate != 0 {
                self.change_reaching(time + flow.walk, flow.car, -flow.rate);
                self.flows[vce].rate = 0;
            }
        }
    }

    /// `car` is close to full, so those going to it go to others instead.
    fn fill_car(&mut self, rules: &Rules, layout: &Layout, car: usize) {
        for vce in 0..rules.vces {
            if self.cars[vce] == car {
                self.cars[vce] = layout.choose_car(vce, &self.loads, rules.car_full);
            }
        }
    }

    /// Make room in `reaching_changes` for anyone coming down by `time`.
    fn reserve(&mut self, time: i64) {
        let needed = (time - self.release_time) as usize + MAX_WALK + 1;
        if self.reaching_changes.len() < needed {
            // Zero the new ones all at once, which `resize` doesn't.
            let mut longer = vec![[0; _]; needed + MAX_WALK / 2];
            longer[..self.reaching_changes.len()].copy_from_slice(&self.reaching_changes);
            self.reaching_changes = longer;
        }
    }

    fn change_reaching(&mut self, time: i64, car: usize, change: Pax) {
        self.reaching_changes[(time - self.release_time) as usize][car % MAX_CARS] += change;
    }

    /// How many more of one train's passengers reach each car at `time` than the step before.
    pub fn reaching_change(&self, time: i64) -> &PerCar<Pax> {
        let steps = usize::try_from(time - self.release_time).ok();
        steps
            .and_then(|step| self.reaching_changes.get(step))
            .unwrap_or(&[0; _])
    }
}

/// One train boarding, up to some step.
pub struct Boarding {
    /// The next step.
    pub time: i64,
    /// Passengers waiting at each car, and reaching it each step.
    waiting: PerCar<Pax>,
    reaching: PerCar<Pax>,
    /// Passengers left to board, including those still upstairs.
    pub left: Pax,
}

impl Boarding {
    /// A train that first boards at `start`, by when everyone in `departing` reaching it is known.
    pub fn new(rules: &Rules, departing: &Departing, start: i64) -> Self {
        let mut boarding = Self {
            time: start,
            waiting: [0; _],
            reaching: [0; _],
            left: rules.departing_per_train,
        };
        for time in departing.release_time..start {
            boarding.reach(departing.reaching_change(time));
        }
        boarding
    }

    fn reach(&mut self, change: &PerCar<Pax>) {
        for car in 0..MAX_CARS {
            self.reaching[car] += change[car];
            self.waiting[car] += self.reaching[car];
        }
    }

    /// Passengers reach their cars, and if `boarding`, each car boards through its own doors,
    /// returning how many do.
    pub fn step(&mut self, layout: &Layout, departing: &Departing, boarding: bool) -> Pax {
        self.reach(departing.reaching_change(self.time));
        self.time += 1;
        if !boarding {
            return 0;
        }
        let mut total = 0;
        for car in 0..MAX_CARS {
            let on = self.waiting[car].min(layout.board_rates[car]);
            self.waiting[car] -= on;
            total += on;
        }
        self.left -= total;
        total
    }

    /// Whether so few are left to board that the train departs.
    pub fn done(&self) -> bool {
        self.left < PAX
    }

    /// Passengers waiting at the cars.
    pub fn waiting(&self) -> Pax {
        self.waiting.iter().sum()
    }
}
