//! Arriving passengers: each door's walk to the quickest VCE, queue there, and go up.

use crate::layout::Layout;
use crate::layout::MAX_WALK;
use crate::rules::MAX_VCES;
use crate::rules::NEVER_KEY;
use crate::rules::Pax;
use crate::rules::PerVce;
use crate::rules::Rules;
use crate::rules::TimeKey;
use crate::rules::key_index;
use crate::rules::key_seconds;
use crate::rules::mask;

/// The arriving passengers on one platform.
pub struct Arriving {
    /// Passengers queued at each VCE.
    pub queues: PerVce<Pax>,
    /// Passengers queued at or walking to each VCE.
    pub heading: PerVce<Pax>,
    /// Passengers going up each VCE this step.
    pub up: PerVce<Pax>,
    /// Masks of the escalators going down this step.
    pub down: PerVce<i32>,
    /// Whether anyone's coming down this step, taking a lane of each stair.
    pub counterflow: bool,
    /// Passengers on the platform.
    pub on_platform: Pax,
    /// Passengers still walking to a VCE.
    walking: Pax,
    /// Passengers reaching each VCE each step, in a ring of the next `MAX_WALK` steps from `now`.
    /// It's empty until anyone alights, since a search never gets that far with most positions.
    reaching: Vec<PerVce<Pax>>,
    now: usize,
}

impl Arriving {
    pub fn new() -> Self {
        Self {
            queues: [0; _],
            heading: [0; _],
            up: [0; _],
            down: [0; _],
            counterflow: false,
            on_platform: 0,
            walking: 0,
            reaching: Vec::new(),
            now: 0,
        }
    }

    /// Set which way the escalators go,
    /// with `still_alighting` passengers on the platform or aboard trains that have arrived.
    /// Reversible ones go down once few enough are, and nobody's left heading to them.
    pub fn set_directions(&mut self, rules: &Rules, still_alighting: Pax) {
        self.down = rules.always_down;
        if rules.any_reversible && still_alighting < rules.escalator_reversal {
            for vce in 0..MAX_VCES {
                self.down[vce] |= rules.reversible[vce] & mask(self.heading[vce] == 0);
            }
        }
    }

    /// Whoever reaches a VCE this step joins its queue, and its queue goes up,
    /// returning how many do.
    pub fn go_up(&mut self, rules: &Rules) -> Pax {
        if self.reaching.is_empty() {
            return 0;
        }
        let reaching = &mut self.reaching[self.now];
        self.now = (self.now + 1) % MAX_WALK;
        let capacities = &rules.upward(self.counterflow).capacities;
        let (mut reached, mut total) = (0, 0);
        for vce in 0..MAX_VCES {
            let queue = self.queues[vce] + reaching[vce];
            let up = queue.min(capacities[vce]);
            reached += reaching[vce];
            total += up;
            self.queues[vce] = queue - up;
            self.heading[vce] -= up;
            self.up[vce] = up;
        }
        *reaching = [0; _];
        self.walking -= reached;
        self.on_platform -= total;
        total
    }

    /// Whether nobody's walking, so until more alight, queues only shrink.
    pub fn all_queued(&self) -> bool {
        self.walking == 0
    }

    /// `go_up` for `steps` at once, once `all_queued`, with nobody coming down.
    pub fn go_up_for(&mut self, rules: &Rules, steps: i64) -> Pax {
        let steps = steps.min(i64::from(Pax::MAX)) as Pax;
        let capacities = &rules.upward(false).capacities;
        let mut total = 0;
        for vce in 0..MAX_VCES {
            let up = self.queues[vce].min(capacities[vce].saturating_mul(steps));
            self.queues[vce] -= up;
            self.heading[vce] -= up;
            total += up;
        }
        self.on_platform -= total;
        total
    }

    /// Passengers each VCE can take down this step:
    /// whatever capacity is left after those going up, unless it's an escalator going up.
    pub fn down_capacities(&self, rules: &Rules) -> PerVce<Pax> {
        std::array::from_fn(|vce| {
            (rules.capacities[vce] - self.up[vce]) & (rules.stairs[vce] | self.down[vce])
        })
    }
}

/// `LANES` platforms' doors, side by side, for their passengers to choose VCEs in parallel.
///
/// Each door's passengers choose knowing what the last door's did,
/// so one platform's choices can't run in parallel, but separate platforms' can.
/// It's most of the model's work, so searches simulate this many stopping positions together.
pub struct Doors<const LANES: usize> {
    /// Each door's time key to walk to each VCE in each lane.
    walks: Vec<PerVce<[TimeKey; LANES]>>,
}

impl<const LANES: usize> Doors<LANES> {
    /// Every lane needs `set_layout` before anyone alights in it.
    pub fn new(rules: &Rules) -> Self {
        Self {
            walks: vec![[[0; _]; _]; rules.scenario.doors_per_train],
        }
    }

    /// Simulate a platform laid out as `layout` in `lane` from now on.
    pub fn set_layout(&mut self, lane: usize, layout: &Layout) {
        for (walks, door_walks) in self.walks.iter_mut().zip(&layout.door_walks) {
            for vce in 0..MAX_VCES {
                walks[vce][lane] = door_walks[vce];
            }
        }
    }

    /// Each lane's `alighting` passengers, spread evenly over its doors,
    /// walk to the VCE that takes them up soonest:
    /// the later of their walk there and when everyone heading to it has gone up.
    /// Each door adds its own wait, rounded down, to the last's,
    /// so the last door's waits can be short by a time key for each door.
    /// Lanes with nobody alighting are unchanged, but no faster.
    pub fn choose_vces(&self, rules: &Rules, mut lanes: [(&mut Arriving, Pax); LANES]) {
        let doors = self.walks.len() as Pax;
        let per_door = lanes.each_ref().map(|(_, alighting)| alighting / doors);
        let mut waits = [[0; LANES]; MAX_VCES];
        let mut added_waits = [[0; LANES]; MAX_VCES];
        for (lane, (arriving, _)) in lanes.iter_mut().enumerate() {
            if arriving.reaching.is_empty() {
                arriving.reaching = vec![[0; _]; MAX_WALK];
            }
            let upward = rules.upward(arriving.counterflow);
            let lane_waits = upward.waits(&arriving.heading);
            let lane_added = upward.waits(&[per_door[lane]; _]);
            for vce in 0..MAX_VCES {
                let down = NEVER_KEY & arriving.down[vce] as TimeKey;
                waits[vce][lane] = lane_waits[vce] | down | vce as TimeKey;
                added_waits[vce][lane] = lane_added[vce];
            }
        }

        let now = lanes.each_ref().map(|(arriving, _)| arriving.now);
        let mut heading = lanes.each_ref().map(|(arriving, _)| arriving.heading);
        let reaching = lanes.each_mut().map(|(arriving, _)| {
            arriving
                .reaching
                .first_chunk_mut::<MAX_WALK>()
                .expect("it was just made this long")
        });
        let mut first_door = None;
        for walks in &self.walks {
            let mut soonest = [TimeKey::MAX; LANES];
            for vce in 0..rules.vces.min(MAX_VCES) {
                for lane in 0..LANES {
                    soonest[lane] = soonest[lane].min(walks[vce][lane].max(waits[vce][lane]));
                }
            }
            for lane in 0..LANES {
                let vce = key_index(soonest[lane]);
                let reached = (now[lane] + key_seconds(walks[vce][lane])) % MAX_WALK;
                waits[vce][lane] += added_waits[vce][lane];
                heading[lane][vce] += per_door[lane];
                reaching[lane][reached][vce] += per_door[lane];
            }
            first_door.get_or_insert((walks, soonest));
        }

        for (lane, (arriving, alighting)) in lanes.into_iter().enumerate() {
            arriving.heading = heading[lane];
            // Whatever doesn't divide evenly over the doors goes with the first.
            if let Some((walks, soonest)) = first_door {
                let vce = key_index(soonest[lane]);
                arriving.walk_to(vce, walks[vce][lane], alighting % doors);
            }
            arriving.walking += alighting;
            arriving.on_platform += alighting;
        }
    }
}

impl Arriving {
    /// `pax` start walking to `vce`.
    fn walk_to(&mut self, vce: usize, walk: TimeKey, pax: Pax) {
        self.reaching[(self.now + key_seconds(walk)) % MAX_WALK][vce] += pax;
        self.heading[vce] += pax;
    }
}
