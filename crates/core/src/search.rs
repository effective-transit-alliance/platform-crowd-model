//! The search for where trains should stop.

use std::array;

use crate::arriving::Arriving;
use crate::arriving::Doors;
use crate::layout::Layout;
use crate::rules::PAX;
use crate::rules::Pax;
use crate::rules::Rules;
use crate::score::Score;
use crate::score::Scorer;

/// How many stopping positions to simulate side by side.
/// More only helps until their waits don't fit in SIMD registers.
const LANES: usize = 8;

/// One stopping position's exact score, or the best it could be.
#[derive(Clone, Copy)]
enum Candidate {
    Scored(Score),
    Bounded(Score),
}

/// Finds the best of a scenario's stopping positions
/// without fully simulating those that can't be.
struct Search<'a> {
    rules: &'a Rules,
    candidates: Vec<Candidate>,
}

/// Where to stop the trains, by the scores found so far.
struct Best {
    index: usize,
    score: Score,
    /// The shortest longest dwell, and how long the longest can be.
    longest_allowed: i64,
    /// The fewest occupants of any position whose dwells are short enough,
    /// and how long its longest dwell is.
    fewest_occupants: Pax,
    fewest_occupants_longest: i64,
}

impl Search<'_> {
    /// The best scored so far:
    /// with the fewest occupants at once,
    /// of the positions where the longest dwell is within `stopping_dwell_tolerance`
    /// of the shortest it can be, counting occupants within `stopping_occupants_tolerance` as tied,
    /// and if tied, where the longest and then the total dwell are shortest,
    /// and then the easternmost.
    fn best(&self) -> Option<Best> {
        let scored = || {
            let candidates = self.candidates.iter().enumerate();
            candidates.filter_map(|(index, candidate)| match candidate {
                Candidate::Scored(score) => Some((index, *score)),
                Candidate::Bounded(_) => None,
            })
        };
        let shortest = scored().map(|(_, score)| score.longest).min()?;
        let longest_allowed = shortest.saturating_add(self.dwell_tolerance());
        let allowed = || scored().filter(|(_, score)| score.longest <= longest_allowed);
        let (fewest_occupants, fewest_occupants_longest) = allowed()
            .map(|(_, score)| (score.occupants, score.longest))
            .min()?;
        let (index, score) = allowed()
            .filter(|(_, score)| score.occupants <= fewest_occupants + self.occupants_tolerance())
            .min_by_key(|(_, score)| (score.longest, score.total))?;
        Some(Best {
            index,
            score,
            longest_allowed,
            fewest_occupants,
            fewest_occupants_longest,
        })
    }

    fn dwell_tolerance(&self) -> i64 {
        self.rules.scenario.stopping_dwell_tolerance
    }

    fn occupants_tolerance(&self) -> Pax {
        (self.rules.scenario.stopping_occupants_tolerance * f64::from(PAX)).round() as Pax
    }

    /// Whether a position scoring no better than `bound` could change which is `best`.
    fn could_change(&self, best: &Best, index: usize, bound: &Score) -> bool {
        // Its longest dwell could be so short that the best's is too long.
        let longest_allowed = bound.longest.saturating_add(self.dwell_tolerance());
        if best.score.longest.max(best.fewest_occupants_longest) > longest_allowed {
            return true;
        }
        // Or it could have fewer occupants, or be tied with shorter dwells.
        let key = |index: usize, score: &Score| (score.longest, score.total, index);
        bound.longest <= best.longest_allowed
            && (bound.occupants < best.fewest_occupants
                || bound.occupants <= best.fewest_occupants + self.occupants_tolerance()
                    && key(index, bound) < key(best.index, &best.score))
    }

    /// The most promising positions left that could be better than `best`, most promising last.
    fn remaining(&self, best: Option<&Best>) -> Vec<usize> {
        let mut remaining: Vec<(Pax, i64, i64, usize)> = self
            .candidates
            .iter()
            .enumerate()
            .filter_map(|(index, candidate)| match candidate {
                Candidate::Bounded(bound)
                    if best.is_none_or(|best| self.could_change(best, index, bound)) =>
                {
                    Some((bound.occupants, bound.longest, bound.total, index))
                }
                _ => None,
            })
            .collect();
        remaining.sort_unstable_by(|a, b| b.cmp(a));
        remaining
            .into_iter()
            .map(|(_, _, _, index)| index)
            .collect()
    }
}

/// Steps between checks of whether a position being simulated could still be the best.
const STEPS_PER_CHECK: usize = 8;

/// Score every position in `remaining`, most promising last, `LANES` at a time side by side,
/// pausing any that turn out not to be able to be the best.
/// Those can still be resumed, since a later one's shorter dwells can rule out the best so far.
fn score_remaining(
    search: &mut Search<'_>,
    scorers: &mut [Option<Scorer<'_>>],
    mut best: Option<Best>,
    mut remaining: Vec<usize>,
) {
    let rules = search.rules;
    let mut doors = Doors::<LANES>::new(rules);
    let mut idle: [Arriving; LANES] = array::from_fn(|_| Arriving::new());
    // Which position each lane is simulating, taken from `scorers`.
    let mut lanes: [Option<(usize, Scorer)>; LANES] = array::from_fn(|_| None);
    let mut step = 0;
    loop {
        for (lane, scoring) in lanes.iter_mut().enumerate() {
            while scoring.is_none()
                && let Some(index) = remaining.pop()
            {
                let Candidate::Bounded(bound) = &search.candidates[index] else {
                    continue;
                };
                if best
                    .as_ref()
                    .is_none_or(|best| search.could_change(best, index, bound))
                {
                    let scorer = scorers[index].take().expect("it's not in another lane");
                    doors.set_layout(lane, scorer.layout);
                    *scoring = Some((index, scorer));
                }
            }
        }
        if lanes.iter().all(Option::is_none) {
            return;
        }

        let mut choosing = idle.each_mut().map(|idle| (idle, 0));
        for (scoring, choosing) in lanes.iter_mut().zip(&mut choosing) {
            if let Some((_, scorer)) = scoring {
                *choosing = (&mut scorer.arriving, scorer.alighting);
            }
        }
        doors.choose_vces(rules, choosing);

        step += 1;
        for lane in &mut lanes {
            let Some((index, scorer)) = lane else {
                continue;
            };
            let index = *index;
            if let Some(score) = scorer.advance() {
                search.candidates[index] = Candidate::Scored(score);
                best = search.best();
                *lane = None;
            } else if step % STEPS_PER_CHECK == 0
                && let Some(best) = &best
            {
                let bound = scorer.bound();
                if !search.could_change(best, index, &bound) {
                    search.candidates[index] = Candidate::Bounded(bound);
                    scorers[index] = lane.take().map(|(_, scorer)| scorer);
                }
            }
        }
    }
}

/// The best stopping position of all of them, per `Search::best`.
pub fn best_stopping_position(rules: &Rules) -> f64 {
    let positions = rules.scenario.stopping_positions();
    let layouts: Vec<Layout> = positions
        .iter()
        .map(|&position| Layout::new(rules, position))
        .collect();
    let mut scorers: Vec<Option<Scorer>> = layouts
        .iter()
        .map(|layout| Some(Scorer::new(rules, layout)))
        .collect();
    // Simulate each until its first passengers alight, which is cheap,
    // and often already says how long its trains dwell.
    let candidates = scorers
        .iter_mut()
        .flatten()
        .map(|scorer| match scorer.advance() {
            Some(score) => Candidate::Scored(score),
            None => Candidate::Bounded(scorer.bound()),
        })
        .collect();
    let mut search = Search { rules, candidates };
    loop {
        let best = search.best();
        let remaining = search.remaining(best.as_ref());
        if remaining.is_empty() {
            return positions[best.expect("a position").index];
        }
        score_remaining(&mut search, &mut scorers, best, remaining);
    }
}
