//! The search for where trains should stop.

use crate::rules::PAX;
use crate::rules::Pax;
use crate::rules::Rules;
use crate::simulate::simulate;

/// How good one stopping position is.
struct Score {
    /// The longest and total dwells (s).
    longest: i64,
    total: i64,
    /// The most passengers on the platform or aboard its trains at once.
    occupants: Pax,
}

fn score(rules: &Rules, train_east_end: f64) -> Score {
    let result = simulate(rules, train_east_end, false);
    let dwells = result.dwells.iter().map(|dwell| dwell.unwrap_or(i64::MAX));
    Score {
        longest: dwells.clone().max().unwrap_or(0),
        total: dwells.fold(0, i64::saturating_add),
        occupants: (result.max_occupants * f64::from(PAX)) as Pax,
    }
}

/// The stopping position with the fewest occupants at once,
/// of the positions where the longest dwell is within `stopping_dwell_tolerance`
/// of the shortest it can be, counting occupants within `stopping_occupants_tolerance` as tied,
/// and if tied, where the longest and then the total dwell are shortest,
/// and then the easternmost.
pub fn best_stopping_position(rules: &Rules) -> f64 {
    let scenario = &rules.scenario;
    let occupants_tolerance =
        (scenario.stopping_occupants_tolerance * f64::from(PAX)).round() as Pax;
    let mut scores: Vec<(f64, Score)> = scenario
        .stopping_positions()
        .into_iter()
        .map(|position| (position, score(rules, position)))
        .collect();
    let shortest = scores.iter().map(|(_, score)| score.longest).min();
    let longest_allowed = shortest
        .expect("a position")
        .saturating_add(scenario.stopping_dwell_tolerance);
    scores.retain(|(_, score)| score.longest <= longest_allowed);
    let fewest = scores.iter().map(|(_, score)| score.occupants).min();
    let most_allowed = fewest.expect("a position") + occupants_tolerance;
    scores.retain(|(_, score)| score.occupants <= most_allowed);
    let best = scores
        .iter()
        .min_by_key(|(_, score)| (score.longest, score.total));
    best.expect("a position").0
}
