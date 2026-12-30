//! qwell — one-dimensional time-independent Schrödinger solver (Rust edition).
//!
//! ```text
//! -1/(2m) ψ''(x) + V(x) ψ(x) = E ψ(x)        (ħ = 1, m = 10^mass_exponent)
//! ```
//!
//! A line-by-line port of `src/physics/solver.js` (the web app and the npm package),
//! tested against `tests/golden.json` so that every edition gives the same numbers.
//!
//! The particle is confined by infinite walls at `lo` and `ls` and may see rectangular
//! potential blocks. The grid has 10 000 steps across the well plus 200 points past
//! `ls`. Integration is Numerov; eigenvalues come from Sturm node counting and
//! bisection, so no level is ever skipped.
//!
//! ```
//! use qwell::{Block, Problem, search_from, Search};
//! let p = Problem::new(0.0, 20.0, &[Block::new(5.0, 5.0, 8.0)], 0.0, false).unwrap();
//! if let Search::Found(s) = search_from(&p, 4.0, qwell::Direction::Increase, 1e-9) {
//!     assert!(s.energy < 5.0);
//! }
//! ```

use std::f64::consts::PI;

pub mod cli;
pub mod fmt;

pub const GRID_STEPS: usize = 10_000;
pub const EXTRA_STEPS: usize = 200;
const RESCALE_LIMIT: f64 = 1e150;
const RESCALE_FACTOR: f64 = 1e-150;

/// Precision setting (1, 2, 3) → (initial slope exponent, bisection tolerance).
pub fn precision(level: u8) -> Option<(i32, f64)> {
    match level {
        1 => Some((4, 1e-6)),
        2 => Some((5, 1e-9)),
        3 => Some((6, 1e-12)),
        _ => None,
    }
}

/// A rectangular potential block of height `v` on [x0, xs).
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Block {
    pub v: f64,
    pub x0: f64,
    pub xs: f64,
}

impl Block {
    pub fn new(v: f64, x0: f64, xs: f64) -> Self {
        Block { v, x0, xs }
    }
}

/// Grid, sampled potential and step size — everything that does not depend on E.
#[derive(Clone, Debug)]
pub struct Problem {
    pub lo: f64,
    pub ls: f64,
    pub l: f64,
    pub n: usize,
    pub total: usize,
    pub dx: f64,
    pub mass: f64,
    pub v: Vec<f64>,
    pub v_min: f64,
    pub v_max: f64,
    pub blocks: Vec<Block>,
    pub period: f64,
}

#[derive(Clone, Copy, Debug, Default)]
pub struct Observables {
    pub mean_x: f64,
    pub delta_x: f64,
    pub mean_v: f64,
    pub mean_t: f64,
    pub forbidden: f64,
    pub max: f64,
    pub min: f64,
}

#[derive(Clone, Debug)]
pub struct State {
    /// Level number, `None` for a fixed-energy shot.
    pub n: Option<usize>,
    pub energy: f64,
    pub psi: Vec<f64>,
    pub nodes: usize,
    pub obs: Observables,
    /// ψ(Ls) / max|ψ| for a fixed-energy shot.
    pub residual: Option<f64>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Direction {
    Increase,
    Decrease,
}

#[derive(Clone, Debug)]
pub enum Search {
    Found(State),
    NoLevelBelow,
    BeyondResolution(usize),
}

/// Value of V at x; the first block containing x wins (the VB6 rule).
pub fn potential_at(x: f64, blocks: &[Block], lo: f64, period: f64) -> f64 {
    let mut xx = x;
    if period > 0.0 {
        xx = lo + ((x - lo) % period + period) % period;
    }
    for b in blocks {
        if xx >= b.x0 && xx < b.xs {
            return b.v;
        }
    }
    0.0
}

/// Length of one repeat: from `lo` to the right edge of the last block.
pub fn period_of(blocks: &[Block], lo: f64) -> f64 {
    if blocks.is_empty() {
        return 0.0;
    }
    blocks.iter().map(|b| b.xs).fold(f64::NEG_INFINITY, f64::max) - lo
}

impl Problem {
    pub fn new(lo: f64, ls: f64, blocks: &[Block], mass_exponent: f64, periodic: bool) -> Result<Self, String> {
        if !(ls > lo) {
            return Err("Ls must be greater than Lo".into());
        }
        let n = GRID_STEPS;
        let total = n + EXTRA_STEPS;
        let dx = (ls - lo) / n as f64;
        let mass = 10f64.powf(mass_exponent);
        let clean: Vec<Block> = blocks
            .iter()
            .filter(|b| b.v.is_finite() && b.x0.is_finite() && b.xs.is_finite() && b.xs > b.x0)
            .map(|b| Block::new(b.v.abs(), b.x0, b.xs))
            .collect();
        let period = if periodic { period_of(&clean, lo) } else { 0.0 };
        let mut v = vec![0.0; total + 1];
        let mut v_min = f64::INFINITY;
        let mut v_max = f64::NEG_INFINITY;
        for (i, slot) in v.iter_mut().enumerate() {
            let val = potential_at(lo + i as f64 * dx, &clean, lo, period);
            *slot = val;
            if i <= n {
                v_min = v_min.min(val);
                v_max = v_max.max(val);
            }
        }
        Ok(Problem { lo, ls, l: ls - lo, n, total, dx, mass, v, v_min, v_max, blocks: clean, period })
    }

    pub fn is_empty_well(&self) -> bool {
        self.blocks.iter().all(|b| b.v == 0.0)
    }

    fn first_level_guess(&self) -> f64 {
        (PI * PI) / (2.0 * self.mass * self.l * self.l)
    }
}

/// Numerov from Lo with ψ(Lo) = 0, ψ(Lo+dx) = phi1. Returns (ψ, nodes on (Lo, Ls], ψ(Ls)).
pub fn shoot(p: &Problem, e: f64, phi1: f64) -> (Vec<f64>, usize, f64) {
    let total = p.total;
    let h2 = (p.dx * p.dx) / 12.0;
    let f = |i: usize| 1.0 + h2 * 2.0 * p.mass * (e - p.v[i]);
    let mut psi = vec![0.0; total + 1];
    psi[1] = phi1;
    let mut f_prev = f(0);
    let mut f_cur = f(1);
    let mut nodes = 0;
    for i in 1..total {
        let f_next = f(i + 1);
        psi[i + 1] = ((12.0 - 10.0 * f_cur) * psi[i] - f_prev * psi[i - 1]) / f_next;
        if psi[i + 1].abs() > RESCALE_LIMIT {
            for s in psi.iter_mut().take(i + 2) {
                *s *= RESCALE_FACTOR;
            }
        }
        if i + 1 <= p.n && psi[i + 1] * psi[i] < 0.0 {
            nodes += 1;
        }
        f_prev = f_cur;
        f_cur = f_next;
    }
    let end = psi[p.n];
    (psi, nodes, end)
}

/// Number of eigenvalues strictly below `e`.
pub fn count_below(p: &Problem, e: f64) -> usize {
    shoot(p, e, 1e-5).1
}

/// Scale ψ so that ∫|ψ|² dx = 1 over the well (trapezoid rule).
pub fn normalise(p: &Problem, psi: &mut [f64]) {
    let mut s = 0.0;
    for i in 0..=p.n {
        let w = if i == 0 || i == p.n { 0.5 } else { 1.0 };
        s += w * psi[i] * psi[i];
    }
    let norm = (s * p.dx).sqrt();
    if norm > 0.0 {
        for x in psi.iter_mut() {
            *x /= norm;
        }
    }
}

/// Highest level the grid still resolves (about 12 points per half-wavelength).
pub fn max_resolvable_level(p: &Problem) -> usize {
    (p.n / 12).max(1)
}

/// The n-th eigenvalue (n = 1, 2, …) to relative tolerance `tol`.
pub fn eigenvalue(p: &Problem, n: usize, tol: f64) -> f64 {
    let mut lo = p.v_min;
    let mut step = (p.first_level_guess() * (n * n) as f64).max(1e-300);
    let mut hi = p.v_min + step;
    let mut guard = 0;
    while count_below(p, hi) < n {
        lo = hi;
        step *= 2.0;
        hi = p.v_min + step;
        guard += 1;
        assert!(guard <= 400, "eigenvalue bracket not found");
    }
    let floor = p.first_level_guess();
    for _ in 0..200 {
        let mid = 0.5 * (lo + hi);
        if count_below(p, mid) >= n {
            hi = mid;
        } else {
            lo = mid;
        }
        if hi - lo <= tol * hi.abs().max(floor) {
            break;
        }
    }
    0.5 * (lo + hi)
}

pub fn observables(p: &Problem, psi: &[f64], e: f64) -> Observables {
    let (mut px, mut px2, mut pv, mut forbidden) = (0.0, 0.0, 0.0, 0.0);
    let (mut max, mut min) = (f64::NEG_INFINITY, f64::INFINITY);
    for i in 0..=p.n {
        let w = (if i == 0 || i == p.n { 0.5 } else { 1.0 }) * p.dx;
        let prob = psi[i] * psi[i];
        let x = p.lo + i as f64 * p.dx;
        px += w * prob * x;
        px2 += w * prob * x * x;
        pv += w * prob * p.v[i];
        if p.v[i] > e {
            forbidden += w * prob;
        }
        max = max.max(psi[i]);
        min = min.min(psi[i]);
    }
    Observables {
        mean_x: px,
        delta_x: (px2 - px * px).max(0.0).sqrt(),
        mean_v: pv,
        mean_t: e - pv,
        forbidden,
        max,
        min,
    }
}

/// Empty infinite well: E_n = n²π² / (2 m L²).
pub fn analytic_level(p: &Problem, n: usize) -> f64 {
    ((n * n) as f64 * PI * PI) / (2.0 * p.mass * p.l * p.l)
}

pub fn eigenstate(p: &Problem, n: usize, tol: f64) -> State {
    let e = eigenvalue(p, n, tol);
    let (mut psi, _, _) = shoot(p, e, 1e-5);
    normalise(p, &mut psi);
    psi[p.n] = 0.0;
    let obs = observables(p, &psi, e);
    State { n: Some(n), energy: e, psi, nodes: n - 1, obs, residual: None }
}

/// "Find the function": next level above E (increase) or closest at/below it (decrease).
pub fn search_from(p: &Problem, e: f64, direction: Direction, tol: f64) -> Search {
    let below = count_below(p, e);
    let n = match direction {
        Direction::Decrease => below,
        Direction::Increase => below + 1,
    };
    if n < 1 {
        return Search::NoLevelBelow;
    }
    if n > max_resolvable_level(p) {
        return Search::BeyondResolution(n);
    }
    Search::Found(eigenstate(p, n, tol))
}

/// Shot at a fixed energy (VB6 "Değişen: Phi(1)").
pub fn fixed_energy(p: &Problem, e: f64, phi1: f64) -> State {
    let (mut psi, nodes, end) = shoot(p, e, phi1);
    let peak = psi.iter().take(p.n + 1).fold(0.0f64, |a, x| a.max(x.abs()));
    let residual = if peak > 0.0 { end / peak } else { 0.0 };
    normalise(p, &mut psi);
    let obs = observables(p, &psi, e);
    State { n: None, energy: e, psi, nodes, obs, residual: Some(residual) }
}

/// The first `count` levels as (n, E), always including `must_include`.
pub fn spectrum(p: &Problem, count: usize, tol: f64, must_include: usize) -> Vec<(usize, f64)> {
    let top = count.max(must_include).min(max_resolvable_level(p)).min(60);
    (1..=top).map(|n| (n, eigenvalue(p, n, tol))).collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::Value;

    fn golden() -> Value {
        serde_json::from_str(include_str!("../tests/golden.json")).unwrap()
    }

    fn problem_of(case: &Value) -> Problem {
        let c = &case["config"];
        let blocks: Vec<Block> = c["blocks"]
            .as_array()
            .unwrap()
            .iter()
            .map(|b| Block::new(b["v"].as_f64().unwrap(), b["x0"].as_f64().unwrap(), b["xs"].as_f64().unwrap()))
            .collect();
        Problem::new(
            c["Lo"].as_f64().unwrap(),
            c["Ls"].as_f64().unwrap(),
            &blocks,
            c["massExponent"].as_f64().unwrap(),
            c["periodic"].as_bool().unwrap(),
        )
        .unwrap()
    }

    fn close(a: f64, b: f64, rel: f64, abs: f64) -> bool {
        (a - b).abs() <= abs.max(rel * a.abs().max(b.abs()))
    }

    fn check_state(st: &State, r: &Value) {
        assert_eq!(st.n.map(|n| n as u64), r["n"].as_u64());
        assert_eq!(st.nodes as u64, r["nodes"].as_u64().unwrap());
        assert!(close(st.energy, r["E"].as_f64().unwrap(), 1e-8, 1e-12));
        let o = &r["obs"];
        let peak = o["max"].as_f64().unwrap().abs().max(o["min"].as_f64().unwrap().abs());
        let pairs = [
            (st.obs.mean_x, "meanX"),
            (st.obs.delta_x, "deltaX"),
            (st.obs.mean_v, "meanV"),
            (st.obs.mean_t, "meanT"),
            (st.obs.forbidden, "forbidden"),
            (st.obs.max, "max"),
            (st.obs.min, "min"),
        ];
        for (v, k) in pairs {
            assert!(close(v, o[k].as_f64().unwrap(), 1e-6, 1e-9 * peak.max(1.0)), "{k}");
        }
        for (i, v) in r["psi"].as_object().unwrap() {
            let i: usize = i.parse().unwrap();
            let v = v.as_f64().unwrap();
            let tol = if i <= 10_000 { 1e-6 * peak } else { 1e-4 * peak.max(v.abs()) };
            assert!((st.psi[i] - v).abs() <= tol, "psi[{i}] {} vs {v}", st.psi[i]);
        }
        if let Some(res) = r.get("residual").and_then(|x| x.as_f64()) {
            assert!(close(st.residual.unwrap(), res, 1e-6, 1e-9));
        }
    }

    #[test]
    fn levels_match_golden() {
        let g = golden();
        let tol = g["tol"].as_f64().unwrap();
        for case in g["cases"].as_array().unwrap() {
            let levels = spectrum(&problem_of(case), 8, tol, 0);
            for ((_, e), r) in levels.iter().zip(case["levels"].as_array().unwrap()) {
                assert!(close(*e, r.as_f64().unwrap(), 1e-8, 1e-12), "{}", case["name"]);
            }
        }
    }

    #[test]
    fn states_match_golden() {
        let g = golden();
        let tol = g["tol"].as_f64().unwrap();
        for case in g["cases"].as_array().unwrap() {
            let p = problem_of(case);
            check_state(&eigenstate(&p, 3, tol), &case["state3"]);
        }
    }

    #[test]
    fn search_and_fixed_match_golden() {
        let g = golden();
        let tol = g["tol"].as_f64().unwrap();
        for (name, e) in [("default", 4.0), ("doubleWell", 0.2), ("empty", 0.1)] {
            let case = g["cases"].as_array().unwrap().iter().find(|c| c["name"] == name).unwrap();
            let p = problem_of(case);
            match search_from(&p, e, Direction::Increase, tol) {
                Search::Found(s) => check_state(&s, &case["searchUp"]),
                other => panic!("{other:?}"),
            }
            check_state(&fixed_energy(&p, e, 1e-5), &case["fixed"]);
        }
    }

    #[test]
    fn analytic_levels() {
        let p = Problem::new(0.0, 20.0, &[], 0.0, false).unwrap();
        for n in [1, 2, 5, 10] {
            let e = eigenstate(&p, n, 1e-12).energy;
            assert!((e - analytic_level(&p, n)).abs() / analytic_level(&p, n) < 1e-6);
        }
    }

    #[test]
    fn decrease_below_ground_state() {
        let p = Problem::new(0.0, 20.0, &[], 0.0, false).unwrap();
        assert!(matches!(
            search_from(&p, analytic_level(&p, 1) * 0.5, Direction::Decrease, 1e-9),
            Search::NoLevelBelow
        ));
    }
}
