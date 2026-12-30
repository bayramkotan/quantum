"""
qwell — one-dimensional time-independent Schrödinger solver (Python edition).

    -1/(2m) ψ''(x) + V(x) ψ(x) = E ψ(x)        (ħ = 1, m = 10**mass_exponent)

A line-by-line port of ``src/physics/solver.js`` (the web app and the npm package),
checked against ``tests/golden.json`` so that all editions give the same numbers.

The particle is confined by infinite walls at Lo and Ls (ψ(Lo) = ψ(Ls) = 0) and may
see rectangular potential blocks. The grid has 10 000 steps across the well plus
200 points past Ls. Integration is Numerov; eigenvalues come from Sturm node
counting and bisection, so no level is ever skipped.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Iterable, Optional

GRID_STEPS = 10000
EXTRA_STEPS = 200

_RESCALE_LIMIT = 1e150
_RESCALE_FACTOR = 1e-150

#: precision setting (1, 2, 3) -> initial slope exponent and bisection tolerance
PRECISION = {
    1: {"phi1_exp": 4, "tol": 1e-6},
    2: {"phi1_exp": 5, "tol": 1e-9},
    3: {"phi1_exp": 6, "tol": 1e-12},
}


@dataclass(frozen=True)
class Block:
    """A rectangular potential block of height ``v`` on [x0, xs)."""

    v: float
    x0: float
    xs: float


@dataclass
class Problem:
    Lo: float
    Ls: float
    L: float
    N: int
    total: int
    dx: float
    mass: float
    V: list
    v_min: float
    v_max: float
    blocks: list
    period: float


@dataclass
class Observables:
    mean_x: float
    delta_x: float
    mean_v: float
    mean_t: float
    forbidden: float
    max: float
    min: float

    def as_dict(self) -> dict:
        return {
            "meanX": self.mean_x,
            "deltaX": self.delta_x,
            "meanV": self.mean_v,
            "meanT": self.mean_t,
            "forbidden": self.forbidden,
            "max": self.max,
            "min": self.min,
        }


@dataclass
class State:
    n: Optional[int]
    E: float
    psi: list
    nodes: int
    obs: Observables
    residual: Optional[float] = None


@dataclass
class SearchError:
    error: str
    n: Optional[int] = None


def _as_block(b) -> Block:
    if isinstance(b, Block):
        return b
    if isinstance(b, dict):
        return Block(float(b["v"]), float(b["x0"]), float(b["xs"]))
    v, x0, xs = b
    return Block(float(v), float(x0), float(xs))


def potential_at(x: float, blocks: Iterable[Block], Lo: float, period: float) -> float:
    """Value of V at x; the first block containing x wins (the VB6 rule)."""
    xx = x
    if period > 0:
        xx = Lo + math.fmod(math.fmod(x - Lo, period) + period, period)
    for b in blocks:
        if b.x0 <= xx < b.xs:
            return b.v
    return 0.0


def period_of(blocks: list, Lo: float) -> float:
    """Length of one repeat: from Lo to the right edge of the last block."""
    if not blocks:
        return 0.0
    return max(b.xs for b in blocks) - Lo


def make_problem(Lo: float, Ls: float, blocks=(), mass_exponent: float = 0, periodic: bool = False) -> Problem:
    """Grid, sampled potential and step size — everything that does not depend on E."""
    if not (Ls > Lo):
        raise ValueError("Ls must be greater than Lo")
    N = GRID_STEPS
    total = N + EXTRA_STEPS
    dx = (Ls - Lo) / N
    mass = math.pow(10, mass_exponent)
    clean = []
    for raw in blocks:
        b = _as_block(raw)
        if all(math.isfinite(t) for t in (b.v, b.x0, b.xs)) and b.xs > b.x0:
            clean.append(Block(abs(b.v), b.x0, b.xs))
    period = period_of(clean, Lo) if periodic else 0.0
    V = [0.0] * (total + 1)
    v_min = math.inf
    v_max = -math.inf
    for i in range(total + 1):
        v = potential_at(Lo + i * dx, clean, Lo, period)
        V[i] = v
        if i <= N:
            if v < v_min:
                v_min = v
            if v > v_max:
                v_max = v
    return Problem(Lo, Ls, Ls - Lo, N, total, dx, mass, V, v_min, v_max, clean, period)


def shoot(problem: Problem, E: float, phi1: float = 1e-5):
    """Numerov from Lo with ψ(Lo) = 0, ψ(Lo+dx) = phi1. Returns (psi, nodes on (Lo, Ls], psi[N])."""
    total = problem.total
    N = problem.N
    V = problem.V
    h2 = (problem.dx * problem.dx) / 12
    k = h2 * 2 * problem.mass
    psi = [0.0] * (total + 1)
    psi[1] = phi1
    f_prev = 1 + k * (E - V[0])
    f_cur = 1 + k * (E - V[1])
    nodes = 0
    p_prev = 0.0
    p_cur = phi1
    for i in range(1, total):
        f_next = 1 + k * (E - V[i + 1])
        p_next = ((12 - 10 * f_cur) * p_cur - f_prev * p_prev) / f_next
        if abs(p_next) > _RESCALE_LIMIT:
            for j in range(i + 1):
                psi[j] *= _RESCALE_FACTOR
            p_cur *= _RESCALE_FACTOR
            p_next *= _RESCALE_FACTOR
        psi[i + 1] = p_next
        if i + 1 <= N and p_next * p_cur < 0:
            nodes += 1
        f_prev = f_cur
        f_cur = f_next
        p_prev = p_cur
        p_cur = p_next
    return psi, nodes, psi[N]


def count_below(problem: Problem, E: float) -> int:
    """Number of eigenvalues strictly below E."""
    return shoot(problem, E)[1]


def normalise(problem: Problem, psi: list) -> list:
    """Scale ψ so that ∫|ψ|² dx = 1 over the well (trapezoid rule), in place."""
    N = problem.N
    s = 0.0
    for i in range(N + 1):
        w = 0.5 if i == 0 or i == N else 1.0
        s += w * psi[i] * psi[i]
    norm = math.sqrt(s * problem.dx)
    if norm > 0:
        for i in range(len(psi)):
            psi[i] /= norm
    return psi


def _first_level_guess(problem: Problem) -> float:
    return (math.pi * math.pi) / (2 * problem.mass * problem.L * problem.L)


def max_resolvable_level(problem: Problem) -> int:
    """Highest level the grid still resolves (about 12 points per half-wavelength)."""
    return max(1, problem.N // 12)


def eigenvalue(problem: Problem, n: int, tol: float = 1e-9) -> float:
    """The n-th eigenvalue (n = 1, 2, …) to relative tolerance ``tol``."""
    lo = problem.v_min
    step = max(_first_level_guess(problem) * n * n, 1e-300)
    hi = problem.v_min + step
    guard = 0
    while count_below(problem, hi) < n:
        lo = hi
        step *= 2
        hi = problem.v_min + step
        guard += 1
        if guard > 400:
            raise RuntimeError("eigenvalue bracket not found")
    floor = _first_level_guess(problem)
    for _ in range(200):
        mid = 0.5 * (lo + hi)
        if count_below(problem, mid) >= n:
            hi = mid
        else:
            lo = mid
        if hi - lo <= tol * max(abs(hi), floor):
            break
    return 0.5 * (lo + hi)


def observables(problem: Problem, psi: list, E: float) -> Observables:
    N, dx, V, Lo = problem.N, problem.dx, problem.V, problem.Lo
    px = px2 = pv = forbidden = 0.0
    mx = -math.inf
    mn = math.inf
    for i in range(N + 1):
        w = (0.5 if i == 0 or i == N else 1.0) * dx
        p = psi[i] * psi[i]
        x = Lo + i * dx
        px += w * p * x
        px2 += w * p * x * x
        pv += w * p * V[i]
        if V[i] > E:
            forbidden += w * p
        if psi[i] > mx:
            mx = psi[i]
        if psi[i] < mn:
            mn = psi[i]
    return Observables(px, math.sqrt(max(0.0, px2 - px * px)), pv, E - pv, forbidden, mx, mn)


def analytic_level(problem: Problem, n: int) -> float:
    """Empty infinite well: E_n = n²π² / (2 m L²)."""
    return (n * n * math.pi * math.pi) / (2 * problem.mass * problem.L * problem.L)


def eigenstate(problem: Problem, n: int, tol: float = 1e-9) -> State:
    E = eigenvalue(problem, n, tol)
    psi, _, _ = shoot(problem, E)
    normalise(problem, psi)
    psi[problem.N] = 0.0
    return State(n, E, psi, n - 1, observables(problem, psi, E))


def search_from(problem: Problem, E: float, direction: str = "increase", tol: float = 1e-9):
    """"Find the function": next level above E (increase) or closest at/below it (decrease)."""
    below = count_below(problem, E)
    n = below if direction == "decrease" else below + 1
    if n < 1:
        return SearchError("noLevelBelow")
    if n > max_resolvable_level(problem):
        return SearchError("beyondResolution", n)
    return eigenstate(problem, n, tol)


def fixed_energy(problem: Problem, E: float, phi1: float = 1e-5) -> State:
    """Shot at a fixed energy (VB6 "Değişen: Phi(1)"); ``residual`` = ψ(Ls)/max|ψ|."""
    psi, nodes, end = shoot(problem, E, phi1)
    peak = 0.0
    for i in range(problem.N + 1):
        peak = max(peak, abs(psi[i]))
    residual = end / peak if peak > 0 else 0.0
    normalise(problem, psi)
    return State(None, E, psi, nodes, observables(problem, psi, E), residual)


def spectrum(problem: Problem, count: int, tol: float = 1e-9, must_include: int = 0):
    """The first ``count`` levels as (n, E) pairs, always including ``must_include``."""
    top = min(max(count, must_include), max_resolvable_level(problem), 60)
    return [(n, eigenvalue(problem, n, tol)) for n in range(1, top + 1)]


def is_empty_well(problem: Problem) -> bool:
    return all(b.v == 0 for b in problem.blocks)
