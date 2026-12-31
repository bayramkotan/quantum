"""
qwell — one-dimensional time-independent Schrödinger solver (Python edition).

    -1/(2m) ψ''(x) + V(x) ψ(x) = E ψ(x)        (ħ = 1, m = 10**mass_exponent)

A line-by-line port of ``src/physics/solver.js`` (the web app and the npm package),
checked against ``tests/golden.json`` so that all editions give the same numbers.

The particle is confined by infinite walls at Lo and Ls (ψ(Lo) = ψ(Ls) = 0) and may
see potential blocks (flat, or linear ramps from v to v2) and delta spikes. The grid has 10 000 steps across the well plus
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
    """A potential block on [x0, xs): flat at ``v``, or a ramp from ``v`` to ``v2``."""

    v: float
    x0: float
    xs: float
    v2: Optional[float] = None

    def as_dict(self) -> dict:
        d = {"v": self.v, "x0": self.x0, "xs": self.xs}
        if self.v2 is not None:
            d["v2"] = self.v2
        return d


@dataclass(frozen=True)
class Delta:
    """A delta spike ``s``·δ(x − ``x``)."""

    s: float
    x: float

    def as_dict(self) -> dict:
        return {"s": self.s, "x": self.x}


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
    deltas: list = field(default_factory=list)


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
        v2 = b.get("v2")
        return Block(float(b["v"]), float(b["x0"]), float(b["xs"]), None if v2 is None else float(v2))
    if len(b) == 4:
        v, x0, xs, v2 = b
        return Block(float(v), float(x0), float(xs), float(v2))
    v, x0, xs = b
    return Block(float(v), float(x0), float(xs))


def _as_delta(d) -> Delta:
    if isinstance(d, Delta):
        return d
    if isinstance(d, dict):
        return Delta(float(d["s"]), float(d["x"]))
    s, x = d
    return Delta(float(s), float(x))


def potential_at(x: float, blocks: Iterable[Block], Lo: float, period: float) -> float:
    """Value of V at x; the first block containing x wins (the VB6 rule)."""
    xx = x
    if period > 0:
        xx = Lo + math.fmod(math.fmod(x - Lo, period) + period, period)
    for b in blocks:
        if b.x0 <= xx < b.xs:
            if b.v2 is None:
                return b.v
            return b.v + ((b.v2 - b.v) * (xx - b.x0)) / (b.xs - b.x0)
    return 0.0


def period_of(blocks: list, Lo: float) -> float:
    """Length of one repeat: from Lo to the right edge of the last block."""
    if not blocks:
        return 0.0
    return max(b.xs for b in blocks) - Lo


def make_problem(Lo: float, Ls: float, blocks=(), mass_exponent: float = 0, periodic: bool = False, deltas=()) -> Problem:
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
            ramp = b.v2 is not None and math.isfinite(b.v2)
            clean.append(Block(abs(b.v), b.x0, b.xs, abs(b.v2) if ramp else None))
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
    # A delta spike S·δ(x − X) sits on the nearest grid point as S/dx (left out of v_min/v_max).
    spikes = []
    for raw in deltas:
        d = _as_delta(raw)
        if math.isfinite(d.s) and math.isfinite(d.x):
            spikes.append(Delta(abs(d.s), d.x))
    for d in spikes:
        i = int(math.floor((d.x - Lo) / dx + 0.5))
        if 0 < i < N:
            V[i] += d.s / dx
    return Problem(Lo, Ls, Ls - Lo, N, total, dx, mass, V, v_min, v_max, clean, period, spikes)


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
    return all(b.v == 0 and not b.v2 for b in problem.blocks) and not problem.deltas


def transmission(problem: Problem, E: float) -> dict:
    """Scattering with the walls taken away (V = 0 outside [Lo, Ls]); T + R = 1."""
    N, dx, mass, V = problem.N, problem.dx, problem.mass, problem.V
    if not (E > 0):
        return {"E": E, "T": 0.0, "R": 1.0}
    h2 = (dx * dx) / 12
    f0 = 1 + h2 * 2 * mass * E
    c = (12 - 10 * f0) / f0 / 2
    if not (c > -1):
        return {"E": E, "T": math.nan, "R": math.nan}
    q = math.acos(min(1.0, c))

    def f(j):
        return 1 + h2 * 2 * mass * (E - (0.0 if j < 0 or j > N else V[j]))

    a_re = math.cos(q * (N + 2))
    a_im = math.sin(q * (N + 2))
    b_re = math.cos(q * (N + 1))
    b_im = math.sin(q * (N + 1))
    log_scale = 0.0
    f_a = f(N + 2)
    f_b = f(N + 1)
    for j in range(N + 1, -2, -1):
        f_c = f(j - 1)
        k = 12 - 10 * f_b
        c_re = (k * b_re - f_a * a_re) / f_c
        c_im = (k * b_im - f_a * a_im) / f_c
        a_re, a_im = b_re, b_im
        b_re, b_im = c_re, c_im
        f_a, f_b = f_b, f_c
        if max(abs(b_re), abs(b_im)) > _RESCALE_LIMIT:
            a_re *= _RESCALE_FACTOR
            a_im *= _RESCALE_FACTOR
            b_re *= _RESCALE_FACTOR
            b_im *= _RESCALE_FACTOR
            log_scale += math.log(_RESCALE_LIMIT)

    def mul(r1, i1, r2, i2):
        return r1 * r2 - i1 * i2, r1 * i2 + i1 * r2

    u1r, u1i = mul(a_re, a_im, math.cos(-q), math.sin(-q))
    u2r, u2i = mul(b_re, b_im, math.cos(-2 * q), math.sin(-2 * q))
    dr, di = math.cos(-2 * q) - math.cos(-4 * q), math.sin(-2 * q) - math.sin(-4 * q)
    nr = u1r - u2r
    ni = u1i - u2i
    den = dr * dr + di * di
    Ar = (nr * dr + ni * di) / den
    Ai = (ni * dr - nr * di) / den
    e2r, e2i = mul(Ar, Ai, math.cos(-2 * q), math.sin(-2 * q))
    Br = u1r - e2r
    Bi = u1i - e2i
    A2 = Ar * Ar + Ai * Ai
    T = math.exp(-math.log(A2) - 2 * log_scale)
    R = (Br * Br + Bi * Bi) / A2
    return {"E": E, "T": T, "R": R}


def scatter_sweep(problem: Problem, e_from: float, e_to: float, count: int) -> list:
    """T(E) and R(E) on ``count`` evenly spaced energies."""
    return [transmission(problem, e_from if count == 1 else e_from + ((e_to - e_from) * k) / (count - 1)) for k in range(count)]


def packet_coefficients(problem: Problem, x0: float, sigma: float, k0: float, count: int, tol: float = 1e-9):
    """Gaussian packet exp(−(x−x0)²/(4σ²))·e^{i k0 x} in the first ``count`` eigenstates.

    Returns (states, c_re, c_im, captured): coefficients normalised over the kept
    states and the fraction of the packet they hold.
    """
    N, dx, Lo = problem.N, problem.dx, problem.Lo
    top = min(count, max_resolvable_level(problem))
    g_re = [0.0] * (N + 1)
    g_im = [0.0] * (N + 1)
    g_norm = 0.0
    for i in range(N + 1):
        x = Lo + i * dx
        a = math.exp(-((x - x0) * (x - x0)) / (4 * sigma * sigma))
        g_re[i] = a * math.cos(k0 * x)
        g_im[i] = a * math.sin(k0 * x)
        w = 0.5 if i == 0 or i == N else 1.0
        g_norm += w * (g_re[i] * g_re[i] + g_im[i] * g_im[i]) * dx
    states, c_re, c_im = [], [], []
    kept = 0.0
    for n in range(1, top + 1):
        st = eigenstate(problem, n, tol)
        sr = si = 0.0
        psi = st.psi
        for i in range(N + 1):
            w = (0.5 if i == 0 or i == N else 1.0) * dx
            sr += w * psi[i] * g_re[i]
            si += w * psi[i] * g_im[i]
        states.append(st)
        c_re.append(sr)
        c_im.append(si)
        kept += sr * sr + si * si
    scale = 1 / math.sqrt(kept) if kept > 0 else 0.0
    return states, [v * scale for v in c_re], [v * scale for v in c_im], (kept / g_norm if g_norm > 0 else 0.0)
