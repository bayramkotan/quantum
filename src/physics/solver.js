/**
 * Quantum — one-dimensional time-independent Schrödinger solver.
 *
 *   -1/(2m) ψ''(x) + V(x) ψ(x) = E ψ(x)        (ħ = 1, m = 10^massExponent)
 *
 * The particle lives in an infinite well [Lo, Ls] (ψ(Lo) = ψ(Ls) = 0) and may
 * see any number of rectangular potential blocks inside it. The grid follows the
 * original 2009 VB6 program: 10 000 steps across the well and 200 extra points
 * past Ls (the "10000–10199" values of the old phi viewer).
 *
 * Integration uses the Numerov scheme. Eigenvalues are found with the
 * Sturm node-counting theorem: the number of sign changes of ψ(x; E) on
 * (Lo, Ls] equals the number of eigenvalues below E, so E_n can be bracketed and
 * bisected without ever missing or skipping a level.
 */

export const GRID_STEPS = 10000
export const EXTRA_STEPS = 200

const RESCALE_LIMIT = 1e150
const RESCALE_FACTOR = 1e-150

/** Precision setting (1, 2, 3) → initial slope exponent and bisection tolerance. */
export const PRECISION = {
  1: { phi1Exp: 4, tol: 1e-6 },
  2: { phi1Exp: 5, tol: 1e-9 },
  3: { phi1Exp: 6, tol: 1e-12 },
}

/** Value of the potential at x, following the VB6 rule: the first block that contains x wins. */
export function potentialAt(x, blocks, Lo, period) {
  let xx = x
  if (period > 0) {
    xx = Lo + ((((x - Lo) % period) + period) % period)
  }
  for (const b of blocks) {
    if (xx >= b.x0 && xx < b.xs) return b.v
  }
  return 0
}

/** Length of one repeat of a periodic potential: from Lo to the right edge of the last block. */
export function periodOf(blocks, Lo) {
  if (!blocks.length) return 0
  const right = Math.max(...blocks.map((b) => b.xs))
  return right - Lo
}

/**
 * Prepares everything that does not depend on the energy: the grid, the sampled
 * potential and the step size. Every shoot at a new energy reuses this.
 */
export function makeProblem({ Lo, Ls, blocks = [], massExponent = 0, periodic = false }) {
  if (!(Ls > Lo)) throw new Error('Ls must be greater than Lo')
  const N = GRID_STEPS
  const total = N + EXTRA_STEPS
  const dx = (Ls - Lo) / N
  const mass = Math.pow(10, massExponent)
  const clean = blocks
    .filter((b) => Number.isFinite(b.v) && Number.isFinite(b.x0) && Number.isFinite(b.xs) && b.xs > b.x0)
    .map((b) => ({ v: Math.abs(b.v), x0: b.x0, xs: b.xs }))
  const period = periodic ? periodOf(clean, Lo) : 0
  const V = new Float64Array(total + 1)
  let vMin = Infinity
  let vMax = -Infinity
  for (let i = 0; i <= total; i++) {
    const v = potentialAt(Lo + i * dx, clean, Lo, period)
    V[i] = v
    if (i <= N) {
      if (v < vMin) vMin = v
      if (v > vMax) vMax = v
    }
  }
  return { Lo, Ls, L: Ls - Lo, N, total, dx, mass, V, vMin, vMax, blocks: clean, period }
}

/**
 * Integrates ψ from Lo with ψ(Lo) = 0 and ψ(Lo + dx) = phi1 at energy E.
 * Returns the raw (unnormalised) wavefunction and the node count on (Lo, Ls].
 */
export function shoot(problem, E, phi1 = 1e-5) {
  const { total, N, dx, mass, V } = problem
  const psi = new Float64Array(total + 1)
  const h2 = (dx * dx) / 12
  const f = (i) => 1 + h2 * 2 * mass * (E - V[i])
  psi[0] = 0
  psi[1] = phi1
  let fPrev = f(0)
  let fCur = f(1)
  let nodes = 0
  for (let i = 1; i < total; i++) {
    const fNext = f(i + 1)
    psi[i + 1] = ((12 - 10 * fCur) * psi[i] - fPrev * psi[i - 1]) / fNext
    if (Math.abs(psi[i + 1]) > RESCALE_LIMIT) {
      for (let k = 0; k <= i + 1; k++) psi[k] *= RESCALE_FACTOR
    }
    if (i + 1 <= N && psi[i + 1] * psi[i] < 0) nodes++
    fPrev = fCur
    fCur = fNext
  }
  return { psi, nodes, end: psi[N] }
}

/** Number of eigenvalues strictly below E. */
export function countBelow(problem, E) {
  return shoot(problem, E).nodes
}

/** Scales ψ so that ∫|ψ|² dx = 1 over the well (trapezoid rule). Works in place. */
export function normalise(problem, psi) {
  const { N, dx } = problem
  let s = 0
  for (let i = 0; i <= N; i++) {
    const w = i === 0 || i === N ? 0.5 : 1
    s += w * psi[i] * psi[i]
  }
  const norm = Math.sqrt(s * dx)
  if (norm > 0) for (let i = 0; i < psi.length; i++) psi[i] /= norm
  return psi
}

/** Rough lower estimate of the level spacing, used to start the upper bracket. */
function firstLevelGuess(problem) {
  return (Math.PI * Math.PI) / (2 * problem.mass * problem.L * problem.L)
}

/** Highest level the grid can still resolve (about 12 points per half-wavelength). */
export function maxResolvableLevel(problem) {
  return Math.max(1, Math.floor(problem.N / 12))
}

/** Finds the n-th eigenvalue (n = 1, 2, …) to the requested relative tolerance. */
export function eigenvalue(problem, n, tol = 1e-9) {
  let lo = problem.vMin
  let step = Math.max(firstLevelGuess(problem) * n * n, 1e-300)
  let hi = problem.vMin + step
  let guard = 0
  while (countBelow(problem, hi) < n) {
    lo = hi
    step *= 2
    hi = problem.vMin + step
    if (++guard > 400) throw new Error('eigenvalue bracket not found')
  }
  for (let it = 0; it < 200; it++) {
    const mid = 0.5 * (lo + hi)
    if (countBelow(problem, mid) >= n) hi = mid
    else lo = mid
    if (hi - lo <= tol * Math.max(Math.abs(hi), firstLevelGuess(problem))) break
  }
  return 0.5 * (lo + hi)
}

/** Expectation values and region probabilities of a normalised state. */
export function observables(problem, psi, E) {
  const { N, dx, V, Lo } = problem
  let px = 0
  let px2 = 0
  let pv = 0
  let forbidden = 0
  let max = -Infinity
  let min = Infinity
  for (let i = 0; i <= N; i++) {
    const w = (i === 0 || i === N ? 0.5 : 1) * dx
    const p = psi[i] * psi[i]
    const x = Lo + i * dx
    px += w * p * x
    px2 += w * p * x * x
    pv += w * p * V[i]
    if (V[i] > E) forbidden += w * p
    if (psi[i] > max) max = psi[i]
    if (psi[i] < min) min = psi[i]
  }
  return {
    meanX: px,
    deltaX: Math.sqrt(Math.max(0, px2 - px * px)),
    meanV: pv,
    meanT: E - pv,
    forbidden,
    max,
    min,
  }
}

/** Analytic levels of the empty infinite well, E_n = n²π² / (2 m L²). */
export function analyticLevel(problem, n) {
  return (n * n * Math.PI * Math.PI) / (2 * problem.mass * problem.L * problem.L)
}

/** Full eigenstate n: energy, normalised ψ, node count and observables. */
export function eigenstate(problem, n, tol) {
  const E = eigenvalue(problem, n, tol)
  const { psi } = shoot(problem, E)
  normalise(problem, psi)
  psi[problem.N] = 0 // the boundary value is zero by construction; clear the rounding residue
  return { n, E, psi, nodes: n - 1, obs: observables(problem, psi, E) }
}

/**
 * "Fonksiyonu Bul": starting from the user's energy, find the next eigenstate
 * above it (increase) or the closest one below it (decrease), as the VB6
 * program did by stepping E — but exactly, with no missed levels.
 */
export function searchFrom(problem, E, direction, tol) {
  const below = countBelow(problem, E)
  const n = direction === 'decrease' ? below : below + 1
  if (n < 1) return { error: 'noLevelBelow' }
  if (n > maxResolvableLevel(problem)) return { error: 'beyondResolution', n }
  return eigenstate(problem, n, tol)
}

/** Fixed-energy shot (VB6 "Değişen: Phi(1)"): ψ at the given E, which is generally not an eigenstate. */
export function fixedEnergy(problem, E, phi1) {
  const { psi, nodes, end } = shoot(problem, E, phi1)
  let peak = 0
  for (let i = 0; i <= problem.N; i++) peak = Math.max(peak, Math.abs(psi[i]))
  const residual = peak > 0 ? end / peak : 0
  normalise(problem, psi)
  return { n: null, E, psi, nodes, residual, obs: observables(problem, psi, E) }
}

/** The first `count` levels (energies only), always including `mustInclude`. */
export function spectrum(problem, count, tol, mustInclude = 0) {
  const top = Math.min(Math.max(count, mustInclude), maxResolvableLevel(problem), 60)
  const levels = []
  for (let n = 1; n <= top; n++) levels.push({ n, E: eigenvalue(problem, n, tol) })
  return levels
}
