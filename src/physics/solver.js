/**
 * Quantum — one-dimensional time-independent Schrödinger solver.
 *
 *   -1/(2m) ψ''(x) + V(x) ψ(x) = E ψ(x)        (ħ = 1, m = 10^massExponent)
 *
 * The particle lives in an infinite well [Lo, Ls] (ψ(Lo) = ψ(Ls) = 0) and may
 * see any number of potential blocks inside it: flat (V) or linear ramps (V to
 * V2), plus point-like delta spikes of strength S. The grid follows the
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
    if (xx >= b.x0 && xx < b.xs) return b.v2 === undefined ? b.v : b.v + ((b.v2 - b.v) * (xx - b.x0)) / (b.xs - b.x0)
  }
  return 0
}

/** Cleans blocks: finite numbers, xs > x0, heights taken as absolute values; a ramp keeps v2. */
export function cleanBlocks(blocks = []) {
  return blocks
    .filter((b) => Number.isFinite(b.v) && Number.isFinite(b.x0) && Number.isFinite(b.xs) && b.xs > b.x0)
    .map((b) => (Number.isFinite(b.v2) ? { v: Math.abs(b.v), x0: b.x0, xs: b.xs, v2: Math.abs(b.v2) } : { v: Math.abs(b.v), x0: b.x0, xs: b.xs }))
}

/** Cleans delta spikes: finite strength and position, strength taken as an absolute value. */
export function cleanDeltas(deltas = []) {
  return deltas.filter((d) => Number.isFinite(d.s) && Number.isFinite(d.x)).map((d) => ({ s: Math.abs(d.s), x: d.x }))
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
export function makeProblem({ Lo, Ls, blocks = [], deltas = [], massExponent = 0, periodic = false }) {
  if (!(Ls > Lo)) throw new Error('Ls must be greater than Lo')
  const N = GRID_STEPS
  const total = N + EXTRA_STEPS
  const dx = (Ls - Lo) / N
  const mass = Math.pow(10, massExponent)
  const clean = cleanBlocks(blocks)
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
  // A delta spike S·δ(x − X) sits on the nearest grid point as S/dx, which gives
  // the jump ψ'(X+) − ψ'(X−) = 2 m S ψ(X) to first order in dx. It is left out of
  // vMin and vMax, so pictures keep their scale.
  const spikes = cleanDeltas(deltas)
  for (const d of spikes) {
    const i = Math.floor((d.x - Lo) / dx + 0.5)
    if (i > 0 && i < N) V[i] += d.s / dx
  }
  return { Lo, Ls, L: Ls - Lo, N, total, dx, mass, V, vMin, vMax, blocks: clean, deltas: spikes, period }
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

/**
 * Scattering without the walls: the blocks and spikes on [Lo, Ls] with V = 0 on
 * both sides. A wave comes in from the left; T and R are the transmitted and
 * reflected fractions (T + R = 1). The plane waves use the Numerov dispersion
 * relation, so the flux balance holds to rounding.
 */
export function transmission(problem, E) {
  const { N, dx, mass, V } = problem
  if (!(E > 0)) return { E, T: 0, R: 1 }
  const h2 = (dx * dx) / 12
  const f0 = 1 + h2 * 2 * mass * E
  const c = (12 - 10 * f0) / f0 / 2
  if (!(c > -1)) return { E, T: NaN, R: NaN }
  const q = Math.acos(Math.min(1, c))
  const f = (j) => 1 + h2 * 2 * mass * (E - (j < 0 || j > N ? 0 : V[j]))
  // ψ_j = e^{i q j} for j ≥ N + 1, integrated down to j = −2
  let aRe = Math.cos(q * (N + 2))
  let aIm = Math.sin(q * (N + 2))
  let bRe = Math.cos(q * (N + 1))
  let bIm = Math.sin(q * (N + 1))
  let logScale = 0
  let fA = f(N + 2)
  let fB = f(N + 1)
  for (let j = N + 1; j > -2; j--) {
    const fC = f(j - 1)
    const k = 12 - 10 * fB
    const cRe = (k * bRe - fA * aRe) / fC
    const cIm = (k * bIm - fA * aIm) / fC
    aRe = bRe
    aIm = bIm
    bRe = cRe
    bIm = cIm
    fA = fB
    fB = fC
    const m = Math.max(Math.abs(bRe), Math.abs(bIm))
    if (m > RESCALE_LIMIT) {
      aRe *= RESCALE_FACTOR
      aIm *= RESCALE_FACTOR
      bRe *= RESCALE_FACTOR
      bIm *= RESCALE_FACTOR
      logScale += Math.log(RESCALE_LIMIT)
    }
  }
  // now a = ψ_{−1}, b = ψ_{−2}; ψ_j = A e^{iqj} + B e^{−iqj} there
  const mul = (r1, i1, r2, i2) => [r1 * r2 - i1 * i2, r1 * i2 + i1 * r2]
  const [u1r, u1i] = mul(aRe, aIm, Math.cos(-q), Math.sin(-q)) // ψ_{−1}·e^{−iq}
  const [u2r, u2i] = mul(bRe, bIm, Math.cos(-2 * q), Math.sin(-2 * q)) // ψ_{−2}·e^{−2iq}
  // ψ_{−1}e^{−iq} = A e^{−2iq} + B ;  ψ_{−2}e^{−2iq} = A e^{−4iq} + B
  const [dr, di] = [Math.cos(-2 * q) - Math.cos(-4 * q), Math.sin(-2 * q) - Math.sin(-4 * q)]
  const nr = u1r - u2r
  const ni = u1i - u2i
  const den = dr * dr + di * di
  const Ar = (nr * dr + ni * di) / den
  const Ai = (ni * dr - nr * di) / den
  const [e2r, e2i] = mul(Ar, Ai, Math.cos(-2 * q), Math.sin(-2 * q))
  const Br = u1r - e2r
  const Bi = u1i - e2i
  const A2 = Ar * Ar + Ai * Ai
  const T = Math.exp(-Math.log(A2) - 2 * logScale)
  const R = (Br * Br + Bi * Bi) / A2
  return { E, T, R }
}

/** T(E) and R(E) on `count` evenly spaced energies from `from` to `to`. */
export function scatterSweep(problem, from, to, count) {
  const out = []
  for (let k = 0; k < count; k++) out.push(transmission(problem, count === 1 ? from : from + ((to - from) * k) / (count - 1)))
  return out
}

/**
 * Gaussian wave packet g(x) = exp(−(x − x0)² / (4σ²)) · e^{i k0 x} written in the
 * first `count` eigenstates. Returns the states and complex coefficients
 * (normalised over the states kept) and how much of the packet they hold.
 */
export function packetCoefficients(problem, x0, sigma, k0, count, tol) {
  const { N, dx, Lo } = problem
  const top = Math.min(count, maxResolvableLevel(problem))
  const gRe = new Float64Array(N + 1)
  const gIm = new Float64Array(N + 1)
  let gNorm = 0
  for (let i = 0; i <= N; i++) {
    const x = Lo + i * dx
    const a = Math.exp(-((x - x0) * (x - x0)) / (4 * sigma * sigma))
    gRe[i] = a * Math.cos(k0 * x)
    gIm[i] = a * Math.sin(k0 * x)
    const w = i === 0 || i === N ? 0.5 : 1
    gNorm += w * (gRe[i] * gRe[i] + gIm[i] * gIm[i]) * dx
  }
  const states = []
  const cRe = []
  const cIm = []
  let kept = 0
  for (let n = 1; n <= top; n++) {
    const st = eigenstate(problem, n, tol)
    let sr = 0
    let si = 0
    for (let i = 0; i <= N; i++) {
      const w = (i === 0 || i === N ? 0.5 : 1) * dx
      sr += w * st.psi[i] * gRe[i]
      si += w * st.psi[i] * gIm[i]
    }
    states.push(st)
    cRe.push(sr)
    cIm.push(si)
    kept += sr * sr + si * si
  }
  const scale = kept > 0 ? 1 / Math.sqrt(kept) : 0
  return { states, cRe: cRe.map((v) => v * scale), cIm: cIm.map((v) => v * scale), captured: gNorm > 0 ? kept / gNorm : 0 }
}
