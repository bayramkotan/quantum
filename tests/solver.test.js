import { describe, expect, it } from 'vitest'
import {
  analyticLevel,
  countBelow,
  eigenstate,
  eigenvalue,
  fixedEnergy,
  makeProblem,
  packetCoefficients,
  potentialAt,
  searchFrom,
  spectrum,
  transmission,
} from '../src/physics/solver.js'
import { PRESETS } from '../src/presets.js'

describe('empty infinite well', () => {
  const p = makeProblem({ Lo: 0, Ls: 20 })

  it('matches E_n = n²π²/(2mL²) for the first ten levels', () => {
    for (let n = 1; n <= 10; n++) {
      const { E } = eigenstate(p, n, 1e-12)
      const exact = analyticLevel(p, n)
      expect(Math.abs(E - exact) / exact).toBeLessThan(1e-6)
    }
  })

  it('returns normalised states with n − 1 interior nodes', () => {
    const s = eigenstate(p, 4, 1e-10)
    let integral = 0
    let nodes = 0
    for (let i = 0; i <= p.N; i++) {
      integral += (i === 0 || i === p.N ? 0.5 : 1) * s.psi[i] ** 2 * p.dx
      if (i > 1 && i < p.N - 1 && s.psi[i] * s.psi[i - 1] < 0) nodes++
    }
    expect(integral).toBeCloseTo(1, 6)
    expect(nodes).toBe(3)
    expect(s.obs.meanX).toBeCloseTo(10, 4)
  })

  it('scales with mass as 1/m', () => {
    const heavy = makeProblem({ Lo: 0, Ls: 20, massExponent: 2 })
    const ratio = eigenstate(p, 1, 1e-12).E / eigenstate(heavy, 1, 1e-12).E
    expect(ratio).toBeCloseTo(100, 4)
  })
})

describe('search direction (Fonksiyonu Bul)', () => {
  const p = makeProblem({ Lo: 0, Ls: 20 })
  const E3 = analyticLevel(p, 3)

  it('increase finds the next level above E', () => {
    expect(searchFrom(p, E3 * 0.99, 'increase', 1e-10).n).toBe(3)
  })

  it('decrease finds the closest level below E', () => {
    expect(searchFrom(p, E3 * 1.01, 'decrease', 1e-10).n).toBe(3)
  })

  it('decrease below the ground state reports it', () => {
    expect(searchFrom(p, analyticLevel(p, 1) * 0.5, 'decrease', 1e-10).error).toBe('noLevelBelow')
  })
})

describe('potential blocks', () => {
  const blocks = [
    { v: 2, x0: 8, xs: 15 },
    { v: 5, x0: 5, xs: 8 },
  ]
  const p = makeProblem({ Lo: 0, Ls: 20, blocks })

  it('negative heights are taken as their absolute value', () => {
    const q = makeProblem({ Lo: 0, Ls: 20, blocks: blocks.map((b) => ({ ...b, v: -b.v })) })
    expect(eigenstate(q, 2, 1e-10).E).toBeCloseTo(eigenstate(p, 2, 1e-10).E, 9)
  })

  it('levels are strictly increasing and counted consistently', () => {
    const levels = spectrum(p, 12, 1e-10)
    for (let i = 1; i < levels.length; i++) expect(levels[i].E).toBeGreaterThan(levels[i - 1].E)
    for (const { n, E } of levels) {
      expect(countBelow(p, E * (1 - 1e-6))).toBe(n - 1)
      expect(countBelow(p, E * (1 + 1e-6))).toBe(n)
    }
  })

  it('a state below the barrier has weight inside it (tunnelling)', () => {
    const s = searchFrom(p, 4, 'increase', 1e-10)
    expect(s.E).toBeLessThan(5)
    expect(s.obs.forbidden).toBeGreaterThan(0)
  })

  it('a finite square well binds a level below the well edges', () => {
    const well = makeProblem({
      Lo: 0,
      Ls: 20,
      blocks: [
        { v: 3, x0: 0, xs: 8 },
        { v: 3, x0: 12, xs: 20 },
      ],
    })
    expect(eigenstate(well, 1, 1e-10).E).toBeLessThan(3)
  })
})

describe('fixed-energy shot', () => {
  it('reports a non-zero boundary residual off resonance', () => {
    const p = makeProblem({ Lo: 0, Ls: 20 })
    const between = 0.5 * (analyticLevel(p, 2) + analyticLevel(p, 3))
    expect(Math.abs(fixedEnergy(p, between, 1e-5).residual)).toBeGreaterThan(0.5)
  })
})

describe('periodic potential', () => {
  it('repeats the pattern across the well', () => {
    const p = makeProblem({ Lo: 0, Ls: 20, blocks: [{ v: 4, x0: 0, xs: 1 }, { v: 0, x0: 1, xs: 4 }], periodic: true })
    expect(p.period).toBe(4)
    expect(p.V[Math.round(8.5 / p.dx)]).toBe(4)
    expect(p.V[Math.round(9.5 / p.dx)]).toBe(0)
  })
})

// ───────────── v0.0.5: ramps, delta spikes, scattering, packets ─────────────

describe('scattering without walls', () => {
  it('matches the rectangular-barrier formula', () => {
    const p = makeProblem({ Lo: 0, Ls: 20, blocks: [{ v: 1.5, x0: 9, xs: 11 }] })
    const V0 = 1.5
    for (const E of [0.5, 1, 2, 4]) {
      const exact =
        E < V0
          ? 1 / (1 + (V0 * V0 * Math.sinh(Math.sqrt(2 * (V0 - E)) * 2) ** 2) / (4 * E * (V0 - E)))
          : 1 / (1 + (V0 * V0 * Math.sin(Math.sqrt(2 * (E - V0)) * 2) ** 2) / (4 * E * (E - V0)))
      const r = transmission(p, E)
      expect(Math.abs(r.T - exact) / exact).toBeLessThan(2e-5)
      expect(Math.abs(r.T + r.R - 1)).toBeLessThan(1e-10)
    }
  })
  it('matches the delta-barrier formula T = 1 / (1 + m S² / 2E)', () => {
    const p = makeProblem({ Lo: 0, Ls: 20, deltas: [{ s: 1, x: 10 }] })
    for (const E of [0.5, 1, 3]) expect(Math.abs(transmission(p, E).T - 1 / (1 + 1 / (2 * E)))).toBeLessThan(1e-3)
  })
  it('lets everything through an empty region', () => {
    const p = makeProblem({ Lo: 0, Ls: 20, blocks: [] })
    expect(transmission(p, 2).T).toBeCloseTo(1, 10)
  })
})

describe('delta spikes and ramps in the well', () => {
  it('gives the delta-well ground state, tan(kL/2) = -k/(mS)', () => {
    const p = makeProblem({ Lo: 0, Ls: 20, deltas: [{ s: 1, x: 10 }] })
    expect(Math.abs(eigenvalue(p, 1, 1e-12) - 0.04097733443914405) / 0.0409773344).toBeLessThan(1e-4)
    // odd states do not feel a spike at the node
    expect(eigenvalue(p, 2, 1e-12)).toBeCloseTo((4 * Math.PI * Math.PI) / (2 * 400), 7)
  })
  it('samples a ramp linearly', () => {
    expect(potentialAt(5, [{ v: 0, x0: 0, xs: 20, v2: 2 }], 0, 0)).toBeCloseTo(0.5, 12)
  })
})

describe('Gaussian wave packet', () => {
  it('is almost fully held by 60 levels of the empty well', () => {
    const p = makeProblem({ Lo: 0, Ls: 20, blocks: [] })
    const r = packetCoefficients(p, 10, 1, 1, 60, 1e-9)
    expect(r.captured).toBeGreaterThan(0.9999)
    const s = r.cRe.reduce((a, c, k) => a + c * c + r.cIm[k] * r.cIm[k], 0)
    expect(s).toBeCloseTo(1, 12)
  })
})

// Independent check: a finite-difference Hamiltonian, diagonalised by Sturm
// bisection on its tridiagonal matrix, must give the same levels as Numerov.
function fdLevels(problem, count) {
  const { N, dx, mass, V } = problem
  const n = N - 1
  const off = -1 / (2 * mass * dx * dx)
  const diag = new Float64Array(n)
  for (let i = 0; i < n; i++) diag[i] = 1 / (mass * dx * dx) + V[i + 1]
  const below = (x) => {
    let c = 0
    let q = diag[0] - x
    if (q < 0) c++
    for (let i = 1; i < n; i++) {
      q = diag[i] - x - (off * off) / (q === 0 ? 1e-300 : q)
      if (q < 0) c++
    }
    return c
  }
  const out = []
  for (let k = 1; k <= count; k++) {
    let lo = problem.vMin
    let hi = problem.vMin + 1
    while (below(hi) < k) hi *= 2
    for (let it = 0; it < 80; it++) {
      const mid = 0.5 * (lo + hi)
      if (below(mid) >= k) hi = mid
      else lo = mid
    }
    out.push(0.5 * (lo + hi))
  }
  return out
}

describe('finite-difference cross-check', () => {
  for (const name of ['default', 'harmonic', 'doubleWell', 'ramp']) {
    it(`agrees with Numerov for the ${name} preset`, () => {
      const c = PRESETS[name]
      const p = makeProblem({ Lo: c.Lo, Ls: c.Ls, blocks: c.blocks, deltas: c.deltas, periodic: c.periodic })
      const fd = fdLevels(p, 6)
      fd.forEach((E, k) => expect(Math.abs(E - eigenvalue(p, k + 1, 1e-12)) / E).toBeLessThan(1e-5))
    })
  }
})
