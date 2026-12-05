import { describe, expect, it } from 'vitest'
import {
  analyticLevel,
  countBelow,
  eigenstate,
  fixedEnergy,
  makeProblem,
  searchFrom,
  spectrum,
} from '../src/physics/solver.js'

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
