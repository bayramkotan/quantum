import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { eigenstate, fixedEnergy, makeProblem, searchFrom, spectrum } from '../js/qwell.js'
import { PRESETS } from '../src/presets.js'
import { buildConfig, main, parseArgs } from '../js/commands.js'

const golden = JSON.parse(readFileSync(new URL('./golden.json', import.meta.url), 'utf8'))
const problemOf = (c) => makeProblem({ Lo: c.Lo, Ls: c.Ls, blocks: c.blocks, massExponent: c.massExponent, periodic: c.periodic })

describe('golden data (shared with the Python and Rust editions)', () => {
  for (const c of golden.cases) {
    it(`${c.name}: levels, state 3, search and fixed shot`, () => {
      const p = problemOf(c.config)
      spectrum(p, 8, golden.tol).forEach((l, i) => expect(l.E).toBeCloseTo(c.levels[i], 12))
      const s3 = eigenstate(p, 3, golden.tol)
      expect(s3.E).toBeCloseTo(c.state3.E, 12)
      for (const [i, v] of Object.entries(c.state3.psi)) expect(s3.psi[i]).toBeCloseTo(v, 9)
      const E = PRESETS[c.name] ? PRESETS[c.name].E : null
      if (E !== null) {
        expect(searchFrom(p, E, 'increase', golden.tol).E).toBeCloseTo(c.searchUp.E, 12)
        expect(fixedEnergy(p, E, 1e-5).residual).toBeCloseTo(c.fixed.residual, 9)
      }
    })
  }
})

describe('command line', () => {
  it('parses blocks and options', () => {
    const a = parseArgs(['search', '-E', '4', '--block', '2:8:15', '--block', '5:5:8', '--json'])
    expect(a.command).toBe('search')
    expect(a.blocks).toHaveLength(2)
    expect(buildConfig(a).E).toBe(4)
  })

  it('rejects bad input with exit code 2', () => {
    const err = console.error
    console.error = () => {}
    expect(main(['--block', '1:2'])).toBe(2)
    expect(main(['levels', '--lo', '5', '--ls', '1'])).toBe(2)
    expect(main(['nonsense'])).toBe(2)
    console.error = err
  })

  it('prints levels as JSON', () => {
    const lines = []
    const log = console.log
    console.log = (s) => lines.push(s)
    expect(main(['levels', '--preset', 'empty', '--count', '3', '--json'])).toBe(0)
    console.log = log
    const out = JSON.parse(lines.join('\n'))
    expect(out.levels.map((l) => l.n)).toEqual([1, 2, 3])
  })
})
