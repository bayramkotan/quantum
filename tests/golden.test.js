import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { eigenstate, fixedEnergy, makeProblem, searchFrom, spectrum } from '../js/qwell.js'
import { PRESETS } from '../src/presets.js'
import { buildConfig, completionScript, execute, parseArgs } from '../js/commands.js'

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
    expect(execute(['--block', '1:2']).code).toBe(2)
    expect(execute(['levels', '--lo', '5', '--ls', '1']).code).toBe(2)
    expect(execute(['nonsense']).code).toBe(2)
    expect(execute(['bands']).code).toBe(1)
  })

  it('prints levels as JSON', () => {
    const r = execute(['levels', '--preset', 'empty', '--count', '3', '--json'])
    expect(r.code).toBe(0)
    expect(JSON.parse(r.lines.join('\n')).levels.map((l) => l.n)).toEqual([1, 2, 3])
  })

  it('has every command of the help list', () => {
    for (const cmd of ['plot', 'potential', 'table', 'bands', 'tunnel', 'analytic', 'evolve', 'export', 'config', 'share', 'presets', 'completion', 'info']) {
      expect(execute(['help', cmd]).code).toBe(0)
    }
    expect(execute(['-v']).lines).toEqual(execute(['version']).lines)
  })

  it('draws a plot of the requested size', () => {
    const r = execute(['plot', '1', '--preset', 'empty', '--width', '40', '--height', '9'])
    const rows = r.lines.filter((l) => l.startsWith('|'))
    expect(rows).toHaveLength(9)
    expect(rows.every((l) => l.length === 42)).toBe(true)
  })

  it('finds eight-level bands in the Kronig–Penney example', () => {
    const out = JSON.parse(execute(['bands', '--preset', 'kronig', '--json']).lines.join('\n'))
    expect(out.cells).toBe(8)
    expect(out.bands[0].to).toBe(8)
    expect(out.bands[0].gap).toBeGreaterThan(out.bands[0].width)
  })

  it('evolves a double-well superposition from one side to the other', () => {
    const out = JSON.parse(execute(['evolve', '1,2', '--preset', 'doubleWell', '--frames', '2', '--json']).lines.join('\n'))
    expect(out.frames[0].left).toBeGreaterThan(0.99)
    expect(out.frames[1].left).toBeLessThan(0.01)
  })

  it('share links decode back to the settings', () => {
    const url = execute(['share', '--preset', 'kronig']).lines[0]
    const cfg = JSON.parse(Buffer.from(url.split('#s=')[1], 'base64').toString('utf8'))
    expect(cfg.periodic).toBe(true)
    expect(cfg.blocks).toHaveLength(2)
  })

  it('writes completion scripts for four shells', () => {
    for (const sh of ['bash', 'zsh', 'fish', 'powershell']) expect(completionScript(sh)).toContain('qw')
    expect(completionScript('tcsh')).toBeNull()
  })
})
