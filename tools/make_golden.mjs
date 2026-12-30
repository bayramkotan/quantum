/**
 * Writes tests/golden.json from the JavaScript solver. The Python and Rust ports
 * are tested against this file, so all three editions agree to ~1e-9.
 *   node tools/make_golden.mjs
 */
import { writeFileSync } from 'node:fs'
import { PRESETS, eigenstate, fixedEnergy, problemFromConfig, searchFrom, spectrum } from '../js/qwell.js'

const TOL = 1e-10
const PROBES = [0, 1, 500, 1000, 2500, 5000, 7500, 9999, 10000, 10100]

const cases = [
  { name: 'empty', config: { ...PRESETS.empty } },
  { name: 'default', config: { ...PRESETS.default } },
  { name: 'doubleWell', config: { ...PRESETS.doubleWell } },
  { name: 'kronig', config: { ...PRESETS.kronig } },
  { name: 'finiteWellHeavy', config: { ...PRESETS.finiteWell, massExponent: 2 } },
  { name: 'shifted', config: { ...PRESETS.barrier, Lo: -5, Ls: 7, blocks: [{ v: 1.5, x0: 0, xs: 1.2 }] } },
]

const pick = (st) => ({
  n: st.n,
  E: st.E,
  nodes: st.nodes,
  obs: st.obs,
  psi: Object.fromEntries(PROBES.map((i) => [i, st.psi[i]])),
  ...(st.residual !== undefined ? { residual: st.residual } : {}),
})

const out = { tol: TOL, probes: PROBES, cases: [] }
for (const c of cases) {
  const p = problemFromConfig(c.config)
  const physics = { Lo: p.Lo, Ls: p.Ls, massExponent: c.config.massExponent, periodic: c.config.periodic, blocks: p.blocks }
  out.cases.push({
    name: c.name,
    config: physics,
    levels: spectrum(p, 8, TOL).map((l) => l.E),
    state3: pick(eigenstate(p, 3, TOL)),
    searchUp: pick(searchFrom(p, c.config.E, 'increase', TOL)),
    fixed: pick(fixedEnergy(p, c.config.E, 1e-5)),
  })
}
writeFileSync(new URL('../tests/golden.json', import.meta.url), JSON.stringify(out, null, 1) + '\n')
console.log(`tests/golden.json: ${out.cases.length} cases`)
