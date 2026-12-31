/**
 * Runs the Node, Python and Rust editions of the qwell command line on the same
 * commands and checks that they print the same text (numbers may differ by 1e-8
 * relative, which covers last-digit differences between maths libraries).
 *
 *   node tools/cli_parity.mjs            # uses target/release/qwell and python3
 *   QWELL_RUST=path QWELL_PYTHON=python node tools/cli_parity.mjs
 */
import { spawnSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync, existsSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

const ROOT = new URL('..', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1')
const rust = process.env.QWELL_RUST || join(ROOT, 'target', 'release', process.platform === 'win32' ? 'qwell.exe' : 'qwell')
const python = process.env.QWELL_PYTHON || (process.platform === 'win32' ? 'python' : 'python3')
const work = mkdtempSync(join(tmpdir(), 'qwell-parity-'))

const editions = {
  node: (args) => [process.execPath, [join(ROOT, 'js', 'cli.js'), ...args], {}],
  python: (args) => [python, ['-m', 'qwell', ...args], { PYTHONPATH: join(ROOT, 'src') }],
  rust: (args) => [rust, args, {}],
}

writeFileSync(
  join(work, 'good.json'),
  JSON.stringify({ format: 'quantum-config', E: 1, Lo: 0, Ls: 20, blocks: [{ v: 1.5, x0: 9, xs: 11 }], extra: 1 }),
)
writeFileSync(join(work, 'bad.json'), JSON.stringify({ E: 'x', Lo: 5, Ls: 1, precision: 7, blocks: [{ v: 1, x0: 3, xs: 2 }] }))
writeFileSync(
  join(work, 'spikes.json'),
  JSON.stringify({ format: 'quantum-config', Lo: 0, Ls: 20, blocks: [{ v: -1, x0: 2, xs: 6, v2: -3 }, { v: 1, x0: 7, xs: 8, v2: 'x' }], deltas: [{ s: -2, x: 10 }, { s: 1, x: 30 }, { s: 'q', x: 1 }] }),
)

const cases = [
  ['--version'],
  ['-V'],
  ['version'],
  ['--help'],
  ['help', 'evolve'],
  ['plot', '--help'],
  ['levels'],
  ['levels', '--preset', 'empty', '--count', '5'],
  ['levels', '--preset', 'kronig', '--count', '12', '--json'],
  ['levels', '--mass', '2', '--block', '1:2:6', '--precision', '3', '--count', '4'],
  ['search'],
  ['search', '-E', '1', '--direction', 'decrease', '--preset', 'barrier'],
  ['search', '--preset', 'empty', '-E', '0.001', '--direction', 'decrease'],
  ['search', '-E', '4', '--json'],
  ['state', '3', '--preset', 'doubleWell'],
  ['state', '--level', '2', '--preset', 'empty', '--json'],
  ['fixed', '-E', '0.5'],
  ['plot', '--width', '60', '--height', '15'],
  ['plot', '2', '--preset', 'doubleWell', '--only', 'prob'],
  ['plot', '1', '--preset', 'empty', '--only', 'psi', '--width', '40', '--height', '9'],
  ['potential'],
  ['potential', '--preset', 'kronig', '--width', '50'],
  ['potential', '--preset', 'empty'],
  ['potential', '--preset', 'harmonic', '--json'],
  ['table', '2', '--preset', 'empty', '--step', '1000'],
  ['table', '--range', 'ext', '--step', '40'],
  ['table', '3', '--from', '100', '--to', '130', '--step', '10', '--json'],
  ['bands', '--preset', 'kronig'],
  ['bands', '--preset', 'kronig', '--count', '16', '--json'],
  ['bands'],
  ['tunnel', '--count', '6'],
  ['tunnel', '--preset', 'barrier', '--count', '4', '--json'],
  ['analytic', '--preset', 'empty', '--count', '6'],
  ['analytic', '--count', '3'],
  ['evolve', '1,2', '--preset', 'doubleWell', '--frames', '8'],
  ['evolve', '--levels', '1,2,3', '--preset', 'empty', '--frames', '4', '--json'],
  ['evolve', '2', '--t-end', '10', '--frames', '2'],
  ['export'],
  ['export', '--preset', 'empty', '--count', '4'],
  ['export', '--format', 'json', '--count', '3'],
  ['export', '--what', 'states', '--count', '2', '--step', '2500'],
  ['export', '--what', 'states', '--format', 'json', '--count', '2', '--step', '5000'],
  ['config', 'show'],
  ['config', 'show', '--preset', 'harmonic', '-E', '2'],
  ['config', 'check', join(work, 'good.json')],
  ['config', 'check', join(work, 'bad.json')],
  ['config', 'check', join(work, 'missing.json')],
  ['config'],
  ['share', '--preset', 'kronig'],
  ['share', '--config', join(work, 'good.json'), '--mass', '1'],
  ['presets'],
  ['presets', '--json'],
  ['presets', 'show', 'harmonic'],
  ['presets', 'show', 'nope'],
  ['completion', 'bash'],
  ['completion', 'zsh'],
  ['completion', 'fish'],
  ['completion', 'powershell'],
  ['completion', 'tcsh'],
  ['levels', '--block', '1:2'],
  ['levels', '--lo', '5', '--ls', '1'],
  ['levels', '--direction', 'sideways'],
  ['levels', '--count', '0'],
  ['nonsense'],
  ['plot', '--only', 'both'],
  ['evolve'],
  ['help', 'nope'],
  ['levels', '--frobnicate'],
  ['levels', '--preset', 'ramp', '--count', '5'],
  ['levels', '--preset', 'delta', '--count', '4', '--json'],
  ['potential', '--preset', 'ramp', '--width', '40'],
  ['potential', '--block', '1:2:6', '--block', '0:6:14:2', '--delta', '1.5:16', '--json'],
  ['potential', '--preset', 'delta'],
  ['state', '1', '--preset', 'delta'],
  ['plot', '1', '--delta', '2:10', '--block', '0:0:20:1', '--width', '50', '--height', '11'],
  ['scatter', '--preset', 'barrier'],
  ['scatter', '--preset', 'barrier', '--from', '0.5', '--to', '3', '--count', '6', '--json'],
  ['scatter', '--delta', '1:10', '--block', '0:0:1', '-E', '1', '--count', '5'],
  ['scatter', '--to', '1e6'],
  ['scatter', '--from', '2', '--to', '1'],
  ['evolve', '--packet', '6:1:2', '--frames', '4'],
  ['evolve', '--packet', '10:1.5:0', '--count', '20', '--frames', '2', '--json'],
  ['evolve', '1,2', '--packet', '6:1:2'],
  ['evolve', '--packet', '6:0:2'],
  ['levels', '--block', '1:2:3:4:5'],
  ['levels', '--delta', '1'],
  ['config', 'check', join(work, 'spikes.json')],
  ['config', 'show', '--preset', 'delta'],
  ['presets', 'show', 'ramp'],
  ['share', '--preset', 'delta'],
]

const fileCases = [
  { args: (d) => ['config', 'new', join(d, 'cfg.json'), '--preset', 'step'], file: 'cfg.json' },
  { args: (d) => ['export', '--what', 'states', '--count', '3', '--step', '500', '--out', join(d, 'states.csv')], file: 'states.csv' },
  { args: (d) => ['evolve', '1,2', '--preset', 'doubleWell', '--frames', '3', '--step', '1000', '--out', join(d, 'evo.csv')], file: 'evo.csv' },
  { args: (d) => ['state', '2', '--preset', 'empty', '--csv', join(d, 'grid.csv')], file: 'grid.csv' },
  { args: (d) => ['scatter', '--preset', 'barrier', '--count', '7', '--out', join(d, 'tr.csv')], file: 'tr.csv' },
  { args: (d) => ['evolve', '--packet', '5:1:1', '--count', '10', '--frames', '2', '--step', '2000', '--out', join(d, 'pk.csv')], file: 'pk.csv' },
]

function run(edition, args) {
  const [cmd, argv, env] = editions[edition](args)
  const r = spawnSync(cmd, argv, { encoding: 'utf8', env: { ...process.env, ...env, PYTHONIOENCODING: 'utf-8' } })
  if (r.error) throw r.error
  return { code: r.status, out: r.stdout.replace(/\r\n/g, '\n'), err: r.stderr.replace(/\r\n/g, '\n') }
}

const NUM = /^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i

function same(a, b) {
  if (a === b) return true
  const ta = a.split(/(\s+|,|"|:|\(|\)|%)/)
  const tb = b.split(/(\s+|,|"|:|\(|\)|%)/)
  if (ta.length !== tb.length) return false
  for (let k = 0; k < ta.length; k++) {
    if (ta[k] === tb[k]) continue
    if (!NUM.test(ta[k]) || !NUM.test(tb[k])) return false
    const x = Number(ta[k])
    const y = Number(tb[k])
    if (Math.abs(x - y) > 1e-8 * Math.max(Math.abs(x), Math.abs(y), 1e-300) + 1e-14) return false
  }
  return true
}

function sameText(a, b) {
  const la = a.split('\n')
  const lb = b.split('\n')
  if (la.length !== lb.length) return `line count ${la.length} vs ${lb.length}`
  for (let k = 0; k < la.length; k++) if (!same(la[k], lb[k])) return `line ${k + 1}:\n    ${la[k]}\n    ${lb[k]}`
  return null
}

let failures = 0
const names = Object.keys(editions).filter((e) => e !== 'rust' || existsSync(rust))
if (names.length < 3) console.log(`(rust binary not found at ${rust}; comparing ${names.join(' and ')})`)

for (const args of cases) {
  const results = Object.fromEntries(names.map((e) => [e, run(e, args)]))
  const ref = results.node
  for (const e of names.slice(1)) {
    const r = results[e]
    const problem =
      (r.code !== ref.code && `exit ${ref.code} vs ${r.code}`) || sameText(ref.out, r.out) || sameText(ref.err, r.err)
    if (problem) {
      failures++
      console.log(`✗ ${e} differs: qwell ${args.join(' ')}\n  ${problem}`)
    }
  }
}

for (const fc of fileCases) {
  const contents = {}
  for (const e of names) {
    const d = mkdtempSync(join(work, e + '-'))
    const r = run(e, fc.args(d))
    contents[e] = { code: r.code, out: r.out.replaceAll(d, '<dir>'), file: readFileSync(join(d, fc.file), 'utf8') }
  }
  for (const e of names.slice(1)) {
    const problem =
      (contents[e].code !== contents.node.code && 'exit code') ||
      sameText(contents.node.out, contents[e].out) ||
      sameText(contents.node.file.replace(/"version": "[^"]*"/, ''), contents[e].file.replace(/"version": "[^"]*"/, ''))
    if (problem) {
      failures++
      console.log(`✗ ${e} file differs: qwell ${fc.args('<dir>').join(' ')}\n  ${problem}`)
    }
  }
}

rmSync(work, { recursive: true, force: true })
const total = cases.length + fileCases.length
console.log(failures ? `${failures} difference(s) in ${total} commands` : `all ${total} commands print the same in ${names.join(', ')}`)
process.exit(failures ? 1 : 0)
