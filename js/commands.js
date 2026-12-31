/**
 * qwell command line (Node edition) — the reference implementation.
 * The Python (src/qwell/cli.py) and Rust (rust/cli.rs) editions follow it line by
 * line; tools/cli_parity.mjs runs all three and compares their output.
 */
import { createServer } from 'node:http'
import { existsSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { dirname, extname, join, normalize } from 'node:path'
import { fileURLToPath } from 'node:url'
import { spawn, spawnSync } from 'node:child_process'
import {
  DEFAULT_CONFIG,
  PRECISION,
  PRESETS,
  analyticLevel,
  eigenstate,
  fixedEnergy,
  isEmptyWell,
  maxResolvableLevel,
  packetCoefficients,
  problemFromConfig,
  sanitiseConfig,
  searchFrom,
  scatterSweep,
  spectrum,
  toleranceFor,
  transmission,
} from './qwell.js'

const HERE = dirname(fileURLToPath(import.meta.url))
const PKG = JSON.parse(readFileSync(join(HERE, '..', 'package.json'), 'utf8'))
export const VERSION = PKG.version
const LIVE_URL = 'https://bayramkotan.github.io/quantum/'
const REPO_URL = 'https://github.com/bayramkotan/quantum'
const NPM_NAME = '@bayramkotan/qwell'

// ───────────────────────────── commands and help ─────────────────────────────

export const COMMANDS = [
  ['levels', 'levels', 'the first energy levels', 'qwell levels [--count N]'],
  ['search', 'search', 'eigenstate found from --energy, up or down ("Find the function")', 'qwell search [-E X] [--direction increase|decrease]'],
  ['state', 'state', 'eigenstate number N with all its observables', 'qwell state N [--csv FILE]'],
  ['fixed', 'fixed', 'shoot ψ at a fixed energy and report ψ(Ls) ("Vary: Phi(1)")', 'qwell fixed [-E X] [--csv FILE]'],
  ['plot', 'plot', 'draw ψ and |ψ|² in the terminal', 'qwell plot [N] [--width W] [--height H] [--only psi|prob]'],
  ['potential', 'potential', 'the potential V(x): blocks and profile', 'qwell potential [--width W]'],
  ['table', 'table', 'ψ value table (0–9999 and 10000–10199)', 'qwell table [N] [--range main|ext] [--from I] [--to J] [--step K]'],
  ['bands', 'bands', 'energy bands and gaps of a periodic potential', 'qwell bands [--count N]'],
  ['tunnel', 'tunnel', 'probability in the classically forbidden region, level by level', 'qwell tunnel [--count N]'],
  ['scatter', 'scatter', 'transmission T(E) and reflection R(E) with the walls taken away', 'qwell scatter [--from E1] [--to E2] [--count N] [--out FILE]'],
  ['analytic', 'analytic', 'numerical levels against the empty-well formula', 'qwell analytic [--count N]'],
  ['evolve', 'evolve', 'time evolution of a superposition of levels', 'qwell evolve 1,2[,3…] | --packet X0:SIGMA:K0 [--count M] [--t-end T] [--frames F] [--out FILE] [--step K]'],
  ['export', 'export', 'levels or states as CSV or JSON', 'qwell export [--what levels|states] [--format csv|json] [--count N] [--step K] [--out FILE]'],
  ['config', 'config', 'settings files: new, show, check', 'qwell config new [FILE] | config show | config check FILE'],
  ['share', 'share', 'link that opens these settings in the web app', 'qwell share [--open]'],
  ['presets', 'presets', 'built-in examples; "presets show NAME" prints one', 'qwell presets [show NAME]'],
  ['web', 'web', 'open the interactive app in the browser', 'qwell web'],
  ['gui', 'gui', 'open the desktop app with its menu bar (Python edition; also qwell-gui)', 'qwell gui [FILE.json]'],
  ['update', 'update', 'update qwell to the latest release', 'qwell update [--check]'],
  ['info', 'info', 'version and installation details', 'qwell info'],
  ['completion', 'completion', 'shell completion script: bash, zsh, fish, powershell', 'qwell completion bash|zsh|fish|powershell'],
  ['version', 'version', 'print the version', 'qwell version'],
  ['help', 'help', 'help for a command', 'qwell help [COMMAND]'],
].map(([name, , summary, usage]) => ({ name, summary, usage }))

export const OPTIONS = [
  ['--preset NAME', 'start from a built-in example (see: qwell presets)'],
  ['--config FILE', 'settings saved by the web app (quantum-config.json)'],
  ['-E, --energy X', 'energy E (default 4)'],
  ['--lo X, --ls X', 'walls of the infinite well (default 0 and 20)'],
  ['--mass N', 'mass exponent, m = 10^N (default 0)'],
  ['--block V:X0:XS[:V2]', 'potential block, flat or a ramp from V to V2; repeat for several'],
  ['--delta S:X', 'delta spike of strength S at X; repeat for several'],
  ['--periodic', 'repeat the block pattern across the well'],
  ['--precision 1|2|3', 'bisection tolerance 1e-6, 1e-9, 1e-12 (default 2)'],
  ['--direction D', 'increase | decrease (default increase)'],
  ['--level N', 'level number (same as the N after state, plot, table)'],
  ['--count N', 'number of levels'],
  ['--levels LIST', 'levels for evolve, e.g. 1,2'],
  ['--packet X0:SIGMA:K0', 'evolve: start from a Gaussian wave packet'],
  ['--t-end T', 'evolve: end time (default one slowest beat period)'],
  ['--frames F', 'evolve: number of time steps (default 40)'],
  ['--width W, --height H', 'plot size in characters (default 72 × 21)'],
  ['--only psi|prob', 'plot: draw only ψ or only |ψ|²'],
  ['--range main|ext', 'table: the well (0–9999) or past the wall (10000–10199)'],
  ['--from I, --to J, --step K', 'table / export / evolve: grid indices and stride'],
  ['--from E1, --to E2', 'scatter: energy range'],
  ['--what levels|states', 'export: what to write (default levels)'],
  ['--format csv|json', 'export: file format (default csv)'],
  ['--out FILE', 'write to a file instead of the terminal'],
  ['--csv FILE', 'state, search, fixed: write x, V, ψ, |ψ|² for every grid point'],
  ['--open', 'share: open the link in the browser'],
  ['--check', 'update: only check for a newer release'],
  ['--json', 'machine-readable output'],
  ['-h, --help', 'help'],
  ['-v, --version', 'version'],
]

export const PRESET_NOTES = {
  default: 'step and barrier (the start-up set-up)',
  empty: 'empty infinite well',
  barrier: 'single barrier, tunnelling',
  doubleWell: 'double well, symmetric splitting',
  step: 'potential step',
  finiteWell: 'finite square well',
  harmonic: 'stepped harmonic approximation',
  kronig: 'Kronig–Penney lattice, energy bands',
  ramp: 'linear ramp across the well',
  delta: 'one delta spike in the middle',
}

function mainHelp() {
  const lines = [`qwell ${VERSION} — the one-dimensional Schrödinger equation in an infinite well`, '', 'Usage: qwell <command> [options]      (short name: qw)', '', 'Commands']
  for (const c of COMMANDS) lines.push(`  ${c.name.padEnd(12)}${c.summary}`)
  lines.push('', 'Options')
  for (const [o, d] of OPTIONS) lines.push(`  ${o.padEnd(28)}${d}`)
  lines.push(
    '',
    'Examples',
    '  qwell levels --preset kronig --count 16',
    '  qwell search -E 4 --block 2:8:15 --block 5:5:8',
    '  qwell plot 3 --preset doubleWell',
    '  qwell evolve 1,2 --preset doubleWell',
    '  qwell scatter --preset barrier',
    '  qwell evolve --packet 6:1:2',
    '  qwell help evolve',
  )
  return lines
}

function commandHelp(name) {
  const c = COMMANDS.find((k) => k.name === name)
  if (!c) return null
  return [`qwell ${c.name} — ${c.summary}`, '', `Usage: ${c.usage}`, '', 'Settings options (--preset, --config, -E, --lo, --ls, --mass, --block, --delta, --periodic, --precision) apply to every command that computes.', 'See: qwell --help']
}

// ───────────────────────────── formatting ─────────────────────────────

/** Ten significant digits, trailing zeros dropped: Number(x.toPrecision(10)). */
export const sig = (v) => (Number.isFinite(v) ? Number(v.toPrecision(10)).toString() : String(v))

/** JavaScript-style exponent notation, e.g. 1.23456789e-5 (same in every edition). */
export const expo = (v, d) => v.toExponential(d)

const jsRound = (x) => Math.floor(x + 0.5)

const physics = (c) => ({
  E: c.E,
  Lo: c.Lo,
  Ls: c.Ls,
  massExponent: c.massExponent,
  precision: c.precision,
  direction: c.direction,
  periodic: c.periodic,
  blocks: c.blocks,
  deltas: c.deltas,
})

const pretty = (o) => JSON.stringify(o, null, 2).split('\n')

function tableLines(headers, rows) {
  const widths = headers.map((h, j) => Math.max(h.length, ...rows.map((r) => String(r[j]).length)))
  const fmt = (cells) => '  ' + cells.map((c, j) => String(c).padEnd(widths[j])).join('  ').trimEnd()
  return [fmt(headers), ...rows.map(fmt)]
}

// ───────────────────────────── arguments ─────────────────────────────

class UsageError extends Error {}

const VALUE_FLAGS = {
  '--preset': 'preset',
  '--config': 'config',
  '-E': 'E',
  '--energy': 'E',
  '--lo': 'Lo',
  '--ls': 'Ls',
  '--mass': 'massExponent',
  '--precision': 'precision',
  '--direction': 'direction',
  '--level': 'level',
  '--count': 'count',
  '--csv': 'csv',
  '--levels': 'levels',
  '--t-end': 'tEnd',
  '--frames': 'frames',
  '--width': 'width',
  '--height': 'height',
  '--only': 'only',
  '--range': 'range',
  '--from': 'from',
  '--to': 'to',
  '--step': 'step',
  '--what': 'what',
  '--format': 'format',
  '--out': 'out',
  '--packet': 'packet',
}
const NUMERIC = new Set(['E', 'Lo', 'Ls', 'massExponent', 'precision', 'level', 'count', 'tEnd', 'frames', 'width', 'height', 'from', 'to', 'step'])
const BOOL_FLAGS = { '--json': 'json', '--periodic': 'periodic', '--open': 'open', '--check': 'check', '-h': 'help', '--help': 'help' }
const VERSION_FLAGS = new Set(['-v', '-V', '--version', '--Version'])

function toNumber(v, name) {
  const x = Number(String(v).replace(',', '.'))
  if (String(v).trim() === '' || !Number.isFinite(x)) throw new UsageError(`${name}: not a number: ${v}`)
  return x
}

export function parseArgs(argv) {
  const out = { command: null, positionals: [], blocks: [], deltas: [], flags: {} }
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i]
    if (VERSION_FLAGS.has(a)) out.flags.version = true
    else if (a in BOOL_FLAGS) out.flags[BOOL_FLAGS[a]] = true
    else if (a in VALUE_FLAGS) {
      if (i + 1 >= argv.length) throw new UsageError(`${a} needs a value`)
      const key = VALUE_FLAGS[a]
      out.flags[key] = NUMERIC.has(key) ? toNumber(argv[i + 1], a) : argv[i + 1]
      i++
    } else if (a === '--block') {
      if (i + 1 >= argv.length) throw new UsageError('--block needs a value')
      const parts = argv[i + 1].split(':')
      if (parts.length !== 3 && parts.length !== 4) throw new UsageError(`--block wants V:X0:XS or V:X0:XS:V2, got ${argv[i + 1]}`)
      const [v, x0, xs, v2] = parts.map((p) => toNumber(p, '--block'))
      out.blocks.push(parts.length === 4 ? { v, x0, xs, v2 } : { v, x0, xs })
      i++
    } else if (a === '--delta') {
      if (i + 1 >= argv.length) throw new UsageError('--delta needs a value')
      const parts = argv[i + 1].split(':')
      if (parts.length !== 2) throw new UsageError(`--delta wants S:X, got ${argv[i + 1]}`)
      const [sv, x] = parts.map((p) => toNumber(p, '--delta'))
      out.deltas.push({ s: sv, x })
      i++
    } else if (a.startsWith('-') && !/^-\d/.test(a)) throw new UsageError(`unknown option ${a}`)
    else if (out.command === null) out.command = a
    else out.positionals.push(a)
  }
  return out
}

/** defaults ← preset ← config file ← explicit options */
export function buildConfig(args) {
  let cfg = { ...DEFAULT_CONFIG }
  const f = args.flags
  if (f.preset !== undefined) {
    if (!PRESETS[f.preset]) throw new UsageError(`unknown preset ${f.preset} (see: qwell presets)`)
    cfg = { ...cfg, ...PRESETS[f.preset] }
  }
  if (f.config !== undefined) {
    let raw
    try {
      raw = JSON.parse(readFileSync(f.config, 'utf8'))
    } catch (e) {
      throw new UsageError(`${f.config}: ${e.code === 'ENOENT' ? 'no such file' : 'not valid JSON'}`)
    }
    if (raw.format !== undefined && raw.format !== 'quantum-config') throw new UsageError(`${f.config}: not a quantum-config file`)
    cfg = { ...cfg, ...raw }
  }
  for (const k of ['E', 'Lo', 'Ls', 'massExponent', 'precision', 'direction']) if (f[k] !== undefined) cfg[k] = f[k]
  if (f.periodic) cfg.periodic = true
  if (args.blocks.length) cfg.blocks = args.blocks
  if (args.deltas.length) cfg.deltas = args.deltas
  if (cfg.direction !== 'increase' && cfg.direction !== 'decrease') throw new UsageError('--direction must be increase or decrease')
  if (!PRECISION[cfg.precision]) throw new UsageError('--precision must be 1, 2 or 3')
  const clean = sanitiseConfig(cfg)
  if (!(clean.Ls > clean.Lo)) throw new UsageError('Ls must be greater than Lo')
  return clean
}

function intFlag(f, key, fallback, lo, hi) {
  const v = f[key] === undefined ? fallback : jsRound(f[key])
  if (v < lo || v > hi) throw new UsageError(`--${key === 'tEnd' ? 't-end' : key} must be between ${lo} and ${hi}`)
  return v
}

function levelArg(args) {
  const raw = args.positionals[0] !== undefined ? toNumber(args.positionals[0], 'level') : args.flags.level
  if (raw === undefined) return null
  const n = jsRound(raw)
  if (n < 1) throw new UsageError('the level must be 1 or more')
  return n
}

// ───────────────────────────── shared output pieces ─────────────────────────────

function header(cfg, problem) {
  const n = problem.blocks.length
  const d = problem.deltas.length
  return `qwell ${VERSION} · Lo = ${sig(cfg.Lo)}, Ls = ${sig(cfg.Ls)}, m = 10^${cfg.massExponent}, ${n} block${n === 1 ? '' : 's'}${d ? `, ${d} delta${d === 1 ? '' : 's'}` : ''}${cfg.periodic ? ', periodic' : ''}`
}

function stateReport(problem, st) {
  const o = st.obs
  const r = { n: st.n, E: st.E, nodes: st.nodes, meanX: o.meanX, deltaX: o.deltaX, meanT: o.meanT, meanV: o.meanV, forbidden: o.forbidden, psiMax: o.max, psiMin: o.min }
  if (st.n === null) r.residual = st.residual
  if (st.n && isEmptyWell(problem)) r.analytic = analyticLevel(problem, st.n)
  return r
}

function stateLines(r) {
  const rows = [
    ['level n', r.n ?? '—'],
    ['energy E', sig(r.E)],
    ['nodes', r.nodes],
    ['<x>', sig(r.meanX)],
    ['Δx', sig(r.deltaX)],
    ['<T>', sig(r.meanT)],
    ['<V>', sig(r.meanV)],
    ['P(V > E)', `${sig(r.forbidden * 100)} %`],
    ['ψ max', sig(r.psiMax)],
    ['ψ min', sig(r.psiMin)],
  ]
  if (r.residual !== undefined) rows.push(['ψ(Ls)/ψ max', sig(r.residual)])
  if (r.analytic !== undefined) rows.push(['analytic E', sig(r.analytic)])
  return rows.map(([k, v]) => `  ${k.padEnd(13)}${v}`)
}

function gridCsv(problem, st) {
  const lines = ['i,x,V,psi,psi2']
  for (let i = 0; i <= problem.total; i++) {
    const p = st.psi[i]
    lines.push(`${i},${sig(problem.Lo + i * problem.dx)},${problem.V[i]},${expo(p, 10)},${expo(p * p, 10)}`)
  }
  return lines.join('\n') + '\n'
}

function resolveState(args, cfg, problem, tol) {
  const n = levelArg(args)
  if (n !== null) return eigenstate(problem, n, tol)
  const st = searchFrom(problem, cfg.E, cfg.direction, tol)
  if (st.error === 'noLevelBelow') throw new RunError('there is no level below this energy; use --direction increase or a higher --energy')
  if (st.error === 'beyondResolution') throw new RunError(`level n = ${st.n} is beyond the grid resolution; lower --mass or --energy`)
  return st
}

class RunError extends Error {}

function shareUrl(cfg) {
  return LIVE_URL + '#s=' + Buffer.from(JSON.stringify(cfg), 'utf8').toString('base64')
}

function configFile(cfg) {
  return JSON.stringify({ format: 'quantum-config', version: VERSION, ...cfg }, null, 2) + '\n'
}

function emit(out, file, text) {
  if (file) {
    writeFileSync(file, text)
    out.push(`written ${file}`)
  } else out.push(...text.replace(/\n$/, '').split('\n'))
}

// ───────────────────────────── terminal pictures ─────────────────────────────

export function plotLines(problem, st, W, H, only) {
  const { N, V } = problem
  const idx = (c) => Math.floor((c * N) / (W - 1) + 0.5)
  const rowOf = (a) => Math.min(H - 1, Math.max(0, Math.floor(((1 - a) * (H - 1)) / 2 + 0.5)))
  const grid = Array.from({ length: H }, () => Array(W).fill(' '))
  let peak = 0
  let peakP = 0
  for (let i = 0; i <= N; i++) {
    peak = Math.max(peak, Math.abs(st.psi[i]))
    peakP = Math.max(peakP, st.psi[i] * st.psi[i])
  }
  const z = rowOf(0)
  for (let c = 0; c < W; c++) grid[z][c] = '-'
  if (problem.vMax > 0) {
    for (let c = 0; c < W; c++) {
      const f = V[idx(c)] / problem.vMax
      if (f > 0) for (let r = rowOf(0.85 * f); r < z; r++) grid[r][c] = ':'
    }
  }
  if (only !== 'psi' && peakP > 0) for (let c = 0; c < W; c++) grid[rowOf((0.95 * st.psi[idx(c)] ** 2) / peakP)][c] = '.'
  if (only !== 'prob' && peak > 0) for (let c = 0; c < W; c++) grid[rowOf(st.psi[idx(c)] / peak)][c] = '*'
  const title = st.n ? `n = ${st.n}   E = ${sig(st.E)}   nodes = ${st.nodes}` : `E = ${sig(st.E)}   (fixed-energy shot, not an eigenstate unless ψ(Ls) = 0)`
  const left = sig(problem.Lo)
  const right = sig(problem.Ls)
  const mid = sig((problem.Lo + problem.Ls) / 2)
  const axis = Array(W + 2).fill(' ')
  const put = (s, at) => [...s].forEach((ch, k) => at + k >= 0 && at + k < axis.length && (axis[at + k] = ch))
  put(left, 0)
  put(mid, Math.floor((W + 2 - mid.length) / 2))
  put(right, W + 2 - right.length)
  return [
    title,
    ...grid.map((row) => '|' + row.join('') + '|'),
    axis.join('').trimEnd(),
    '  * ψ    . |ψ|²    : V(x), scaled    - zero    | infinite walls',
  ]
}

function potentialLines(cfg, problem, W) {
  const H = 8
  const lines = [header(cfg, problem)]
  if (!problem.blocks.length && !problem.deltas.length) lines.push('  no blocks: V = 0 everywhere inside the walls')
  else if (problem.blocks.length) {
    const ramps = problem.blocks.some((b) => b.v2 !== undefined)
    lines.push(
      ...tableLines(
        ramps ? ['block', 'V', 'V2', 'x0', 'xs'] : ['block', 'V', 'x0', 'xs'],
        problem.blocks.map((b, k) => (ramps ? [k + 1, sig(b.v), b.v2 === undefined ? '—' : sig(b.v2), sig(b.x0), sig(b.xs)] : [k + 1, sig(b.v), sig(b.x0), sig(b.xs)])),
      ),
    )
  }
  if (problem.deltas.length) lines.push(...tableLines(['delta', 'S', 'x'], problem.deltas.map((d, k) => [k + 1, sig(d.s), sig(d.x)])))
  if (problem.period > 0) lines.push(`  periodic: the pattern repeats every ${sig(problem.period)} (${jsRound(problem.L / problem.period)} cells)`)
  lines.push(`  V min = ${sig(problem.vMin)}, V max = ${sig(problem.vMax)}`)
  if (problem.vMax > 0) {
    const idx = (c) => Math.floor((c * problem.N) / (W - 1) + 0.5)
    const levels = Array.from({ length: W }, (_, c) => jsRound((problem.V[idx(c)] / problem.vMax) * H))
    for (let r = 0; r < H; r++) lines.push('|' + levels.map((l) => (H - r <= l ? '#' : ' ')).join('') + '|')
    lines.push('+' + '-'.repeat(W) + '+')
    const right = sig(problem.Ls)
    lines.push((sig(problem.Lo) + ' '.repeat(Math.max(1, W + 2 - sig(problem.Lo).length - right.length)) + right).trimEnd())
  }
  return lines
}

// ───────────────────────────── commands ─────────────────────────────

function cmdLevels(args, cfg, problem, tol) {
  const count = intFlag(args.flags, 'count', 10, 1, 60)
  const levels = spectrum(problem, count, tol)
  const empty = isEmptyWell(problem)
  if (args.flags.json) {
    return pretty({ version: VERSION, config: physics(cfg), levels: levels.map((l) => (empty ? { ...l, analytic: analyticLevel(problem, l.n) } : l)) })
  }
  const rows = levels.map((l) => (empty ? [l.n, sig(l.E), sig(analyticLevel(problem, l.n))] : [l.n, sig(l.E)]))
  return [header(cfg, problem), ...tableLines(empty ? ['n', 'E', 'analytic'] : ['n', 'E'], rows)]
}

function cmdState(args, cfg, problem, tol, kind) {
  let st
  if (kind === 'state') {
    const n = levelArg(args) ?? 1
    st = eigenstate(problem, n, tol)
  } else if (kind === 'search') st = resolveState({ ...args, positionals: [], flags: { ...args.flags, level: undefined } }, cfg, problem, tol)
  else st = fixedEnergy(problem, cfg.E, Math.pow(10, -PRECISION[cfg.precision].phi1Exp))
  const out = []
  if (args.flags.csv) writeFileSync(args.flags.csv, gridCsv(problem, st))
  const report = stateReport(problem, st)
  if (args.flags.json) out.push(...pretty({ version: VERSION, config: physics(cfg), state: report }))
  else {
    out.push(header(cfg, problem), ...stateLines(report))
    if (args.flags.csv) out.push(`  ${'written'.padEnd(13)}${args.flags.csv}`)
  }
  return out
}

function cmdPlot(args, cfg, problem, tol) {
  const W = intFlag(args.flags, 'width', 72, 20, 400)
  const H = intFlag(args.flags, 'height', 21, 7, 200)
  const only = args.flags.only
  if (only !== undefined && only !== 'psi' && only !== 'prob') throw new UsageError('--only must be psi or prob')
  const st = resolveState(args, cfg, problem, tol)
  return [header(cfg, problem), ...plotLines(problem, st, W, H, only)]
}

function cmdPotential(args, cfg, problem) {
  const W = intFlag(args.flags, 'width', 72, 20, 400)
  if (args.flags.json) return pretty({ version: VERSION, config: physics(cfg), blocks: problem.blocks, deltas: problem.deltas, period: problem.period, vMin: problem.vMin, vMax: problem.vMax })
  return potentialLines(cfg, problem, W)
}

function cmdTable(args, cfg, problem, tol) {
  const range = args.flags.range ?? 'main'
  if (range !== 'main' && range !== 'ext') throw new UsageError('--range must be main or ext')
  const lo = range === 'main' ? 0 : problem.N
  const hi = range === 'main' ? problem.N - 1 : problem.total - 1
  const from = intFlag(args.flags, 'from', lo, lo, hi)
  const to = intFlag(args.flags, 'to', hi, from, hi)
  const step = intFlag(args.flags, 'step', range === 'main' ? 100 : 10, 1, 100000)
  const st = resolveState(args, cfg, problem, tol)
  const rows = []
  for (let i = from; i <= to; i += step) rows.push([i, (problem.Lo + i * problem.dx).toFixed(4), expo(st.psi[i], 8)])
  if (args.flags.json) return pretty({ n: st.n, E: st.E, range, rows: rows.map(([i]) => ({ i, x: problem.Lo + i * problem.dx, psi: st.psi[i] })) })
  const title = st.n ? `ψ of level n = ${st.n}, E = ${sig(st.E)}` : `ψ at E = ${sig(st.E)}`
  return [header(cfg, problem), `${title} · indices ${from}–${to}, step ${step}`, ...tableLines(['i', 'x', 'ψ'], rows)]
}

function cmdBands(args, cfg, problem, tol) {
  if (!(problem.period > 0)) throw new RunError('bands need a periodic potential: add --periodic or use --preset kronig')
  const cells = jsRound(problem.L / problem.period)
  if (cells < 2) throw new RunError('the pattern fits only once in the well; make the period shorter or the well wider')
  const count = intFlag(args.flags, 'count', Math.min(60, 3 * cells), cells, 60)
  const levels = spectrum(problem, count, tol)
  const bands = []
  for (let k = 0; k + cells <= levels.length; k += cells) {
    const slice = levels.slice(k, k + cells)
    bands.push({ band: bands.length + 1, from: slice[0].n, to: slice[slice.length - 1].n, Emin: slice[0].E, Emax: slice[slice.length - 1].E })
  }
  bands.forEach((b, j) => {
    b.width = b.Emax - b.Emin
    b.gap = j + 1 < bands.length ? bands[j + 1].Emin - b.Emax : null
  })
  if (args.flags.json) return pretty({ version: VERSION, config: physics(cfg), cells, bands })
  return [
    header(cfg, problem),
    `  ${cells} cells, so each band holds ${cells} levels`,
    ...tableLines(
      ['band', 'levels', 'E min', 'E max', 'width', 'gap above'],
      bands.map((b) => [b.band, `${b.from}–${b.to}`, sig(b.Emin), sig(b.Emax), sig(b.width), b.gap === null ? '—' : sig(b.gap)]),
    ),
  ]
}

function cmdTunnel(args, cfg, problem, tol) {
  const count = intFlag(args.flags, 'count', 10, 1, 60)
  const top = Math.min(count, maxResolvableLevel(problem))
  const rows = []
  for (let n = 1; n <= top; n++) {
    const s = eigenstate(problem, n, tol)
    rows.push({ n, E: s.E, forbidden: s.obs.forbidden, meanX: s.obs.meanX, deltaX: s.obs.deltaX })
  }
  if (args.flags.json) return pretty({ version: VERSION, config: physics(cfg), levels: rows })
  return [header(cfg, problem), ...tableLines(['n', 'E', 'P(V > E)', '<x>', 'Δx'], rows.map((r) => [r.n, sig(r.E), `${sig(r.forbidden * 100)} %`, sig(r.meanX), sig(r.deltaX)]))]
}

function cmdScatter(args, cfg, problem) {
  const count = intFlag(args.flags, 'count', 40, 2, 2000)
  const top = Math.max(problem.vMax, cfg.E)
  const to = args.flags.to ?? (top > 0 ? 2 * top : 1)
  const from = args.flags.from ?? to / count
  if (!(from > 0) || !(to > from)) throw new UsageError('scatter wants energies 0 < --from < --to')
  const kMax = Math.PI / (12 * problem.dx)
  const eMax = (kMax * kMax) / (2 * problem.mass)
  if (to > eMax) throw new UsageError(`--to is beyond the grid resolution (at most ${sig(eMax)})`)
  const points = scatterSweep(problem, from, to, count)
  const at = cfg.E > 0 ? transmission(problem, cfg.E) : null
  if (args.flags.out) writeFileSync(args.flags.out, ['E,T,R', ...points.map((p) => `${expo(p.E, 15)},${expo(p.T, 15)},${expo(p.R, 15)}`)].join('\n') + '\n')
  const out = []
  if (args.flags.json) out.push(...pretty({ version: VERSION, config: physics(cfg), at, from, to, points }))
  else {
    out.push(header(cfg, problem), '  scattering: walls taken away, V = 0 outside [Lo, Ls], wave coming in from the left')
    if (at) out.push(`  at E = ${sig(at.E)}: T = ${sig(at.T)}, R = ${sig(at.R)}`)
    out.push(...tableLines(['E', 'T', 'R', 'T  0 ─────────── 1'], points.map((p) => [sig(p.E), sig(p.T), sig(p.R), '#'.repeat(jsRound(p.T * 20))])))
  }
  if (args.flags.out) out.push(`written ${args.flags.out}`)
  return out
}

function cmdAnalytic(args, cfg, problem, tol) {
  const count = intFlag(args.flags, 'count', 10, 1, 60)
  const levels = spectrum(problem, count, tol)
  const rows = levels.map((l) => {
    const a = analyticLevel(problem, l.n)
    return { n: l.n, E: l.E, analytic: a, error: Math.abs(l.E - a) / a }
  })
  if (args.flags.json) return pretty({ version: VERSION, config: physics(cfg), levels: rows })
  const out = [header(cfg, problem), '  analytic: E_n = n²π² / (2 m L²)']
  if (!isEmptyWell(problem)) out.push('  note: the formula is for the empty well; the numerical column includes your blocks')
  out.push(...tableLines(['n', 'numerical', 'analytic', 'rel. error'], rows.map((r) => [r.n, sig(r.E), sig(r.analytic), expo(r.error, 2)])))
  return out
}

function parseLevelList(s) {
  const ns = String(s)
    .split(',')
    .map((p) => p.trim())
    .filter((p) => p !== '')
    .map((p) => jsRound(toNumber(p, 'levels')))
  if (!ns.length || ns.some((n) => n < 1)) throw new UsageError('levels must be a list like 1,2')
  return [...new Set(ns)].sort((a, b) => a - b)
}

function parsePacket(s) {
  const parts = String(s).split(':')
  if (parts.length !== 3) throw new UsageError(`--packet wants X0:SIGMA:K0, got ${s}`)
  const [x0, sigma, k0] = parts.map((p) => toNumber(p, '--packet'))
  if (!(sigma > 0)) throw new UsageError('--packet: SIGMA must be positive')
  return { x0, sigma, k0 }
}

function cmdEvolve(args, cfg, problem, tol) {
  const list = args.positionals[0] ?? args.flags.levels
  let ns
  let states
  let cA
  let cB
  let packet = null
  if (args.flags.packet !== undefined) {
    if (list !== undefined) throw new UsageError('evolve takes either levels or --packet, not both')
    const pk = parsePacket(args.flags.packet)
    const basis = intFlag(args.flags, 'count', 40, 1, 60)
    const r = packetCoefficients(problem, pk.x0, pk.sigma, pk.k0, basis, tol)
    states = r.states
    ns = states.map((st) => st.n)
    cA = r.cRe
    cB = r.cIm
    packet = { ...pk, captured: r.captured }
  } else {
    if (list === undefined) throw new UsageError('evolve needs levels, e.g. qwell evolve 1,2, or --packet X0:SIGMA:K0')
    ns = parseLevelList(list)
    states = ns.map((n) => eigenstate(problem, n, tol))
    cA = states.map(() => 1 / Math.sqrt(states.length))
    cB = states.map(() => 0)
  }
  const Es = states.map((s) => s.E)
  const spread = Math.max(...Es) - Math.min(...Es)
  const tEnd = args.flags.tEnd ?? (packet ? (2 * Math.PI) / Es[0] : (2 * Math.PI) / (spread > 0 ? spread : Es[0]))
  if (!(tEnd > 0)) throw new UsageError('--t-end must be positive')
  const frames = intFlag(args.flags, 'frames', 40, 1, 10000)
  const step = intFlag(args.flags, 'step', 10, 1, 100000)
  const { N, dx, Lo } = problem
  const mid = (problem.Lo + problem.Ls) / 2
  const summary = []
  const csv = ['frame,t,i,x,prob,re']
  const re = new Float64Array(N + 1)
  const im = new Float64Array(N + 1)
  for (let f = 0; f <= frames; f++) {
    const t = (tEnd * f) / frames
    re.fill(0)
    im.fill(0)
    states.forEach((st, k) => {
      const co = Math.cos(-st.E * t)
      const si = Math.sin(-st.E * t)
      const cr = cA[k] * co - cB[k] * si
      const ci = cA[k] * si + cB[k] * co
      for (let i = 0; i <= N; i++) {
        re[i] += cr * st.psi[i]
        im[i] += ci * st.psi[i]
      }
    })
    let px = 0
    let px2 = 0
    let left = 0
    for (let i = 0; i <= N; i++) {
      const w = (i === 0 || i === N ? 0.5 : 1) * dx
      const p = re[i] * re[i] + im[i] * im[i]
      const x = Lo + i * dx
      px += w * p * x
      px2 += w * p * x * x
      if (x < mid) left += w * p
      if (args.flags.out && i % step === 0) csv.push(`${f},${sig(t)},${i},${sig(x)},${expo(p, 8)},${expo(re[i], 8)}`)
    }
    summary.push({ frame: f, t, meanX: px, deltaX: Math.sqrt(Math.max(0, px2 - px * px)), left })
  }
  const out = []
  if (args.flags.out) {
    writeFileSync(args.flags.out, csv.join('\n') + '\n')
  }
  if (args.flags.json) out.push(...pretty({ version: VERSION, config: physics(cfg), ...(packet ? { packet } : {}), levels: ns, energies: Es, tEnd, frames: summary }))
  else {
    if (packet) out.push(header(cfg, problem), `  Ψ(0) = Gaussian packet x0 = ${sig(packet.x0)}, σ = ${sig(packet.sigma)}, k0 = ${sig(packet.k0)} in ${ns.length} levels (${sig(packet.captured * 100)} % of it kept),  t from 0 to ${sig(tEnd)} in ${frames} steps`)
    else out.push(header(cfg, problem), `  Ψ = (ψ${ns.join(' + ψ')}) / √${ns.length},  t from 0 to ${sig(tEnd)} in ${frames} steps`)
    out.push(...tableLines(['frame', 't', '<x>', 'Δx', 'P(x < mid)'], summary.map((s) => [s.frame, sig(s.t), sig(s.meanX), sig(s.deltaX), `${sig(s.left * 100)} %`])))
  }
  if (args.flags.out) out.push(`written ${args.flags.out}`)
  return out
}

function cmdExport(args, cfg, problem, tol) {
  const what = args.flags.what ?? 'levels'
  const format = args.flags.format ?? 'csv'
  if (what !== 'levels' && what !== 'states') throw new UsageError('--what must be levels or states')
  if (format !== 'csv' && format !== 'json') throw new UsageError('--format must be csv or json')
  const empty = isEmptyWell(problem)
  let text
  if (what === 'levels') {
    const levels = spectrum(problem, intFlag(args.flags, 'count', 10, 1, 60), tol)
    if (format === 'json') text = JSON.stringify({ version: VERSION, config: physics(cfg), levels: levels.map((l) => (empty ? { ...l, analytic: analyticLevel(problem, l.n) } : l)) }, null, 2) + '\n'
    else text = [empty ? 'n,E,analytic' : 'n,E', ...levels.map((l) => (empty ? `${l.n},${expo(l.E, 15)},${expo(analyticLevel(problem, l.n), 15)}` : `${l.n},${expo(l.E, 15)}`))].join('\n') + '\n'
  } else {
    const count = intFlag(args.flags, 'count', 4, 1, 60)
    const step = intFlag(args.flags, 'step', 10, 1, 100000)
    const states = []
    for (let n = 1; n <= Math.min(count, maxResolvableLevel(problem)); n++) states.push(eigenstate(problem, n, tol))
    if (format === 'json') {
      const pick = (arr) => {
        const o = []
        for (let i = 0; i <= problem.N; i += step) o.push(arr[i])
        return o
      }
      const xs = []
      for (let i = 0; i <= problem.N; i += step) xs.push(problem.Lo + i * problem.dx)
      text = JSON.stringify({ version: VERSION, config: physics(cfg), step, x: xs, V: pick(problem.V), states: states.map((s) => ({ n: s.n, E: s.E, nodes: s.nodes, psi: pick(s.psi) })) }) + '\n'
    } else {
      const lines = ['i,x,V,' + states.map((s) => `psi${s.n}`).join(',')]
      for (let i = 0; i <= problem.N; i += step) lines.push(`${i},${sig(problem.Lo + i * problem.dx)},${problem.V[i]},` + states.map((s) => expo(s.psi[i], 10)).join(','))
      text = lines.join('\n') + '\n'
    }
  }
  const out = []
  emit(out, args.flags.out, text)
  return out
}

const KNOWN_KEYS = new Set(['format', 'version', ...Object.keys(DEFAULT_CONFIG)])

function checkConfig(file) {
  let raw
  try {
    raw = JSON.parse(readFileSync(file, 'utf8'))
  } catch (e) {
    return { errors: [e.code === 'ENOENT' ? 'no such file' : 'not valid JSON'], warnings: [] }
  }
  const errors = []
  const warnings = []
  if (raw === null || typeof raw !== 'object' || Array.isArray(raw)) return { errors: ['the file must hold a JSON object'], warnings }
  if (raw.format !== undefined && raw.format !== 'quantum-config') errors.push(`format is "${raw.format}", expected "quantum-config"`)
  for (const k of Object.keys(raw)) if (!KNOWN_KEYS.has(k)) warnings.push(`unknown key "${k}" is ignored`)
  const num = (k) => raw[k] === undefined || Number.isFinite(Number(raw[k]))
  for (const k of ['E', 'Lo', 'Ls', 'massExponent', 'levelCount']) if (!num(k)) errors.push(`${k} is not a number`)
  const c = sanitiseConfig(raw)
  if (Number(raw.E) < 0) warnings.push('E is negative; its absolute value is used')
  if (!(c.Ls > c.Lo)) errors.push('Ls must be greater than Lo')
  if (raw.precision !== undefined && ![1, 2, 3].includes(Number(raw.precision))) errors.push('precision must be 1, 2 or 3')
  if (raw.direction !== undefined && !['increase', 'decrease'].includes(raw.direction)) errors.push('direction must be increase or decrease')
  if (raw.blocks !== undefined && !Array.isArray(raw.blocks)) errors.push('blocks must be a list')
  ;(Array.isArray(raw.blocks) ? raw.blocks : []).forEach((b, k) => {
    const v = Number(b?.v)
    const x0 = Number(b?.x0)
    const xs = Number(b?.xs)
    if (![v, x0, xs].every(Number.isFinite)) errors.push(`block ${k + 1}: v, x0 and xs must be numbers`)
    else {
      if (v < 0) warnings.push(`block ${k + 1}: negative height ${sig(v)} is used as ${sig(-v)}`)
      if (b.v2 !== undefined && !Number.isFinite(Number(b.v2))) errors.push(`block ${k + 1}: v2 must be a number`)
      else if (Number(b.v2) < 0) warnings.push(`block ${k + 1}: negative v2 ${sig(Number(b.v2))} is used as ${sig(-Number(b.v2))}`)
      if (!(xs > x0)) errors.push(`block ${k + 1}: xs must be greater than x0`)
      else if (xs <= c.Lo || x0 >= c.Ls) warnings.push(`block ${k + 1}: lies outside the well and has no effect`)
    }
  })
  if (raw.deltas !== undefined && !Array.isArray(raw.deltas)) errors.push('deltas must be a list')
  ;(Array.isArray(raw.deltas) ? raw.deltas : []).forEach((d, k) => {
    const sv = Number(d?.s)
    const x = Number(d?.x)
    if (![sv, x].every(Number.isFinite)) errors.push(`delta ${k + 1}: s and x must be numbers`)
    else {
      if (sv < 0) warnings.push(`delta ${k + 1}: negative strength ${sig(sv)} is used as ${sig(-sv)}`)
      if (x <= c.Lo || x >= c.Ls) warnings.push(`delta ${k + 1}: lies on or outside the walls and has no effect`)
    }
  })
  return { errors, warnings }
}

function cmdConfig(args) {
  const sub = args.positionals[0]
  if (sub === 'new') {
    const cfg = buildConfig(args)
    const file = args.positionals[1] ?? args.flags.out ?? 'quantum-config.json'
    writeFileSync(file, configFile(cfg))
    return [`written ${file}`]
  }
  if (sub === 'show') return configFile(buildConfig(args)).replace(/\n$/, '').split('\n')
  if (sub === 'check') {
    const file = args.positionals[1] ?? args.flags.config
    if (!file) throw new UsageError('config check needs a file: qwell config check quantum-config.json')
    const { errors, warnings } = checkConfig(file)
    const out = [...errors.map((e) => `error: ${e}`), ...warnings.map((w) => `warning: ${w}`)]
    if (!errors.length) out.push(`${file}: ok${warnings.length ? ` (${warnings.length} warning${warnings.length === 1 ? '' : 's'})` : ''}`)
    if (errors.length) throw new RunError(out.join('\n'))
    return out
  }
  throw new UsageError('config needs a subcommand: new, show or check')
}

function openBrowser(url) {
  const cmd = process.platform === 'win32' ? 'cmd' : process.platform === 'darwin' ? 'open' : 'xdg-open'
  const a = process.platform === 'win32' ? ['/c', 'start', '', url] : [url]
  try {
    spawn(cmd, a, { stdio: 'ignore', detached: true }).unref()
  } catch {
    /* the URL is printed anyway */
  }
}

function cmdShare(args) {
  const url = shareUrl(buildConfig(args))
  if (args.flags.open) openBrowser(url)
  return [url]
}

function cmdPresets(args) {
  if (args.positionals[0] === 'show') {
    const name = args.positionals[1]
    if (!name || !PRESETS[name]) throw new UsageError(`unknown preset ${name ?? ''} (see: qwell presets)`.replace('  ', ' '))
    return pretty(PRESETS[name])
  }
  if (args.positionals.length) throw new UsageError(`unknown presets subcommand ${args.positionals[0]}`)
  if (args.flags.json) return pretty(PRESETS)
  return Object.keys(PRESETS).map((k) => `  ${k.padEnd(12)}${PRESET_NOTES[k] || ''}`)
}

const COMPLETION_VALUES = {
  '--preset': Object.keys(PRESET_NOTES),
  '--direction': ['increase', 'decrease'],
  '--precision': ['1', '2', '3'],
  '--only': ['psi', 'prob'],
  '--range': ['main', 'ext'],
  '--what': ['levels', 'states'],
  '--format': ['csv', 'json'],
}
const COMPLETION_OPTIONS = ['--preset', '--config', '--energy', '--lo', '--ls', '--mass', '--block', '--delta', '--periodic', '--precision', '--direction', '--level', '--count', '--levels', '--packet', '--t-end', '--frames', '--width', '--height', '--only', '--range', '--from', '--to', '--step', '--what', '--format', '--out', '--csv', '--open', '--check', '--json', '--help', '--version']

export function completionScript(shell) {
  const cmds = COMMANDS.map((c) => c.name).join(' ')
  const opts = COMPLETION_OPTIONS.join(' ')
  const entries = Object.entries(COMPLETION_VALUES)
  if (shell === 'bash' || shell === 'zsh') {
    const cases = entries.map(([o, v]) => `    ${o}) COMPREPLY=($(compgen -W "${v.join(' ')}" -- "$cur")); return ;;`)
    const lines = [
      '# qwell completion — add to your shell profile: eval "$(qwell completion ' + shell + ')"',
      ...(shell === 'zsh' ? ['autoload -U +X bashcompinit && bashcompinit'] : []),
      '_qwell() {',
      '  local cur prev',
      '  cur="${COMP_WORDS[COMP_CWORD]}"',
      '  prev="${COMP_WORDS[COMP_CWORD-1]}"',
      '  case "$prev" in',
      ...cases,
      '    --config|--out|--csv) COMPREPLY=($(compgen -f -- "$cur")); return ;;',
      '  esac',
      '  if [ "$COMP_CWORD" -eq 1 ]; then',
      `    COMPREPLY=($(compgen -W "${cmds}" -- "$cur"))`,
      '  else',
      `    COMPREPLY=($(compgen -W "${opts}" -- "$cur"))`,
      '  fi',
      '}',
      'complete -F _qwell qwell qw',
    ]
    return lines.join('\n')
  }
  if (shell === 'fish') {
    const lines = ['# qwell completion — save as ~/.config/fish/completions/qwell.fish']
    for (const prog of ['qwell', 'qw']) {
      lines.push(`complete -c ${prog} -f -n "__fish_use_subcommand" -a "${cmds}"`)
      for (const o of COMPLETION_OPTIONS) {
        const v = COMPLETION_VALUES[o]
        lines.push(`complete -c ${prog} -l ${o.slice(2)}${v ? ` -xa "${v.join(' ')}"` : ''}`)
      }
    }
    return lines.join('\n')
  }
  if (shell === 'powershell') {
    const vals = entries.map(([o, v]) => `    '${o}' = @(${v.map((x) => `'${x}'`).join(', ')})`)
    return [
      '# qwell completion — add to $PROFILE: qwell completion powershell | Out-String | Invoke-Expression',
      'Register-ArgumentCompleter -Native -CommandName qwell, qw -ScriptBlock {',
      '  param($wordToComplete, $commandAst, $cursorPosition)',
      `  $commands = @(${COMMANDS.map((c) => `'${c.name}'`).join(', ')})`,
      `  $options = @(${COMPLETION_OPTIONS.map((o) => `'${o}'`).join(', ')})`,
      '  $values = @{',
      ...vals,
      '  }',
      '  $words = $commandAst.CommandElements | ForEach-Object { $_.ToString() }',
      '  $prev = if ($words.Count -ge 2) { $words[$words.Count - 1] } else { "" }',
      '  if ($wordToComplete -ne "" -and $words.Count -ge 2) { $prev = $words[$words.Count - 2] }',
      '  if ($values.ContainsKey($prev)) { $list = $values[$prev] }',
      '  elseif ($words.Count -le 2 -and -not $wordToComplete.StartsWith("-")) { $list = $commands }',
      '  else { $list = $options }',
      "  $list | Where-Object { $_ -like \"$wordToComplete*\" } | ForEach-Object { [System.Management.Automation.CompletionResult]::new($_, $_, 'ParameterValue', $_) }",
      '}',
    ].join('\n')
  }
  return null
}

function cmdCompletion(args) {
  const shell = args.positionals[0]
  const s = completionScript(shell)
  if (!s) throw new UsageError('completion needs a shell: bash, zsh, fish or powershell')
  return s.split('\n')
}

// ── environment-dependent commands (not part of the cross-edition parity test) ──

const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.json': 'application/json',
}

const SETTINGS_FLAGS = ['preset', 'config', 'E', 'Lo', 'Ls', 'massExponent', 'precision', 'direction', 'periodic']

/** #s=… for the web app, only when the command line sets something (else the app keeps its last session). */
function settingsFragment(args) {
  if (!args.blocks.length && !args.deltas.length && !SETTINGS_FLAGS.some((k) => args.flags[k] !== undefined)) return ''
  return shareUrl(buildConfig(args)).slice(LIVE_URL.length)
}

function serveWeb(args) {
  const root = join(HERE, '..', 'web')
  const fragment = settingsFragment(args)
  if (!existsSync(join(root, 'index.html'))) {
    console.log(`qwell: the web app is not bundled in this install; opening the live app instead`)
    const url = LIVE_URL + fragment
    console.log(url)
    openBrowser(url)
    return 0
  }
  const server = createServer((req, res) => {
    let path = decodeURIComponent(new URL(req.url, 'http://x').pathname)
    if (path.endsWith('/')) path += 'index.html'
    const file = normalize(join(root, path))
    if (!file.startsWith(root) || !existsSync(file) || !statSync(file).isFile()) {
      res.writeHead(404)
      res.end('not found')
      return
    }
    res.writeHead(200, { 'Content-Type': MIME[extname(file)] || 'application/octet-stream' })
    res.end(readFileSync(file))
  })
  server.listen(0, '127.0.0.1', () => {
    const url = `http://127.0.0.1:${server.address().port}/` + fragment
    console.log(`qwell web app: ${url}`)
    console.log('Ctrl+C to stop')
    openBrowser(url)
  })
  return null
}

function run(cmd, a) {
  return spawnSync(cmd, a, { encoding: 'utf8', shell: process.platform === 'win32' })
}

function cmdUpdate(args) {
  const view = run('npm', ['view', NPM_NAME, 'version'])
  const latest = view.status === 0 ? view.stdout.trim() : null
  if (!latest) {
    console.error('qwell: could not reach the npm registry')
    return 1
  }
  if (latest === VERSION) {
    console.log(`qwell ${VERSION} is up to date`)
    return 0
  }
  console.log(`qwell ${VERSION} → ${latest} available`)
  if (args.flags.check) return 0
  const r = spawnSync('npm', ['install', '-g', `${NPM_NAME}@latest`], { stdio: 'inherit', shell: process.platform === 'win32' })
  return r.status === 0 ? 0 : 1
}

function cmdInfo() {
  const web = existsSync(join(HERE, '..', 'web', 'index.html'))
  return [
    `qwell ${VERSION} (Node edition, npm ${NPM_NAME})`,
    `  node        ${process.version} on ${process.platform}-${process.arch}`,
    `  package     ${normalize(join(HERE, '..'))}`,
    `  web app     ${web ? 'bundled (qwell web works offline)' : 'not bundled (qwell web opens the live app)'}`,
    `  live app    ${LIVE_URL}`,
    `  source      ${REPO_URL}`,
    '  also        pip install qwell (desktop window) · cargo install qwell',
  ]
}

// ───────────────────────────── entry point ─────────────────────────────

const COMPUTE = {
  levels: cmdLevels,
  search: (a, c, p, t) => cmdState(a, c, p, t, 'search'),
  state: (a, c, p, t) => cmdState(a, c, p, t, 'state'),
  fixed: (a, c, p, t) => cmdState(a, c, p, t, 'fixed'),
  plot: cmdPlot,
  potential: cmdPotential,
  table: cmdTable,
  bands: cmdBands,
  tunnel: cmdTunnel,
  scatter: cmdScatter,
  analytic: cmdAnalytic,
  evolve: cmdEvolve,
  export: cmdExport,
}

/** Runs one command and returns { code, lines, errors } without printing (used by tests). */
export function execute(argv) {
  let args
  try {
    args = parseArgs(argv)
  } catch (e) {
    return { code: 2, lines: [], errors: [`qwell: ${e.message}`, 'Try: qwell --help'] }
  }
  if (args.flags.version && !args.command) return { code: 0, lines: [`qwell ${VERSION}`], errors: [] }
  const cmd = args.command ?? 'levels'
  if (args.flags.help || cmd === 'help') {
    const topic = cmd === 'help' ? args.positionals[0] : args.command
    if (topic && !COMMANDS.some((c) => c.name === topic)) return { code: 2, lines: [], errors: [`qwell: unknown command ${topic}`, 'Try: qwell --help'] }
    return { code: 0, lines: topic ? commandHelp(topic) : mainHelp(), errors: [] }
  }
  try {
    if (cmd === 'version') return { code: 0, lines: [`qwell ${VERSION}`], errors: [] }
    if (cmd === 'presets') return { code: 0, lines: cmdPresets(args), errors: [] }
    if (cmd === 'config') return { code: 0, lines: cmdConfig(args), errors: [] }
    if (cmd === 'share') return { code: 0, lines: cmdShare(args), errors: [] }
    if (cmd === 'completion') return { code: 0, lines: cmdCompletion(args), errors: [] }
    if (cmd === 'info') return { code: 0, lines: cmdInfo(), errors: [] }
    if (cmd === 'gui') return { code: 1, lines: [], errors: [`qwell: ${GUI_MISSING}`] }
    const fn = COMPUTE[cmd]
    if (!fn) return { code: 2, lines: [], errors: [`qwell: unknown command ${cmd}`, 'Try: qwell --help'] }
    const cfg = buildConfig(args)
    const problem = problemFromConfig(cfg)
    return { code: 0, lines: fn(args, cfg, problem, toleranceFor(cfg.precision)), errors: [] }
  } catch (e) {
    if (e instanceof UsageError) return { code: 2, lines: [], errors: [`qwell: ${e.message}`] }
    if (e instanceof RunError) return { code: 1, lines: [], errors: e.message.split('\n').map((l, k) => (k === 0 ? `qwell: ${l}` : l)) }
    throw e
  }
}

const GUI_MISSING = 'the desktop app comes with the Python edition: pip install qwell, then run qwell-gui (qwell web opens the app in the browser)'

/** Starts the Python edition's desktop app (qwell-gui) with the same options. */
function launchGui(argv) {
  const rest = argv.filter((a) => a !== 'gui')
  const child = spawn('qwell-gui', rest, { detached: true, stdio: 'ignore' })
  child.on('error', () => {
    console.error(`qwell: ${GUI_MISSING}`)
    process.exitCode = 1
  })
  child.on('spawn', () => {
    console.log('qwell: opening the desktop app (qwell-gui)')
    child.unref()
  })
  return 0
}

export function main(argv) {
  let pre = null
  try {
    pre = parseArgs(argv)
  } catch {
    pre = null
  }
  if (pre && !pre.flags.help && pre.command === 'gui') return launchGui(argv)
  if (pre && !pre.flags.help && (pre.command === 'web' || pre.command === 'update')) {
    try {
      return pre.command === 'web' ? serveWeb(pre) : cmdUpdate(pre)
    } catch (e) {
      console.error(`qwell: ${e.message}`)
      return 2
    }
  }
  return printResult(execute(argv))
}

function printResult(r) {
  if (r.lines.length) console.log(r.lines.join('\n'))
  if (r.errors.length) console.error(r.errors.join('\n'))
  return r.code
}
