/**
 * qwell command-line interface (Node edition).
 * The Python (`pip install qwell`) and Rust (`cargo install qwell`) editions take
 * the same commands and options and print the same numbers.
 */
import { createServer } from 'node:http'
import { readFileSync, existsSync, writeFileSync, statSync } from 'node:fs'
import { dirname, extname, join, normalize } from 'node:path'
import { fileURLToPath } from 'node:url'
import { spawn } from 'node:child_process'
import {
  DEFAULT_CONFIG,
  PRESETS,
  analyticLevel,
  eigenstate,
  fixedEnergy,
  isEmptyWell,
  problemFromConfig,
  sanitiseConfig,
  searchFrom,
  spectrum,
  toleranceFor,
  PRECISION,
} from './qwell.js'

const HERE = dirname(fileURLToPath(import.meta.url))
const PKG = JSON.parse(readFileSync(join(HERE, '..', 'package.json'), 'utf8'))
const VERSION = PKG.version

const HELP = `qwell ${VERSION} — the one-dimensional Schrödinger equation in an infinite well

Usage: qwell <command> [options]

Commands
  levels      the first energy levels (default)
  search      eigenstate found from --energy, upward or downward ("Find the function")
  state       eigenstate number --level
  fixed       shoot ψ at a fixed --energy and report ψ(Ls) ("Vary: Phi(1)")
  presets     list the built-in examples
  web         open the interactive web app in the browser
  version     print the version

Options
  --preset NAME          start from a built-in example (see: qwell presets)
  --config FILE          settings saved by the web app (quantum-config.json)
  -E, --energy X         energy E                        (default 4)
  --lo X, --ls X         walls of the infinite well      (default 0 and 20)
  --mass N               mass exponent, m = 10^N         (default 0)
  --block V:X0:XS        potential block; repeat for several
  --periodic             repeat the block pattern across the well
  --precision 1|2|3      bisection tolerance 1e-6, 1e-9, 1e-12 (default 2)
  --direction D          increase | decrease             (default increase)
  --level N              level for "state"
  --count N              number of levels for "levels"   (default 10)
  --csv FILE             write x, V, ψ, |ψ|² for every grid point
  --json                 machine-readable output
  -h, --help             this help

Examples
  qwell levels --preset kronig --count 16
  qwell search -E 4 --block 2:8:15 --block 5:5:8
  qwell state --level 3 --preset doubleWell --csv psi3.csv
`

const PRESET_NOTES = {
  default: 'step and barrier (the start-up set-up)',
  empty: 'empty infinite well',
  barrier: 'single barrier, tunnelling',
  doubleWell: 'double well, symmetric splitting',
  step: 'potential step',
  finiteWell: 'finite square well',
  harmonic: 'stepped harmonic approximation',
  kronig: 'Kronig–Penney lattice, energy bands',
}

class UsageError extends Error {}

export function parseArgs(argv) {
  const out = { command: null, blocks: [], flags: {} }
  const need = (i, name) => {
    if (i + 1 >= argv.length) throw new UsageError(`${name} needs a value`)
    return argv[i + 1]
  }
  const num = (v, name) => {
    const x = Number(String(v).replace(',', '.'))
    if (!Number.isFinite(x)) throw new UsageError(`${name}: not a number: ${v}`)
    return x
  }
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i]
    switch (a) {
      case '-h':
      case '--help':
        out.flags.help = true
        break
      case '--json':
        out.flags.json = true
        break
      case '--periodic':
        out.flags.periodic = true
        break
      case '--preset':
        out.flags.preset = need(i, a)
        i++
        break
      case '--config':
        out.flags.config = need(i, a)
        i++
        break
      case '-E':
      case '--energy':
        out.flags.E = num(need(i, a), a)
        i++
        break
      case '--lo':
        out.flags.Lo = num(need(i, a), a)
        i++
        break
      case '--ls':
        out.flags.Ls = num(need(i, a), a)
        i++
        break
      case '--mass':
        out.flags.massExponent = num(need(i, a), a)
        i++
        break
      case '--precision':
        out.flags.precision = num(need(i, a), a)
        i++
        break
      case '--direction':
        out.flags.direction = need(i, a)
        i++
        break
      case '--level':
        out.flags.level = num(need(i, a), a)
        i++
        break
      case '--count':
        out.flags.count = num(need(i, a), a)
        i++
        break
      case '--csv':
        out.flags.csv = need(i, a)
        i++
        break
      case '--block': {
        const parts = need(i, a).split(':')
        if (parts.length !== 3) throw new UsageError(`--block wants V:X0:XS, got ${argv[i + 1]}`)
        const [v, x0, xs] = parts.map((p) => num(p, '--block'))
        out.blocks.push({ v, x0, xs })
        i++
        break
      }
      default:
        if (a.startsWith('-')) throw new UsageError(`unknown option ${a}`)
        if (out.command) throw new UsageError(`unexpected argument ${a}`)
        out.command = a
    }
  }
  return out
}

/** defaults ← preset ← config file ← explicit options */
export function buildConfig(args) {
  let cfg = { ...DEFAULT_CONFIG }
  if (args.flags.preset) {
    const p = PRESETS[args.flags.preset]
    if (!p) throw new UsageError(`unknown preset ${args.flags.preset} (see: qwell presets)`)
    cfg = { ...cfg, ...p }
  }
  if (args.flags.config) cfg = { ...cfg, ...JSON.parse(readFileSync(args.flags.config, 'utf8')) }
  for (const k of ['E', 'Lo', 'Ls', 'massExponent', 'precision', 'direction']) {
    if (args.flags[k] !== undefined) cfg[k] = args.flags[k]
  }
  if (args.flags.periodic) cfg.periodic = true
  if (args.blocks.length) cfg.blocks = args.blocks
  if (cfg.direction !== 'increase' && cfg.direction !== 'decrease') {
    throw new UsageError(`--direction must be increase or decrease`)
  }
  if (!PRECISION[cfg.precision]) throw new UsageError('--precision must be 1, 2 or 3')
  const clean = sanitiseConfig(cfg)
  if (!(clean.Ls > clean.Lo)) throw new UsageError('Ls must be greater than Lo')
  return clean
}

const physics = (c) => ({
  E: c.E,
  Lo: c.Lo,
  Ls: c.Ls,
  massExponent: c.massExponent,
  precision: c.precision,
  direction: c.direction,
  periodic: c.periodic,
  blocks: c.blocks,
})

const sig = (v) => (Number.isFinite(v) ? Number(v.toPrecision(10)).toString() : String(v))

function header(cfg, problem) {
  const blocks = problem.blocks.length
  return `qwell ${VERSION} · Lo = ${sig(cfg.Lo)}, Ls = ${sig(cfg.Ls)}, m = 10^${cfg.massExponent}, ${blocks} block${blocks === 1 ? '' : 's'}${cfg.periodic ? ', periodic' : ''}`
}

function stateReport(problem, st) {
  const o = st.obs
  const r = {
    n: st.n,
    E: st.E,
    nodes: st.nodes,
    meanX: o.meanX,
    deltaX: o.deltaX,
    meanT: o.meanT,
    meanV: o.meanV,
    forbidden: o.forbidden,
    psiMax: o.max,
    psiMin: o.min,
  }
  if (st.n === null) r.residual = st.residual
  if (st.n && isEmptyWell(problem)) r.analytic = analyticLevel(problem, st.n)
  return r
}

function printState(r) {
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
  for (const [k, v] of rows) console.log(`  ${k.padEnd(13)}${v}`)
}

function writeCsv(file, problem, st) {
  const lines = ['i,x,V,psi,psi2']
  for (let i = 0; i <= problem.total; i++) {
    const p = st.psi[i]
    lines.push(`${i},${(problem.Lo + i * problem.dx).toPrecision(10)},${problem.V[i]},${p.toExponential(10)},${(p * p).toExponential(10)}`)
  }
  writeFileSync(file, lines.join('\n') + '\n')
}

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

function openBrowser(url) {
  const cmd = process.platform === 'win32' ? 'cmd' : process.platform === 'darwin' ? 'open' : 'xdg-open'
  const args = process.platform === 'win32' ? ['/c', 'start', '', url] : [url]
  try {
    spawn(cmd, args, { stdio: 'ignore', detached: true }).unref()
  } catch {
    /* the URL is printed anyway */
  }
}

function serveWeb() {
  const root = join(HERE, '..', 'web')
  if (!existsSync(join(root, 'index.html'))) {
    console.error('qwell: the web app is not bundled in this install. Open https://bayramkotan.github.io/quantum/ instead.')
    return 1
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
    const url = `http://127.0.0.1:${server.address().port}/`
    console.log(`qwell web app: ${url}  (Ctrl+C to stop)`)
    openBrowser(url)
  })
  return null
}

export function main(argv) {
  let args
  try {
    args = parseArgs(argv)
  } catch (e) {
    console.error(`qwell: ${e.message}\nTry: qwell --help`)
    return 2
  }
  if (args.flags.help) {
    console.log(HELP)
    return 0
  }
  const cmd = args.command || 'levels'
  if (cmd === 'version') {
    console.log(`qwell ${VERSION}`)
    return 0
  }
  if (cmd === 'presets') {
    if (args.flags.json) console.log(JSON.stringify(PRESETS, null, 2))
    else for (const k of Object.keys(PRESETS)) console.log(`  ${k.padEnd(12)}${PRESET_NOTES[k] || ''}`)
    return 0
  }
  if (cmd === 'web') return serveWeb()
  if (!['levels', 'search', 'state', 'fixed'].includes(cmd)) {
    console.error(`qwell: unknown command ${cmd}\nTry: qwell --help`)
    return 2
  }

  let cfg
  try {
    cfg = buildConfig(args)
  } catch (e) {
    console.error(`qwell: ${e.message}`)
    return 2
  }
  const problem = problemFromConfig(cfg)
  const tol = toleranceFor(cfg.precision)

  if (cmd === 'levels') {
    const count = Math.max(1, Math.min(60, Math.round(args.flags.count ?? 10)))
    const levels = spectrum(problem, count, tol)
    const empty = isEmptyWell(problem)
    if (args.flags.json) {
      console.log(JSON.stringify({ version: VERSION, config: physics(cfg), levels: levels.map((l) => (empty ? { ...l, analytic: analyticLevel(problem, l.n) } : l)) }, null, 2))
      return 0
    }
    console.log(header(cfg, problem))
    console.log(`  ${'n'.padStart(3)}  ${'E'.padEnd(18)}${empty ? 'analytic' : ''}`)
    for (const l of levels) {
      console.log(`  ${String(l.n).padStart(3)}  ${sig(l.E).padEnd(18)}${empty ? sig(analyticLevel(problem, l.n)) : ''}`)
    }
    return 0
  }

  let st
  if (cmd === 'search') {
    st = searchFrom(problem, cfg.E, cfg.direction, tol)
    if (st.error === 'noLevelBelow') {
      console.error('qwell: there is no level below this energy; use --direction increase or a higher --energy')
      return 1
    }
    if (st.error === 'beyondResolution') {
      console.error(`qwell: level n = ${st.n} is beyond the grid resolution; lower --mass or --energy`)
      return 1
    }
  } else if (cmd === 'state') {
    const n = Math.round(args.flags.level ?? 1)
    if (n < 1) {
      console.error('qwell: --level must be 1 or more')
      return 2
    }
    st = eigenstate(problem, n, tol)
  } else {
    st = fixedEnergy(problem, cfg.E, Math.pow(10, -PRECISION[cfg.precision].phi1Exp))
  }
  if (args.flags.csv) writeCsv(args.flags.csv, problem, st)
  const report = stateReport(problem, st)
  if (args.flags.json) console.log(JSON.stringify({ version: VERSION, config: physics(cfg), state: report }, null, 2))
  else {
    console.log(header(cfg, problem))
    printState(report)
    if (args.flags.csv) console.log(`  written      ${args.flags.csv}`)
  }
  return 0
}
