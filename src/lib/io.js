import { DEFAULT_CONFIG } from '../presets.js'

const FORMAT = 'quantum-config'

/** Keeps only known keys with the right types, so a hand-edited or old file cannot break the app. */
export function sanitiseConfig(raw) {
  const out = { ...DEFAULT_CONFIG }
  if (!raw || typeof raw !== 'object') return out
  const num = (k) => {
    const v = Number(raw[k])
    if (Number.isFinite(v)) out[k] = v
  }
  ;['E', 'Lo', 'Ls', 'massExponent', 'levelCount'].forEach(num)
  if ([1, 2, 3].includes(Number(raw.precision))) out.precision = Number(raw.precision)
  if (['energy', 'phi1'].includes(raw.variable)) out.variable = raw.variable
  if (['increase', 'decrease'].includes(raw.direction)) out.direction = raw.direction
  if (['line', 'points'].includes(raw.drawMode)) out.drawMode = raw.drawMode
  if (['diagram', 'raw'].includes(raw.view)) out.view = raw.view
  ;['periodic', 'showPsi', 'showProb', 'showForbidden', 'showAll'].forEach((k) => {
    if (typeof raw[k] === 'boolean') out[k] = raw[k]
  })
  if (Array.isArray(raw.blocks)) {
    out.blocks = raw.blocks
      .filter((b) => b && typeof b === 'object')
      .map((b) => {
        const o = { v: Math.abs(Number(b.v)), x0: Number(b.x0), xs: Number(b.xs) }
        if (b.v2 !== undefined && b.v2 !== null && Number.isFinite(Number(b.v2))) o.v2 = Math.abs(Number(b.v2))
        return o
      })
      .filter((b) => [b.v, b.x0, b.xs].every(Number.isFinite))
      .slice(0, 256)
  }
  if (Array.isArray(raw.deltas)) {
    out.deltas = raw.deltas
      .filter((d) => d && typeof d === 'object')
      .map((d) => ({ s: Math.abs(Number(d.s)), x: Number(d.x) }))
      .filter((d) => Number.isFinite(d.s) && Number.isFinite(d.x))
      .slice(0, 64)
  }
  out.E = Math.abs(out.E)
  out.massExponent = Math.max(-10, Math.min(10, Math.round(out.massExponent)))
  out.levelCount = Math.max(4, Math.min(40, Math.round(out.levelCount)))
  return out
}

export function configToJson(config, version) {
  return JSON.stringify({ format: FORMAT, version, ...config }, null, 2)
}

export function configFromJson(text) {
  const raw = JSON.parse(text)
  if (raw.format && raw.format !== FORMAT) throw new Error('unknown format')
  return sanitiseConfig(raw)
}

/** URL hash ⇄ config, so a set-up can be shared as a link. */
export function configToHash(config) {
  const json = JSON.stringify(config)
  return '#s=' + btoa(unescape(encodeURIComponent(json)))
}

export function configFromHash(hash) {
  const m = /^#s=(.+)$/.exec(hash || '')
  if (!m) return null
  try {
    return sanitiseConfig(JSON.parse(decodeURIComponent(escape(atob(m[1])))))
  } catch {
    return null
  }
}

export function download(filename, data, type) {
  const blob = data instanceof Blob ? data : new Blob([data], { type })
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url
  a.download = filename
  document.body.appendChild(a)
  a.click()
  a.remove()
  setTimeout(() => URL.revokeObjectURL(url), 1000)
}

/** CSV with x, V(x), ψ(x), |ψ(x)|² for the displayed state — opens directly in Excel (the VB6 "Excel olarak kaydet"). */
export function stateToCsv(problem, state) {
  const rows = ['i,x,V,psi,psi2']
  for (let i = 0; i <= problem.total; i++) {
    const x = problem.Lo + i * problem.dx
    const p = state.psi[i]
    rows.push(`${i},${x.toPrecision(10)},${problem.V[i]},${p.toExponential(10)},${(p * p).toExponential(10)}`)
  }
  return rows.join('\n')
}

export const storage = {
  get(key, fallback) {
    try {
      const v = localStorage.getItem(key)
      return v === null ? fallback : JSON.parse(v)
    } catch {
      return fallback
    }
  },
  set(key, value) {
    try {
      localStorage.setItem(key, JSON.stringify(value))
    } catch {
      /* storage may be unavailable (private mode, sandbox) */
    }
  },
}
