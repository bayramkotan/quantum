import { forwardRef, useEffect, useImperativeHandle, useRef, useState } from 'react'

export const PLOT_HEIGHT = 460
export const DRAW_SLICES = 100
export const PAD = { top: 20, bottom: 40, left: 74, right: 24 }
const WALL = 12

/** Energy → pixel row, shared with the level ladder so both columns line up. */
export function energyToY(E, yMin, yMax, height = PLOT_HEIGHT) {
  return PAD.top + ((yMax - E) / (yMax - yMin)) * (height - PAD.top - PAD.bottom)
}

function niceTicks(min, max, count = 6) {
  const span = max - min
  if (!(span > 0)) return [min]
  const raw = span / count
  const mag = Math.pow(10, Math.floor(Math.log10(raw)))
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw) || 10 * mag
  const out = []
  for (let v = Math.ceil(min / step) * step; v <= max + step * 1e-9; v += step) out.push(+v.toPrecision(12))
  return out
}

export function fmt(v, digits = 4) {
  if (!Number.isFinite(v)) return '—'
  const a = Math.abs(v)
  if (a !== 0 && (a < 1e-3 || a >= 1e5)) return v.toExponential(digits - 1).replace('e', '×10^')
  return (+v.toPrecision(digits + 2)).toString()
}

function readColors() {
  const s = getComputedStyle(document.documentElement)
  const c = (n) => s.getPropertyValue(n).trim()
  return {
    paper: c('--paper'),
    gridMinor: c('--grid-minor'),
    gridMajor: c('--grid-major'),
    ink: c('--ink'),
    inkSoft: c('--ink-soft'),
    psi: c('--psi'),
    prob: c('--prob'),
    probFill: c('--prob-fill'),
    hatch: c('--hatch'),
    forbidden: c('--forbidden'),
    level: c('--level'),
    font: c('--font-math'),
    ui: c('--font-ui'),
  }
}

function hatchPattern(ctx, color, spacing, dpr, dense = false) {
  const size = Math.round(spacing * dpr)
  const c = document.createElement('canvas')
  c.width = c.height = size
  const g = c.getContext('2d')
  g.strokeStyle = color
  g.lineWidth = (dense ? 1.4 : 1) * dpr
  g.beginPath()
  g.moveTo(-size / 2, size)
  g.lineTo(size, -size / 2)
  g.moveTo(0, size * 1.5)
  g.lineTo(size * 1.5, 0)
  g.moveTo(-size, size)
  g.lineTo(size, -size)
  g.stroke()
  return ctx.createPattern(c, 'repeat')
}

const Plot = forwardRef(function Plot(
  { problem, state, others, evolution, config, yMin, yMax, theme, strings, drawing, onDraw },
  ref,
) {
  const [draft, setDraft] = useState(null)
  const lastSlice = useRef(null)
  const wrapRef = useRef(null)
  const canvasRef = useRef(null)
  const [width, setWidth] = useState(800)
  const [hover, setHover] = useState(null)
  const [fontsReady, setFontsReady] = useState(0)

  useEffect(() => {
    if (document.fonts && document.fonts.ready) document.fonts.ready.then(() => setFontsReady((k) => k + 1))
  }, [])

  useImperativeHandle(ref, () => ({ canvas: () => canvasRef.current }))

  useEffect(() => {
    const el = wrapRef.current
    if (!el) return undefined
    const ro = new ResizeObserver(([entry]) => setWidth(Math.max(200, Math.floor(entry.contentRect.width))))
    ro.observe(el)
    return () => ro.disconnect()
  }, [])

  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas || !problem) return
    const dpr = window.devicePixelRatio || 1
    const W = width
    const H = PLOT_HEIGHT
    canvas.width = Math.round(W * dpr)
    canvas.height = Math.round(H * dpr)
    canvas.style.width = W + 'px'
    canvas.style.height = H + 'px'
    const ctx = canvas.getContext('2d')
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0)
    const col = readColors()

    const { Lo, Ls, N, dx, V } = problem
    const x0 = PAD.left
    const x1 = W - PAD.right
    const yTop = PAD.top
    const yBot = H - PAD.bottom
    const toX = (x) => x0 + ((x - Lo) / (Ls - Lo)) * (x1 - x0)
    const raw = config.view === 'raw'

    // Ranges: energy axis in diagram view, ψ axis in raw view.
    let psiRange = 1
    if (raw) {
      let pk = 0
      const src = evolution ? evolution.re : state ? state.psi : null
      if (src) for (let i = 0; i <= N; i++) pk = Math.max(pk, Math.abs(src[i]))
      if (evolution) for (let i = 0; i <= N; i++) pk = Math.max(pk, evolution.prob[i])
      psiRange = (pk || 1) * 1.18
    }
    const rawMin = -psiRange
    const rawMax = psiRange
    const toY = raw
      ? (v) => yTop + ((rawMax - v) / (rawMax - rawMin)) * (yBot - yTop)
      : (E) => energyToY(E, yMin, yMax, H)
    const vToY = raw
      ? (v) => toY((v / Math.max(problem.vMax, 1e-12)) * psiRange * 0.85)
      : toY

    // Paper and graph grid
    ctx.fillStyle = col.paper
    ctx.fillRect(0, 0, W, H)
    ctx.lineWidth = 1
    for (let gx = x0, k = 0; gx <= x1 + 0.5; gx += 8, k++) {
      ctx.strokeStyle = k % 5 === 0 ? col.gridMajor : col.gridMinor
      ctx.beginPath()
      ctx.moveTo(Math.round(gx) + 0.5, yTop)
      ctx.lineTo(Math.round(gx) + 0.5, yBot)
      ctx.stroke()
    }
    for (let gy = yBot, k = 0; gy >= yTop - 0.5; gy -= 8, k++) {
      ctx.strokeStyle = k % 5 === 0 ? col.gridMajor : col.gridMinor
      ctx.beginPath()
      ctx.moveTo(x0, Math.round(gy) + 0.5)
      ctx.lineTo(x1, Math.round(gy) + 0.5)
      ctx.stroke()
    }

    const sel = state
    const Esel = sel ? sel.E : null

    // Classically forbidden region for the shown state
    if (sel && config.showForbidden) {
      ctx.fillStyle = col.forbidden
      let start = null
      for (let i = 0; i <= N; i++) {
        const inside = V[i] > Esel
        if (inside && start === null) start = i
        if ((!inside || i === N) && start !== null) {
          const a = toX(Lo + start * dx)
          const b = toX(Lo + (inside ? i : i - 1) * dx)
          ctx.fillRect(a, yTop, b - a, yBot - yTop)
          start = null
        }
      }
    }

    // Potential blocks: textbook cross-hatching under the V(x) profile
    const baseY = vToY(0)
    ctx.save()
    ctx.beginPath()
    ctx.rect(x0, yTop, x1 - x0, yBot - yTop)
    ctx.clip()
    ctx.beginPath()
    ctx.moveTo(toX(Lo), baseY)
    let prevV = V[0]
    ctx.lineTo(toX(Lo), vToY(prevV))
    for (let i = 1; i <= N; i++) {
      if (V[i] !== prevV) {
        const x = toX(Lo + i * dx)
        ctx.lineTo(x, vToY(prevV))
        ctx.lineTo(x, vToY(V[i]))
        prevV = V[i]
      }
    }
    ctx.lineTo(toX(Ls), vToY(prevV))
    ctx.lineTo(toX(Ls), baseY)
    ctx.closePath()
    ctx.fillStyle = hatchPattern(ctx, col.hatch, 7, dpr)
    ctx.fill()
    ctx.strokeStyle = col.ink
    ctx.lineWidth = 1.6
    ctx.stroke()
    ctx.restore()

    // Delta spikes: an arrow up to the top of the plot, labelled with the strength
    if (problem.deltas && problem.deltas.length) {
      ctx.save()
      ctx.strokeStyle = col.ink
      ctx.fillStyle = col.ink
      ctx.lineWidth = 1.6
      ctx.font = `italic 13px ${col.font}`
      ctx.textAlign = 'left'
      ctx.textBaseline = 'top'
      for (const d of problem.deltas) {
        if (!(d.x > Lo && d.x < Ls)) continue
        const px = Math.round(toX(d.x)) + 0.5
        const tip = yTop + 6
        ctx.beginPath()
        ctx.moveTo(px, baseY)
        ctx.lineTo(px, tip + 7)
        ctx.stroke()
        ctx.beginPath()
        ctx.moveTo(px, tip)
        ctx.lineTo(px - 4.5, tip + 9)
        ctx.lineTo(px + 4.5, tip + 9)
        ctx.closePath()
        ctx.fill()
        ctx.fillText(`${fmt(d.s, 3)} δ`, px + 6, tip + 2)
      }
      ctx.restore()
    }

    // Infinite walls
    ctx.fillStyle = hatchPattern(ctx, col.ink, 5, dpr, true)
    ctx.fillRect(x0 - WALL, yTop, WALL, yBot - yTop)
    ctx.fillRect(x1, yTop, WALL, yBot - yTop)
    ctx.strokeStyle = col.ink
    ctx.lineWidth = 2
    ctx.beginPath()
    ctx.moveTo(x0, yTop)
    ctx.lineTo(x0, yBot)
    ctx.moveTo(x1, yTop)
    ctx.lineTo(x1, yBot)
    ctx.stroke()

    // Zero line
    ctx.strokeStyle = col.inkSoft
    ctx.lineWidth = 1
    ctx.beginPath()
    ctx.moveTo(x0, Math.round(raw ? toY(0) : baseY) + 0.5)
    ctx.lineTo(x1, Math.round(raw ? toY(0) : baseY) + 0.5)
    ctx.stroke()

    // Axes labels
    ctx.fillStyle = col.inkSoft
    ctx.font = `13px ${col.font}`
    ctx.textAlign = 'center'
    ctx.textBaseline = 'top'
    for (const t of niceTicks(Lo, Ls, Math.max(4, Math.floor((x1 - x0) / 90)))) {
      const px = toX(t)
      ctx.fillText(fmt(t, 3), px, yBot + 8)
      ctx.fillRect(px - 0.5, yBot, 1, 5)
    }
    ctx.textAlign = 'right'
    ctx.textBaseline = 'middle'
    const yTicks = raw ? niceTicks(rawMin, rawMax, 6) : niceTicks(yMin, yMax, 7)
    for (const t of yTicks) {
      const py = toY(t)
      if (py < yTop - 1 || py > yBot + 1) continue
      ctx.fillText(fmt(t, 3), x0 - WALL - 8, py)
    }
    ctx.font = `italic 15px ${col.font}`
    ctx.textAlign = 'left'
    ctx.textBaseline = 'top'
    ctx.fillText(raw ? 'ψ(x)' : 'E', 8, 4)
    ctx.textAlign = 'right'
    ctx.textBaseline = 'bottom'
    ctx.fillText('x', W - 4, H - 4)

    // User energy (the search start)
    if (!raw && Number.isFinite(config.E) && config.E <= yMax) {
      const py = Math.round(toY(config.E)) + 0.5
      ctx.save()
      ctx.setLineDash([2, 4])
      ctx.strokeStyle = col.inkSoft
      ctx.beginPath()
      ctx.moveTo(x0, py)
      ctx.lineTo(x1, py)
      ctx.stroke()
      ctx.restore()
    }

    ctx.save()
    ctx.beginPath()
    ctx.rect(x0, yTop, x1 - x0, yBot - yTop)
    ctx.clip()

    const span = raw ? rawMax - rawMin : yMax - yMin
    const step = Math.max(1, Math.floor(N / ((x1 - x0) * 2)))

    const drawState = (st, { faint = false } = {}) => {
      let peak = 0
      for (let i = 0; i <= N; i++) peak = Math.max(peak, Math.abs(st.psi[i]))
      if (!(peak > 0)) return
      const base = raw ? 0 : st.E
      const ampPsi = raw ? 1 : (0.085 * span) / peak
      const ampProb = raw ? 1 : (0.15 * span) / (peak * peak)

      if (!raw) {
        ctx.strokeStyle = faint ? col.gridMajor : col.level
        ctx.lineWidth = 1
        ctx.beginPath()
        ctx.moveTo(x0, Math.round(toY(base)) + 0.5)
        ctx.lineTo(x1, Math.round(toY(base)) + 0.5)
        ctx.stroke()
      }
      if (config.showProb && !faint) {
        ctx.beginPath()
        ctx.moveTo(toX(Lo), toY(base))
        for (let i = 0; i <= N; i += step) ctx.lineTo(toX(Lo + i * dx), toY(base + st.psi[i] * st.psi[i] * ampProb))
        ctx.lineTo(toX(Ls), toY(base))
        ctx.closePath()
        ctx.fillStyle = col.probFill
        ctx.fill()
        ctx.strokeStyle = col.prob
        ctx.lineWidth = 1.2
        ctx.stroke()
      }
      if (config.showPsi) {
        ctx.strokeStyle = faint ? col.inkSoft : col.psi
        ctx.fillStyle = col.psi
        ctx.lineWidth = faint ? 1 : 2.2
        if (config.drawMode === 'points' && !faint) {
          const dot = Math.max(step * 6, Math.floor(N / 220))
          for (let i = 0; i <= N; i += dot) {
            ctx.beginPath()
            ctx.arc(toX(Lo + i * dx), toY(base + st.psi[i] * ampPsi), 2, 0, Math.PI * 2)
            ctx.fill()
          }
        } else {
          ctx.beginPath()
          for (let i = 0; i <= N; i += step) {
            const px = toX(Lo + i * dx)
            const py = toY(base + st.psi[i] * ampPsi)
            if (i === 0) ctx.moveTo(px, py)
            else ctx.lineTo(px, py)
          }
          ctx.lineTo(toX(Ls), toY(base + st.psi[N] * ampPsi))
          ctx.stroke()
        }
      }
    }

    if (!raw && others) for (const o of others) drawState(o, { faint: true })

    if (evolution) {
      const { prob, re, base } = evolution
      let pk = 0
      for (let i = 0; i <= N; i++) pk = Math.max(pk, Math.abs(re[i]), Math.sqrt(prob[i]))
      const amp = raw ? 1 : (0.1 * span) / (pk || 1)
      const ampP = raw ? 1 : (0.18 * span) / ((pk || 1) * (pk || 1))
      const b = raw ? 0 : base
      ctx.beginPath()
      ctx.moveTo(toX(Lo), toY(b))
      for (let i = 0; i <= N; i += step) ctx.lineTo(toX(Lo + i * dx), toY(b + prob[i] * ampP))
      ctx.lineTo(toX(Ls), toY(b))
      ctx.closePath()
      ctx.fillStyle = col.probFill
      ctx.fill()
      ctx.strokeStyle = col.prob
      ctx.lineWidth = 1.4
      ctx.stroke()
      if (config.showPsi) {
        ctx.strokeStyle = col.psi
        ctx.lineWidth = 1.6
        ctx.beginPath()
        for (let i = 0; i <= N; i += step) {
          const px = toX(Lo + i * dx)
          const py = toY(b + re[i] * amp)
          if (i === 0) ctx.moveTo(px, py)
          else ctx.lineTo(px, py)
        }
        ctx.stroke()
      }
    } else if (sel) {
      drawState(sel)
    }

    // Hand-drawn profile while the pointer is down
    if (draft) {
      ctx.save()
      ctx.strokeStyle = col.ink
      ctx.lineWidth = 2
      ctx.setLineDash([5, 4])
      ctx.beginPath()
      const n = draft.length
      for (let k = 0; k < n; k++) {
        const a = x0 + ((x1 - x0) * k) / n
        const b = x0 + ((x1 - x0) * (k + 1)) / n
        const py = toY(draft[k])
        if (k === 0) ctx.moveTo(a, py)
        else ctx.lineTo(a, py)
        ctx.lineTo(b, py)
      }
      ctx.stroke()
      ctx.restore()
    }
    ctx.restore()

    // Hover read-out
    if (hover && hover.x >= x0 && hover.x <= x1) {
      const xv = Lo + ((hover.x - x0) / (x1 - x0)) * (Ls - Lo)
      const i = Math.max(0, Math.min(N, Math.round((xv - Lo) / dx)))
      ctx.strokeStyle = col.ink
      ctx.globalAlpha = 0.35
      ctx.beginPath()
      ctx.moveTo(Math.round(hover.x) + 0.5, yTop)
      ctx.lineTo(Math.round(hover.x) + 0.5, yBot)
      ctx.stroke()
      ctx.globalAlpha = 1
      const lines = [`x = ${fmt(xv, 4)}`, `V = ${fmt(V[i], 4)}`]
      if (evolution) lines.push(`|Ψ|² = ${fmt(evolution.prob[i], 4)}`)
      else if (sel) lines.push(`ψ = ${fmt(sel.psi[i], 4)}`, `|ψ|² = ${fmt(sel.psi[i] * sel.psi[i], 4)}`)
      ctx.font = `13px ${col.font}`
      const boxW = Math.max(...lines.map((l) => ctx.measureText(l).width)) + 18
      const boxH = lines.length * 18 + 10
      let bx = hover.x + 12
      if (bx + boxW > x1) bx = hover.x - 12 - boxW
      const by = yTop + 8
      ctx.fillStyle = col.paper
      ctx.strokeStyle = col.ink
      ctx.lineWidth = 1
      ctx.fillRect(bx, by, boxW, boxH)
      ctx.strokeRect(bx + 0.5, by + 0.5, boxW - 1, boxH - 1)
      ctx.fillStyle = col.ink
      ctx.textAlign = 'left'
      ctx.textBaseline = 'top'
      lines.forEach((l, k) => ctx.fillText(l, bx + 9, by + 7 + k * 18))
    }
  }, [problem, state, others, evolution, config, yMin, yMax, width, hover, theme, fontsReady, draft])

  // Hand drawing: the pointer sets one height per slice across the well.
  const geometry = (e) => {
    const r = e.currentTarget.getBoundingClientRect()
    const px = e.clientX - r.left
    const py = e.clientY - r.top
    const x0 = PAD.left
    const x1 = width - PAD.right
    const yTop = PAD.top
    const yBot = PLOT_HEIGHT - PAD.bottom
    const k = Math.max(0, Math.min(DRAW_SLICES - 1, Math.floor(((px - x0) / (x1 - x0)) * DRAW_SLICES)))
    const v = Math.max(0, Math.min(yMax, yMax - ((py - yTop) / (yBot - yTop)) * (yMax - yMin)))
    return { k, v }
  }
  const paint = (slices, k, v) => {
    const prev = lastSlice.current
    if (prev && prev.k !== k) {
      const dir = k > prev.k ? 1 : -1
      for (let j = prev.k; j !== k; j += dir) slices[j] = prev.v + ((v - prev.v) * (j - prev.k)) / (k - prev.k)
    }
    slices[k] = v
    lastSlice.current = { k, v }
  }
  const onPointerDown = (e) => {
    if (!drawing || !problem) return
    e.currentTarget.setPointerCapture(e.pointerId)
    const slices = new Float64Array(DRAW_SLICES)
    for (let k = 0; k < DRAW_SLICES; k++) {
      const i = Math.min(problem.N, Math.floor(((k + 0.5) * problem.N) / DRAW_SLICES))
      slices[k] = problem.V[i]
    }
    lastSlice.current = null
    const { k, v } = geometry(e)
    paint(slices, k, v)
    setDraft(slices)
  }
  const onPointerMove = (e) => {
    if (drawing && draft) {
      const next = Float64Array.from(draft)
      const { k, v } = geometry(e)
      paint(next, k, v)
      setDraft(next)
      return
    }
    const r = e.currentTarget.getBoundingClientRect()
    setHover({ x: e.clientX - r.left, y: e.clientY - r.top })
  }
  const onPointerUp = () => {
    if (!draft) return
    const out = Array.from(draft)
    setDraft(null)
    lastSlice.current = null
    if (onDraw) onDraw(out)
  }

  return (
    <div className="plot" ref={wrapRef}>
      <canvas
        ref={canvasRef}
        role="img"
        aria-label={strings.subtitle}
        className={drawing ? 'is-drawing' : undefined}
        onPointerDown={onPointerDown}
        onPointerMove={onPointerMove}
        onPointerUp={onPointerUp}
        onPointerCancel={onPointerUp}
        onPointerLeave={() => !draft && setHover(null)}
      />
    </div>
  )
})

export default Plot
