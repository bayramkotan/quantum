import { useEffect, useRef, useState } from 'react'
import { fmt } from './Plot.jsx'

const H = 190
const PAD = { top: 12, right: 16, bottom: 30, left: 44 }

function ticks(max, count) {
  const raw = max / count
  const mag = Math.pow(10, Math.floor(Math.log10(raw)))
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => s >= raw) || 10 * mag
  const out = []
  for (let v = 0; v <= max + step * 1e-9; v += step) out.push(+v.toPrecision(12))
  return out
}

/** T(E) and R(E) on graph paper, with the chosen energy marked. */
export default function ScatterChart({ points, E, strings }) {
  const ref = useRef(null)
  const [W, setW] = useState(640)
  useEffect(() => {
    const el = ref.current
    if (!el) return undefined
    const ro = new ResizeObserver(([entry]) => setW(Math.max(260, Math.floor(entry.contentRect.width))))
    ro.observe(el)
    return () => ro.disconnect()
  }, [])
  const x0 = PAD.left
  const x1 = W - PAD.right
  const y0 = PAD.top
  const y1 = H - PAD.bottom
  const eMax = points && points.length ? points[points.length - 1].E : 1
  const X = (e) => x0 + (e / eMax) * (x1 - x0)
  const Y = (v) => y1 - v * (y1 - y0)
  const path = (key) =>
    points
      ? points
          .filter((p) => Number.isFinite(p[key]))
          .map((p, k) => `${k ? 'L' : 'M'}${X(p.E).toFixed(1)},${Y(Math.max(0, Math.min(1, p[key]))).toFixed(1)}`)
          .join('')
      : ''
  const grid = []
  for (let gx = x0; gx <= x1 + 0.5; gx += 8) grid.push(<line key={`gx${gx}`} x1={gx} x2={gx} y1={y0} y2={y1} className={(gx - x0) % 40 === 0 ? 'sc-major' : 'sc-minor'} />)
  for (let gy = y1, k = 0; gy >= y0 - 0.5; gy -= 8, k++) grid.push(<line key={`gy${k}`} x1={x0} x2={x1} y1={gy} y2={gy} className={k % 5 === 0 ? 'sc-major' : 'sc-minor'} />)
  return (
    <div className="scatter-chart" ref={ref}>
      <svg width={W} height={H} viewBox={`0 0 ${W} ${H}`} role="img" aria-label={strings.scattering}>
        <rect x={x0} y={y0} width={x1 - x0} height={y1 - y0} className="sc-paper" />
        {grid}
        <path d={path('R')} className="sc-r" />
        <path d={path('T')} className="sc-t" />
        {Number.isFinite(E) && E > 0 && E <= eMax && <line x1={X(E)} x2={X(E)} y1={y0} y2={y1} className="sc-e" />}
        <line x1={x0} x2={x1} y1={y1} y2={y1} className="sc-axis" />
        <line x1={x0} x2={x0} y1={y0} y2={y1} className="sc-axis" />
        {[0, 0.5, 1].map((v) => (
          <text key={v} x={x0 - 8} y={Y(v)} className="sc-tick" textAnchor="end" dominantBaseline="middle">
            {v}
          </text>
        ))}
        {ticks(eMax, Math.max(3, Math.floor((x1 - x0) / 90))).map((t) => (
          <text key={t} x={X(t)} y={y1 + 16} className="sc-tick" textAnchor="middle">
            {fmt(t, 3)}
          </text>
        ))}
        <text x={x1} y={H - 2} className="sc-label" textAnchor="end">
          E
        </text>
      </svg>
      <p className="sc-legend">
        <span className="sc-key sc-key-t" /> {strings.transmitted}
        <span className="sc-key sc-key-r" /> {strings.reflected}
        {!points && <span className="sc-wait"> · {strings.computing}</span>}
      </p>
    </div>
  )
}
