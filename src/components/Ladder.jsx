import { PLOT_HEIGHT, energyToY, fmt } from './Plot.jsx'

const LINE_X0 = 22
const LINE_X1 = 78
const CROWDED = 7

/**
 * Energy-level diagram drawn on the same energy scale as the plot, so each rung
 * sits exactly at the height of its wavefunction's baseline. Nearly degenerate
 * levels (closer than a few pixels) are drawn side by side so each stays clickable.
 */
export default function Ladder({ levels, selected, superposition, yMin, yMax, onPick, strings }) {
  const W = 150
  const rungs = [...levels]
    .sort((a, b) => a.E - b.E)
    .map((l) => ({ ...l, y: energyToY(l.E, yMin, yMax) }))
    .filter((r) => r.y >= 4 && r.y <= PLOT_HEIGHT - 4)

  // Group crowded rungs into clusters.
  const clusters = []
  for (const r of rungs) {
    const last = clusters[clusters.length - 1]
    if (last && Math.abs(last[last.length - 1].y - r.y) < CROWDED) last.push(r)
    else clusters.push([r])
  }

  let lastLabelY = Infinity
  const items = []
  for (const cl of clusters) {
    const k = cl.length
    const seg = (LINE_X1 - LINE_X0 - (k - 1) * 3) / k
    cl.forEach((r, j) => {
      const x1 = k === 1 ? LINE_X0 : LINE_X0 + j * (seg + 3)
      const x2 = k === 1 ? LINE_X1 : x1 + seg
      const isSel = r.n === selected
      const inSup = superposition.includes(r.n)
      const labelHere = j === k - 1 || isSel
      const showLabel = labelHere && (isSel || lastLabelY - r.y >= 13)
      if (showLabel) lastLabelY = r.y
      const label = k > 1 && j === k - 1 && !isSel ? `${cl[0].n}–${r.n}` : String(r.n)
      items.push(
        <g
          key={r.n}
          className={`rung${isSel ? ' is-selected' : ''}${inSup ? ' is-super' : ''}`}
          role="option"
          aria-selected={isSel}
          aria-label={`n = ${r.n}, E = ${fmt(r.E, 6)}`}
          onClick={(e) => onPick(r.n, e.shiftKey)}
        >
          <title>{`n = ${r.n}   E = ${fmt(r.E, 8)}`}</title>
          <rect x={x1 - 1} y={r.y - 5} width={x2 - x1 + 2} height="10" fill="transparent" />
          <line x1={x1} x2={x2} y1={r.y} y2={r.y} />
          {inSup && <circle cx={k === 1 ? 14 : (x1 + x2) / 2} cy={r.y - (k === 1 ? 0 : 5)} r="3" />}
          {showLabel && (
            <>
              <text className="rung-n" x="84" y={r.y} dominantBaseline="middle">
                {isSel ? r.n : label}
              </text>
              <text className="rung-e" x={W - 4} y={r.y} dominantBaseline="middle" textAnchor="end">
                {fmt(r.E, 3)}
              </text>
            </>
          )}
        </g>,
      )
    })
  }

  return (
    <div className="ladder">
      <svg width={W} height={PLOT_HEIGHT} role="listbox" aria-label={strings.levels}>
        <line className="ladder-axis" x1="30" x2="30" y1={energyToY(yMax, yMin, yMax)} y2={energyToY(yMin, yMin, yMax)} />
        {items}
      </svg>
      <p className="ladder-hint">{strings.ladderHint}</p>
    </div>
  )
}
