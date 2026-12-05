import { useEffect, useRef, useState } from 'react'

const ROW = 26
const VIEW = 420

/** The VB6 phi viewer: every grid value, split into 0–9999 and the 200 points past Ls. Virtualised. */
export default function PhiTable({ problem, state, onClose, strings }) {
  const [range, setRange] = useState('main')
  const [scroll, setScroll] = useState(0)
  const dialogRef = useRef(null)
  const listRef = useRef(null)
  const start = range === 'main' ? 0 : problem.N
  const count = range === 'main' ? problem.N : problem.total - problem.N

  useEffect(() => {
    const d = dialogRef.current
    if (d && !d.open) d.showModal()
  }, [])
  useEffect(() => {
    if (listRef.current) listRef.current.scrollTop = 0
    setScroll(0)
  }, [range])

  const first = Math.max(0, Math.floor(scroll / ROW) - 5)
  const last = Math.min(count, first + Math.ceil(VIEW / ROW) + 10)
  const rows = []
  for (let k = first; k < last; k++) {
    const i = start + k
    const x = problem.Lo + i * problem.dx
    rows.push(
      <div className="phi-row" key={i} style={{ top: k * ROW }}>
        <span>{i}</span>
        <span>{x.toFixed(4)}</span>
        <span>{state.psi[i].toExponential(8)}</span>
      </div>,
    )
  }

  return (
    <dialog ref={dialogRef} className="dialog" onClose={onClose} onCancel={onClose}>
      <header className="dialog-head">
        <h2>{strings.phiTable}</h2>
        <div className="seg" role="tablist">
          <button type="button" role="tab" aria-selected={range === 'main'} onClick={() => setRange('main')}>
            {strings.phiRangeMain}
          </button>
          <button type="button" role="tab" aria-selected={range === 'ext'} onClick={() => setRange('ext')}>
            {strings.phiRangeExt}
          </button>
        </div>
      </header>
      {range === 'ext' && <p className="hint">{strings.phiRangeHint}</p>}
      <div className="phi-head">
        <span>{strings.index}</span>
        <span>x</span>
        <span>ψ</span>
      </div>
      <div className="phi-list" ref={listRef} style={{ height: VIEW }} onScroll={(e) => setScroll(e.currentTarget.scrollTop)}>
        <div style={{ height: count * ROW, position: 'relative' }}>{rows}</div>
      </div>
      <footer className="dialog-foot">
        <button type="button" className="btn" onClick={() => dialogRef.current.close()}>
          {strings.close}
        </button>
      </footer>
    </dialog>
  )
}
