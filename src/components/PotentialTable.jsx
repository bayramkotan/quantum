import { useEffect, useState } from 'react'

function Cell({ value, onCommit, label, min, optional }) {
  const shown = value === undefined ? '' : String(value)
  const [text, setText] = useState(shown)
  useEffect(() => setText(shown), [shown])
  const commit = () => {
    if (optional && text.trim() === '') {
      if (value !== undefined) onCommit(undefined)
      return
    }
    const v = Number(text.replace(',', '.'))
    if (Number.isFinite(v)) onCommit(min === 0 ? Math.abs(v) : v)
    else setText(shown)
  }
  return (
    <input
      className="cell"
      inputMode="decimal"
      aria-label={label}
      placeholder={optional ? '—' : undefined}
      value={text}
      onChange={(e) => setText(e.target.value)}
      onBlur={commit}
      onKeyDown={(e) => {
        if (e.key === 'Enter') e.currentTarget.blur()
        if (e.key === 'Escape') setText(shown)
      }}
    />
  )
}

function RemoveButton({ label, onClick }) {
  return (
    <button type="button" className="icon-btn" aria-label={label} onClick={onClick}>
      ×
    </button>
  )
}

export default function PotentialTable({ blocks, deltas = [], Lo, Ls, onChange, onDeltas, strings }) {
  const update = (i, key, v) =>
    onChange(
      blocks.map((b, j) => {
        if (j !== i) return b
        const next = { ...b, [key]: v }
        if (v === undefined) delete next[key]
        return next
      }),
    )
  const add = () => {
    const last = blocks[blocks.length - 1]
    const start = last ? Math.min(last.xs, Ls) : Lo + (Ls - Lo) * 0.4
    const width = (Ls - Lo) * 0.1
    const x0 = start >= Ls ? Lo + (Ls - Lo) * 0.4 : start
    onChange([...blocks, { v: 1, x0: +x0.toPrecision(6), xs: +Math.min(Ls, x0 + width).toPrecision(6) }])
  }
  const updateDelta = (i, key, v) => onDeltas(deltas.map((d, j) => (j === i ? { ...d, [key]: v } : d)))
  const addDelta = () => onDeltas([...deltas, { s: 1, x: +(Lo + (Ls - Lo) / 2).toPrecision(6) }])
  return (
    <div className="ptable">
      {blocks.length === 0 ? (
        <p className="empty">{strings.noBlocks}</p>
      ) : (
        <table>
          <thead>
            <tr>
              <th scope="col">{strings.height}</th>
              <th scope="col" title={strings.rampHint}>
                {strings.rampEnd}
              </th>
              <th scope="col">{strings.from}</th>
              <th scope="col">{strings.to}</th>
              <th aria-hidden="true" />
            </tr>
          </thead>
          <tbody>
            {blocks.map((b, i) => {
              const bad = !(b.xs > b.x0) || b.xs <= Lo || b.x0 >= Ls
              return (
                <tr key={i} className={bad ? 'is-bad' : ''} title={bad ? strings.badBlock : undefined}>
                  <td>
                    <Cell value={b.v} min={0} label={`${strings.height} ${i + 1}`} onCommit={(v) => update(i, 'v', v)} />
                  </td>
                  <td>
                    <Cell value={b.v2} min={0} optional label={`${strings.rampEnd} ${i + 1}`} onCommit={(v) => update(i, 'v2', v)} />
                  </td>
                  <td>
                    <Cell value={b.x0} label={`${strings.from} ${i + 1}`} onCommit={(v) => update(i, 'x0', v)} />
                  </td>
                  <td>
                    <Cell value={b.xs} label={`${strings.to} ${i + 1}`} onCommit={(v) => update(i, 'xs', v)} />
                  </td>
                  <td>
                    <RemoveButton label={`${strings.removeBlock} ${i + 1}`} onClick={() => onChange(blocks.filter((_, j) => j !== i))} />
                  </td>
                </tr>
              )
            })}
          </tbody>
        </table>
      )}
      <div className="row-actions">
        <button type="button" className="btn" onClick={add}>
          {strings.addBlock}
        </button>
        {blocks.length > 0 && (
          <button type="button" className="btn btn-quiet" onClick={() => onChange([])}>
            {strings.clearBlocks}
          </button>
        )}
      </div>

      <h3 className="ptable-sub">{strings.deltas}</h3>
      {deltas.length === 0 ? (
        <p className="empty">{strings.noDeltas}</p>
      ) : (
        <table>
          <thead>
            <tr>
              <th scope="col">{strings.deltaStrength}</th>
              <th scope="col">{strings.deltaAt}</th>
              <th aria-hidden="true" />
            </tr>
          </thead>
          <tbody>
            {deltas.map((d, i) => {
              const bad = !(d.x > Lo && d.x < Ls)
              return (
                <tr key={i} className={bad ? 'is-bad' : ''} title={bad ? strings.badBlock : undefined}>
                  <td>
                    <Cell value={d.s} min={0} label={`${strings.deltaStrength} ${i + 1}`} onCommit={(v) => updateDelta(i, 's', v)} />
                  </td>
                  <td>
                    <Cell value={d.x} label={`${strings.deltaAt} ${i + 1}`} onCommit={(v) => updateDelta(i, 'x', v)} />
                  </td>
                  <td>
                    <RemoveButton label={`${strings.removeDelta} ${i + 1}`} onClick={() => onDeltas(deltas.filter((_, j) => j !== i))} />
                  </td>
                </tr>
              )
            })}
          </tbody>
        </table>
      )}
      <div className="row-actions">
        <button type="button" className="btn" onClick={addDelta}>
          {strings.addDelta}
        </button>
      </div>
    </div>
  )
}
