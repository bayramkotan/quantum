import { useEffect, useState } from 'react'

function Cell({ value, onCommit, label, min }) {
  const [text, setText] = useState(String(value))
  useEffect(() => setText(String(value)), [value])
  const commit = () => {
    const v = Number(text.replace(',', '.'))
    if (Number.isFinite(v)) onCommit(min === 0 ? Math.abs(v) : v)
    else setText(String(value))
  }
  return (
    <input
      className="cell"
      inputMode="decimal"
      aria-label={label}
      value={text}
      onChange={(e) => setText(e.target.value)}
      onBlur={commit}
      onKeyDown={(e) => {
        if (e.key === 'Enter') e.currentTarget.blur()
        if (e.key === 'Escape') setText(String(value))
      }}
    />
  )
}

export default function PotentialTable({ blocks, Lo, Ls, onChange, strings }) {
  const update = (i, key, v) => onChange(blocks.map((b, j) => (j === i ? { ...b, [key]: v } : b)))
  const add = () => {
    const last = blocks[blocks.length - 1]
    const start = last ? Math.min(last.xs, Ls) : Lo + (Ls - Lo) * 0.4
    const width = (Ls - Lo) * 0.1
    const x0 = start >= Ls ? Lo + (Ls - Lo) * 0.4 : start
    onChange([...blocks, { v: 1, x0: +x0.toPrecision(6), xs: +Math.min(Ls, x0 + width).toPrecision(6) }])
  }
  return (
    <div className="ptable">
      {blocks.length === 0 ? (
        <p className="empty">{strings.noBlocks}</p>
      ) : (
        <table>
          <thead>
            <tr>
              <th scope="col">{strings.height}</th>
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
                    <Cell value={b.x0} label={`${strings.from} ${i + 1}`} onCommit={(v) => update(i, 'x0', v)} />
                  </td>
                  <td>
                    <Cell value={b.xs} label={`${strings.to} ${i + 1}`} onCommit={(v) => update(i, 'xs', v)} />
                  </td>
                  <td>
                    <button
                      type="button"
                      className="icon-btn"
                      aria-label={`${strings.removeBlock} ${i + 1}`}
                      onClick={() => onChange(blocks.filter((_, j) => j !== i))}
                    >
                      ×
                    </button>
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
    </div>
  )
}
