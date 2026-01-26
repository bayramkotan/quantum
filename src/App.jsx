import { useState, useRef, useEffect, useCallback } from 'react'
import './App.css'

function App() {
  // Input parameters
  const [energy, setEnergy] = useState('')
  const [xStart, setXStart] = useState('')
  const [xEnd, setXEnd] = useState('')
  const [massExponent, setMassExponent] = useState(0)
  
  // Options
  const [variable, setVariable] = useState('energy')
  const [changeMode, setChangeMode] = useState('increase')
  const [precision, setPrecision] = useState(2)
  const [drawMode, setDrawMode] = useState('line')
  
  // Potentials
  const [potentials, setPotentials] = useState([])
  const [showPotentialModal, setShowPotentialModal] = useState(false)
  const [newPotential, setNewPotential] = useState({ v: '', x0: '', xs: '' })
  
  // Phi modal
  const [showPhiModal, setShowPhiModal] = useState(false)
  const [phiViewRange, setPhiViewRange] = useState('main')
  
  // Results
  const [phi, setPhi] = useState(new Array(10200).fill(0))
  const [results, setResults] = useState({
    realEnergy: '',
    realPhi1: '',
    phiMax: '',
    phiMin: '',
    phiMaxValue: '',
    energyLevel: ''
  })
  const [statusMessage, setStatusMessage] = useState('')
  const [statusType, setStatusType] = useState('success')
  const [canDraw, setCanDraw] = useState(false)
  const [isCalculating, setIsCalculating] = useState(false)
  
  // Canvas
  const canvasRef = useRef(null)
  
  // Precision values
  const getPrecisionValues = useCallback(() => {
    const hassasiyet = precision === 1 ? 4 : precision === 2 ? 5 : 6
    const hassasiyet2 = precision === 1 ? 7000 : precision === 2 ? 8000 : 9000
    return { hassasiyet, hassasiyet2 }
  }, [precision])
  
  // Draw canvas
  const drawCanvas = useCallback(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    
    const ctx = canvas.getContext('2d')
    const width = canvas.width
    const height = canvas.height
    
    // Clear
    ctx.fillStyle = '#0a0a15'
    ctx.fillRect(0, 0, width, height)
    
    const E = parseFloat(energy)
    const x0 = parseFloat(xStart)
    const x1 = parseFloat(xEnd)
    
    if (isNaN(E) || isNaN(x0) || isNaN(x1) || x0 >= x1) {
      // Draw placeholder
      ctx.fillStyle = '#333'
      ctx.font = '16px JetBrains Mono'
      ctx.textAlign = 'center'
      ctx.fillText('Parametreleri girerek başlayın', width / 2, height / 2)
      return
    }
    
    const padding = 60
    const plotWidth = width - padding * 2
    const plotHeight = height - padding * 2
    
    // Calculate Y range
    let maxY = Math.abs(E)
    let minY = -Math.abs(E)
    
    potentials.forEach(p => {
      if (p.v > maxY) maxY = p.v
    })
    
    if (canDraw) {
      const phiMax = Math.max(...phi.slice(0, 10000))
      const phiMin = Math.min(...phi.slice(0, 10000))
      if (phiMax > maxY) maxY = phiMax
      if (phiMin < minY) minY = phiMin
    }
    
    const yRange = maxY - minY || 1
    maxY += yRange * 0.15
    minY -= yRange * 0.15
    
    // Transform functions
    const toX = (x) => padding + ((x - x0) / (x1 - x0)) * plotWidth
    const toY = (y) => padding + plotHeight - ((y - minY) / (maxY - minY)) * plotHeight
    
    // Grid
    ctx.strokeStyle = '#1a1a2e'
    ctx.lineWidth = 1
    for (let i = 0; i <= 10; i++) {
      const x = padding + (plotWidth * i) / 10
      const y = padding + (plotHeight * i) / 10
      ctx.beginPath()
      ctx.moveTo(x, padding)
      ctx.lineTo(x, height - padding)
      ctx.stroke()
      ctx.beginPath()
      ctx.moveTo(padding, y)
      ctx.lineTo(width - padding, y)
      ctx.stroke()
    }
    
    // Axes
    ctx.strokeStyle = '#4a9eff'
    ctx.lineWidth = 2
    const y0Canvas = toY(0)
    if (y0Canvas >= padding && y0Canvas <= height - padding) {
      ctx.beginPath()
      ctx.moveTo(padding, y0Canvas)
      ctx.lineTo(width - padding, y0Canvas)
      ctx.stroke()
    }
    
    // Infinite well walls
    ctx.strokeStyle = '#00ff88'
    ctx.lineWidth = 3
    ctx.shadowColor = '#00ff88'
    ctx.shadowBlur = 10
    ctx.beginPath()
    ctx.moveTo(toX(x0), toY(E))
    ctx.lineTo(toX(x0), toY(0))
    ctx.stroke()
    ctx.beginPath()
    ctx.moveTo(toX(x1), toY(E))
    ctx.lineTo(toX(x1), toY(0))
    ctx.stroke()
    ctx.shadowBlur = 0
    
    // Potentials
    if (potentials.length > 0) {
      let prevX = x0
      potentials.forEach(p => {
        // Ground before
        ctx.strokeStyle = '#00ff88'
        ctx.lineWidth = 2
        ctx.beginPath()
        ctx.moveTo(toX(prevX), toY(0))
        ctx.lineTo(toX(p.x0), toY(0))
        ctx.stroke()
        
        // Vertical walls
        ctx.strokeStyle = '#ffcc00'
        ctx.beginPath()
        ctx.moveTo(toX(p.x0), toY(0))
        ctx.lineTo(toX(p.x0), toY(p.v))
        ctx.stroke()
        ctx.beginPath()
        ctx.moveTo(toX(p.xs), toY(p.v))
        ctx.lineTo(toX(p.xs), toY(0))
        ctx.stroke()
        
        // Top
        ctx.strokeStyle = '#ff4466'
        ctx.lineWidth = 3
        ctx.shadowColor = '#ff4466'
        ctx.shadowBlur = 5
        ctx.beginPath()
        ctx.moveTo(toX(p.x0), toY(p.v))
        ctx.lineTo(toX(p.xs), toY(p.v))
        ctx.stroke()
        ctx.shadowBlur = 0
        
        prevX = p.xs
      })
      
      ctx.strokeStyle = '#00ff88'
      ctx.lineWidth = 2
      ctx.beginPath()
      ctx.moveTo(toX(prevX), toY(0))
      ctx.lineTo(toX(x1), toY(0))
      ctx.stroke()
    }
    
    // Wave function
    if (canDraw) {
      const dx = (x1 - x0) / 10000
      
      // Main wave (white)
      ctx.strokeStyle = '#ffffff'
      ctx.lineWidth = 2
      ctx.shadowColor = '#ffffff'
      ctx.shadowBlur = 3
      
      if (drawMode === 'line') {
        ctx.beginPath()
        for (let i = 1; i < 9999; i++) {
          const x = x0 + i * dx
          const px = toX(x)
          const py = toY(phi[i])
          if (i === 1) ctx.moveTo(px, py)
          else ctx.lineTo(px, py)
        }
        ctx.stroke()
        
        // Extended (red)
        ctx.strokeStyle = '#ff6666'
        ctx.shadowColor = '#ff6666'
        ctx.beginPath()
        for (let i = 9999; i < 10199; i++) {
          const x = x0 + i * dx
          const px = toX(x)
          const py = toY(phi[i])
          if (i === 9999) ctx.moveTo(px, py)
          else ctx.lineTo(px, py)
        }
        ctx.stroke()
      } else {
        for (let i = 1; i < 9999; i += 5) {
          const x = x0 + i * dx
          ctx.fillStyle = '#ffffff'
          ctx.fillRect(toX(x) - 1, toY(phi[i]) - 1, 3, 3)
        }
        ctx.fillStyle = '#ff6666'
        for (let i = 9999; i < 10199; i += 2) {
          const x = x0 + i * dx
          ctx.fillRect(toX(x) - 1, toY(phi[i]) - 1, 3, 3)
        }
      }
      ctx.shadowBlur = 0
    }
    
    // Labels
    ctx.fillStyle = '#888'
    ctx.font = '12px JetBrains Mono'
    ctx.textAlign = 'left'
    ctx.fillText(`Lo: ${x0}`, padding, height - 20)
    ctx.textAlign = 'right'
    ctx.fillText(`Ls: ${x1}`, width - padding, height - 20)
    ctx.textAlign = 'left'
    ctx.fillText(`E: ${E}`, 10, padding - 10)
    
    // Y axis labels
    ctx.textAlign = 'right'
    ctx.fillText(maxY.toFixed(2), padding - 5, padding + 10)
    ctx.fillText(minY.toFixed(2), padding - 5, height - padding)
    
  }, [energy, xStart, xEnd, potentials, phi, canDraw, drawMode])
  
  // Solve Schrödinger
  const solveSchrodinger = useCallback(() => {
    const E = parseFloat(energy)
    const x0 = parseFloat(xStart)
    const x1 = parseFloat(xEnd)
    
    if (isNaN(E) || isNaN(x0) || isNaN(x1)) {
      setStatusMessage('Enerji ve aralık değerlerini girin')
      setStatusType('error')
      return
    }
    
    if (x0 >= x1) {
      setStatusMessage('Ls > Lo olmalı')
      setStatusType('error')
      return
    }
    
    setIsCalculating(true)
    setStatusMessage('Hesaplanıyor...')
    setStatusType('info')
    
    setTimeout(() => {
      const { hassasiyet, hassasiyet2 } = getPrecisionValues()
      const dx = (x1 - x0) / 10000
      const azArt = changeMode === 'increase' ? 1 : -1
      const neDeğiş = variable === 'energy' ? 1 : 0
      
      let newPhi = new Array(10200).fill(0)
      newPhi[0] = 0
      newPhi[1] = 1 / Math.pow(10, hassasiyet)
      
      let E2 = E
      let found = false
      let iterations = 0
      const maxIterations = 10000
      
      while (!found && iterations < maxIterations) {
        let x_ = x0
        
        for (let i = 1; i < 10199; i++) {
          let potential = 0
          for (const pot of potentials) {
            if (x_ >= pot.x0 && x_ < pot.xs) {
              potential = pot.v
              break
            }
          }
          
          const effectiveE = E2 >= potential ? E2 - potential : potential - E2
          const factor = 2 * Math.pow(10, massExponent) * dx * dx * effectiveE
          newPhi[i + 1] = 2 * newPhi[i] - newPhi[i - 1] - factor * newPhi[i]
          x_ += dx
        }
        
        if (neDeğiş === 1) {
          if (E2 <= -2 * E || E2 >= 2 * E) {
            setStatusMessage('Değer Bulunamadı')
            setStatusType('error')
            break
          }
        } else {
          if (Math.abs(newPhi[9999]) > 1 / Math.pow(10, hassasiyet - 2)) {
            setStatusMessage('Değer yaklaşık olarak bulundu')
            setStatusType('success')
            found = true
            break
          }
        }
        
        if (Math.abs(newPhi[hassasiyet2]) < 1 / Math.pow(10, hassasiyet - 2)) {
          setStatusMessage('Değer yaklaşık olarak bulundu')
          setStatusType('success')
          found = true
          break
        }
        
        if (neDeğiş === 1) {
          E2 = E2 + azArt * E * 0.05
        } else {
          newPhi[1] = newPhi[1] + azArt * (1 / Math.pow(10, hassasiyet + 1))
        }
        
        newPhi = new Array(10200).fill(0)
        newPhi[0] = 0
        newPhi[1] = variable === 'energy' ? 1 / Math.pow(10, hassasiyet) : newPhi[1]
        iterations++
      }
      
      // Calculate remaining
      if (found) {
        let x_ = x0 + hassasiyet2 * dx
        for (let i = hassasiyet2 + 1; i < 10199; i++) {
          let potential = 0
          for (const pot of potentials) {
            if (x_ >= pot.x0 && x_ < pot.xs) {
              potential = pot.v
              break
            }
          }
          const effectiveE = E2 >= potential ? E2 - potential : potential - E2
          const factor = 2 * Math.pow(10, massExponent) * dx * dx * effectiveE
          newPhi[i + 1] = 2 * newPhi[i] - newPhi[i - 1] - factor * newPhi[i]
          x_ += dx
        }
      }
      
      setPhi(newPhi)
      
      // Calculate stats
      let maxVal = -Infinity, minVal = Infinity
      for (let i = 0; i < 10000; i++) {
        if (newPhi[i] > maxVal) maxVal = newPhi[i]
        if (newPhi[i] < minVal) minVal = newPhi[i]
      }
      
      let crossings = 0
      for (let i = 1; i < hassasiyet2; i++) {
        if (Math.sign(newPhi[i]) !== Math.sign(newPhi[i + 1])) crossings++
      }
      
      setResults({
        realEnergy: E2.toExponential(6),
        realPhi1: newPhi[1].toExponential(6),
        phiMax: maxVal.toExponential(6),
        phiMin: minVal.toExponential(6),
        phiMaxValue: newPhi[9999].toExponential(6),
        energyLevel: (crossings + 1).toString()
      })
      
      setCanDraw(true)
      setIsCalculating(false)
    }, 50)
  }, [energy, xStart, xEnd, potentials, massExponent, variable, changeMode, getPrecisionValues])
  
  // Add potential
  const addPotential = () => {
    const v = parseFloat(newPotential.v)
    const px0 = parseFloat(newPotential.x0)
    const pxs = parseFloat(newPotential.xs)
    
    if (isNaN(v) || isNaN(px0) || isNaN(pxs)) {
      alert('Geçerli değerler girin')
      return
    }
    
    if (v < 0 || v > 999) {
      alert('Potansiyel 0-999 arasında olmalı')
      return
    }
    
    const x0 = parseFloat(xStart)
    const x1 = parseFloat(xEnd)
    
    if (px0 < x0 || pxs > x1 || px0 >= pxs) {
      alert('Değerler aralık içinde olmalı ve X0 < Xs olmalı')
      return
    }
    
    setPotentials([...potentials, { v, x0: px0, xs: pxs }])
    setNewPotential({ v: '', x0: '', xs: '' })
    setShowPotentialModal(false)
  }
  
  // File operations
  const saveToFile = () => {
    const data = {
      signature: 571632,
      energy: parseFloat(energy) || 0,
      xStart: parseFloat(xStart) || 0,
      xEnd: parseFloat(xEnd) || 0,
      variable, changeMode, precision, massExponent,
      potentials,
      phi: phi.slice(0, 10200)
    }
    
    const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = 'quantum_simulation.json'
    a.click()
    URL.revokeObjectURL(url)
  }
  
  const loadFromFile = (e) => {
    const file = e.target.files[0]
    if (!file) return
    
    const reader = new FileReader()
    reader.onload = (ev) => {
      try {
        const data = JSON.parse(ev.target.result)
        if (data.signature !== 571632) {
          alert('Dosya bozuk veya eksik!')
          return
        }
        
        setEnergy(data.energy?.toString() || '')
        setXStart(data.xStart?.toString() || '')
        setXEnd(data.xEnd?.toString() || '')
        setVariable(data.variable || 'energy')
        setChangeMode(data.changeMode || 'increase')
        setPrecision(data.precision || 2)
        setMassExponent(data.massExponent || 0)
        setPotentials(data.potentials || [])
        
        if (data.phi?.length) {
          const newPhi = new Array(10200).fill(0)
          data.phi.forEach((val, i) => { newPhi[i] = val })
          setPhi(newPhi)
          setCanDraw(true)
        }
        
        setStatusMessage('Dosya yüklendi')
        setStatusType('success')
      } catch (err) {
        alert('Dosya okunamadı')
      }
    }
    reader.readAsText(file)
    e.target.value = ''
  }
  
  const exportToCSV = () => {
    let csv = 'Index,Phi\n'
    for (let i = 0; i < 10200; i++) csv += `${i},${phi[i]}\n`
    
    const blob = new Blob([csv], { type: 'text/csv' })
    const url = URL.createObjectURL(blob)
    const a = document.createElement('a')
    a.href = url
    a.download = 'phi_values.csv'
    a.click()
    URL.revokeObjectURL(url)
  }
  
  // Clear
  const clearAll = () => {
    setEnergy('')
    setXStart('')
    setXEnd('')
    setMassExponent(0)
    setPotentials([])
    setPhi(new Array(10200).fill(0))
    setResults({ realEnergy: '', realPhi1: '', phiMax: '', phiMin: '', phiMaxValue: '', energyLevel: '' })
    setStatusMessage('')
    setCanDraw(false)
  }
  
  // Redraw on changes
  useEffect(() => {
    drawCanvas()
  }, [drawCanvas])
  
  return (
    <div className="app">
      {/* Header */}
      <header className="header">
        <h1>⚛️ Quantum Mechanics</h1>
        <p className="subtitle">Schrödinger Denklemi Çözücü</p>
        
        <div className="menu-bar">
          <label className="menu-btn">
            📂 Aç
            <input type="file" accept=".json" onChange={loadFromFile} hidden />
          </label>
          <button className="menu-btn" onClick={saveToFile}>💾 Kaydet</button>
          <button className="menu-btn" onClick={exportToCSV}>📊 CSV</button>
          <button className="menu-btn" onClick={() => { setPhiViewRange('main'); setShowPhiModal(true) }}>
            📋 Phi(0-9999)
          </button>
          <button className="menu-btn" onClick={() => { setPhiViewRange('extended'); setShowPhiModal(true) }}>
            📋 Phi(10k+)
          </button>
        </div>
      </header>
      
      <div className="main-container">
        {/* Left Panel */}
        <div className="panel left-panel">
          {/* Parameters */}
          <section>
            <h3>📊 Parametreler</h3>
            <div className="input-group">
              <label>Enerji (E)</label>
              <input type="number" value={energy} onChange={e => setEnergy(e.target.value)} placeholder="örn: 10" />
            </div>
            <div className="input-row">
              <div className="input-group">
                <label>Lo (Başlangıç)</label>
                <input type="number" value={xStart} onChange={e => setXStart(e.target.value)} placeholder="0" />
              </div>
              <div className="input-group">
                <label>Ls (Bitiş)</label>
                <input type="number" value={xEnd} onChange={e => setXEnd(e.target.value)} placeholder="10" />
              </div>
            </div>
            <div className="input-group">
              <label>Kütle Üssü (10^n): {massExponent}</label>
              <input type="range" min="-10" max="10" value={massExponent} onChange={e => setMassExponent(parseInt(e.target.value))} />
            </div>
          </section>
          
          {/* Options */}
          <section>
            <h3>⚙️ Seçenekler</h3>
            <div className="option-group">
              <label>Değişen:</label>
              <div className="radio-row">
                <label><input type="radio" checked={variable === 'energy'} onChange={() => setVariable('energy')} /> Enerji</label>
                <label><input type="radio" checked={variable === 'phi1'} onChange={() => setVariable('phi1')} /> Phi(1)</label>
              </div>
            </div>
            <div className="option-group">
              <label>Değişim:</label>
              <div className="radio-row">
                <label><input type="radio" checked={changeMode === 'increase'} onChange={() => setChangeMode('increase')} /> Artır</label>
                <label><input type="radio" checked={changeMode === 'decrease'} onChange={() => setChangeMode('decrease')} /> Azalt</label>
              </div>
            </div>
            <div className="option-group">
              <label>Hassasiyet:</label>
              <div className="radio-row">
                {[1, 2, 3].map(p => (
                  <label key={p}><input type="radio" checked={precision === p} onChange={() => setPrecision(p)} /> {p}</label>
                ))}
              </div>
            </div>
            <div className="option-group">
              <label>Çizim:</label>
              <div className="radio-row">
                <label><input type="radio" checked={drawMode === 'line'} onChange={() => setDrawMode('line')} /> Çizgi</label>
                <label><input type="radio" checked={drawMode === 'point'} onChange={() => setDrawMode('point')} /> Nokta</label>
              </div>
            </div>
          </section>
          
          {/* Potentials */}
          <section>
            <h3>⬛ Potansiyeller ({potentials.length})</h3>
            <div className="potential-list">
              {potentials.length === 0 ? (
                <div className="empty">Potansiyel yok</div>
              ) : (
                <table>
                  <thead><tr><th>V</th><th>X₀</th><th>Xₛ</th><th></th></tr></thead>
                  <tbody>
                    {potentials.map((p, i) => (
                      <tr key={i}>
                        <td className="red">{p.v}</td>
                        <td className="yellow">{p.x0}</td>
                        <td className="yellow">{p.xs}</td>
                        <td><button className="del-btn" onClick={() => setPotentials(potentials.filter((_, j) => j !== i))}>×</button></td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
            <div className="btn-row">
              <button className="btn primary" onClick={() => setShowPotentialModal(true)}>+ Ekle</button>
              <button className="btn danger" onClick={() => setPotentials([])}>Temizle</button>
            </div>
          </section>
          
          {/* Actions */}
          <div className="actions">
            <button className="btn success full" onClick={solveSchrodinger} disabled={isCalculating}>
              {isCalculating ? '⏳ Hesaplanıyor...' : '🔬 Fonksiyonu Bul'}
            </button>
            <button className="btn primary full" onClick={() => drawCanvas()} disabled={!canDraw}>
              📈 Fonksiyonu Çiz
            </button>
            <button className="btn purple full" onClick={clearAll}>🗑 Temizle</button>
          </div>
        </div>
        
        {/* Right Panel */}
        <div className="panel right-panel">
          <div className="canvas-container">
            <canvas ref={canvasRef} width={800} height={450} />
          </div>
          
          <div className="results-container">
            <h3>📋 Sonuçlar</h3>
            {statusMessage && (
              <div className={`status ${statusType}`}>{statusMessage}</div>
            )}
            <div className="results-grid">
              <ResultCard label="Gerçek Enerji" value={results.realEnergy} color="#4a9eff" />
              <ResultCard label="Gerçek Phi(1)" value={results.realPhi1} color="#00ff88" />
              <ResultCard label="Phi Max" value={results.phiMax} color="#ffaa00" />
              <ResultCard label="Phi Min" value={results.phiMin} color="#ff6b6b" />
              <ResultCard label="Phi(max)" value={results.phiMaxValue} color="#aa66ff" />
              <ResultCard label="Enerji Seviyesi" value={results.energyLevel} color="#ff66aa" />
            </div>
          </div>
        </div>
      </div>
      
      {/* Potential Modal */}
      {showPotentialModal && (
        <div className="modal-overlay" onClick={() => setShowPotentialModal(false)}>
          <div className="modal" onClick={e => e.stopPropagation()}>
            <h3>Potansiyel Ekle</h3>
            <div className="input-group">
              <label>V (Potansiyel)</label>
              <input type="number" value={newPotential.v} onChange={e => setNewPotential({...newPotential, v: e.target.value})} placeholder="0-999" />
            </div>
            <div className="input-group">
              <label>X₀ (Başlangıç)</label>
              <input type="number" value={newPotential.x0} onChange={e => setNewPotential({...newPotential, x0: e.target.value})} />
            </div>
            <div className="input-group">
              <label>Xₛ (Bitiş)</label>
              <input type="number" value={newPotential.xs} onChange={e => setNewPotential({...newPotential, xs: e.target.value})} />
            </div>
            <div className="btn-row">
              <button className="btn success" onClick={addPotential}>Ekle</button>
              <button className="btn gray" onClick={() => setShowPotentialModal(false)}>İptal</button>
            </div>
          </div>
        </div>
      )}
      
      {/* Phi Modal */}
      {showPhiModal && (
        <div className="modal-overlay" onClick={() => setShowPhiModal(false)}>
          <div className="modal phi-modal" onClick={e => e.stopPropagation()}>
            <div className="modal-header">
              <h3 style={{ color: phiViewRange === 'main' ? '#4a9eff' : '#ff6b6b' }}>
                {phiViewRange === 'main' ? 'Phi (0-9999)' : 'Phi (10000-10199)'}
              </h3>
              <button className="close-btn" onClick={() => setShowPhiModal(false)}>×</button>
            </div>
            <div className="phi-list">
              {(() => {
                const start = phiViewRange === 'main' ? 0 : 10000
                const end = phiViewRange === 'main' ? 10000 : 10200
                const items = []
                for (let i = start; i < end; i++) {
                  items.push(
                    <div key={i} className="phi-item" style={{ color: phiViewRange === 'main' ? '#e0e0e0' : '#ff6b6b' }}>
                      phi({i}) = {phi[i]?.toExponential(10) || '0'}
                    </div>
                  )
                }
                return items
              })()}
            </div>
            <div className="btn-row">
              <button className={`btn ${phiViewRange === 'main' ? 'primary' : 'gray'}`} onClick={() => setPhiViewRange('main')}>Ana</button>
              <button className={`btn ${phiViewRange === 'extended' ? 'danger' : 'gray'}`} onClick={() => setPhiViewRange('extended')}>Uzatılmış</button>
            </div>
          </div>
        </div>
      )}
      
      <footer>
        <p>Quantum Mechanics Simulator | Bayram Kotan</p>
      </footer>
    </div>
  )
}

function ResultCard({ label, value, color }) {
  return (
    <div className="result-card" style={{ borderColor: color }}>
      <div className="label">{label}</div>
      <div className="value" style={{ color }}>{value || '—'}</div>
    </div>
  )
}

export default App
