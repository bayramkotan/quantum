import { useState, useRef, useEffect, useCallback } from 'react'
import './App.css'

function App() {
  // Input parameters - DEFAULT VALUES
  const [energy, setEnergy] = useState('100')
  const [xStart, setXStart] = useState('0')
  const [xEnd, setXEnd] = useState('20')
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
  
  const canvasRef = useRef(null)
  
  // Precision values from VB6
  const getPrecisionValues = useCallback(() => {
    const hassasiyet = precision === 1 ? 4 : precision === 2 ? 5 : 6
    const hassasiyet2 = precision === 1 ? 7000 : precision === 2 ? 8000 : 9000
    return { hassasiyet, hassasiyet2 }
  }, [precision])
  
  // Draw canvas - VB6 ciz() fonksiyonuna sadık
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
      ctx.fillStyle = '#444'
      ctx.font = '16px JetBrains Mono, monospace'
      ctx.textAlign = 'center'
      ctx.fillText('Parametreleri girin ve "Fonksiyonu Bul" tıklayın', width / 2, height / 2)
      return
    }
    
    const padding = 60
    const plotWidth = width - padding * 2
    const plotHeight = height - padding * 2
    
    // VB6'daki gibi max/min hesapla
    let maxY = E
    let minY = 0
    
    // Phi değerlerinden max/min bul
    if (canDraw) {
      for (let i = 0; i < 10000; i++) {
        if (phi[i] > maxY) maxY = phi[i]
        if (phi[i] < minY) minY = phi[i]
      }
    }
    
    // Potansiyel max
    potentials.forEach(p => {
      if (p.v > maxY) maxY = p.v
    })
    
    // Simetrik yapmak için (VB6'daki gibi)
    if (minY === 0) {
      minY = -maxY * 0.05
    }
    
    // %5 padding ekle
    maxY = maxY * 1.1
    minY = minY * 1.1
    
    // Transform functions
    const toX = (x) => padding + ((x - x0) / (x1 - x0)) * plotWidth
    const toY = (y) => {
      const normalized = (y - minY) / (maxY - minY)
      return padding + plotHeight * (1 - normalized)
    }
    
    // Grid çiz
    ctx.strokeStyle = '#1a1a2e'
    ctx.lineWidth = 1
    for (let i = 0; i <= 10; i++) {
      const gx = padding + (plotWidth * i) / 10
      const gy = padding + (plotHeight * i) / 10
      ctx.beginPath()
      ctx.moveTo(gx, padding)
      ctx.lineTo(gx, height - padding)
      ctx.stroke()
      ctx.beginPath()
      ctx.moveTo(padding, gy)
      ctx.lineTo(width - padding, gy)
      ctx.stroke()
    }
    
    // X ekseni (y=0)
    const zeroY = toY(0)
    ctx.strokeStyle = '#4a9eff'
    ctx.lineWidth = 1.5
    ctx.beginPath()
    ctx.moveTo(padding, zeroY)
    ctx.lineTo(width - padding, zeroY)
    ctx.stroke()
    
    // Sonsuz potansiyel kuyusu duvarları (yeşil)
    ctx.strokeStyle = '#00ff88'
    ctx.lineWidth = 3
    
    // Sol duvar (Lo'da)
    ctx.beginPath()
    ctx.moveTo(toX(x0), toY(E))
    ctx.lineTo(toX(x0), zeroY)
    ctx.stroke()
    
    // Sağ duvar (Ls'de)
    ctx.beginPath()
    ctx.moveTo(toX(x1), toY(E))
    ctx.lineTo(toX(x1), zeroY)
    ctx.stroke()
    
    // Potansiyeller
    potentials.forEach(p => {
      // Sarı dikey çizgiler
      ctx.strokeStyle = '#ffff00'
      ctx.lineWidth = 2
      ctx.beginPath()
      ctx.moveTo(toX(p.x0), zeroY)
      ctx.lineTo(toX(p.x0), toY(p.v))
      ctx.stroke()
      ctx.beginPath()
      ctx.moveTo(toX(p.xs), toY(p.v))
      ctx.lineTo(toX(p.xs), zeroY)
      ctx.stroke()
      
      // Kırmızı yatay çizgi (üst)
      ctx.strokeStyle = '#ff4444'
      ctx.beginPath()
      ctx.moveTo(toX(p.x0), toY(p.v))
      ctx.lineTo(toX(p.xs), toY(p.v))
      ctx.stroke()
    })
    
    // Dalga fonksiyonu çiz (phi)
    if (canDraw) {
      const dx = (x1 - x0) / 10000
      
      ctx.strokeStyle = '#ffffff'
      ctx.lineWidth = 2
      
      if (drawMode === 'line') {
        // Ana kısım (0-9999) - beyaz
        ctx.beginPath()
        for (let i = 0; i < 10000; i++) {
          const x = x0 + i * dx
          const px = toX(x)
          const py = toY(phi[i])
          
          if (i === 0) {
            ctx.moveTo(px, py)
          } else {
            ctx.lineTo(px, py)
          }
        }
        ctx.stroke()
        
        // Uzatılmış kısım (10000-10199) - kırmızı
        ctx.strokeStyle = '#ff6666'
        ctx.beginPath()
        for (let i = 10000; i < 10200; i++) {
          const x = x0 + i * dx
          const px = toX(x)
          const py = toY(phi[i])
          
          if (i === 10000) {
            ctx.moveTo(px, py)
          } else {
            ctx.lineTo(px, py)
          }
        }
        ctx.stroke()
      } else {
        // Nokta modu
        for (let i = 0; i < 10000; i += 3) {
          const x = x0 + i * dx
          ctx.fillStyle = '#ffffff'
          ctx.fillRect(toX(x) - 1, toY(phi[i]) - 1, 2, 2)
        }
        for (let i = 10000; i < 10200; i++) {
          const x = x0 + i * dx
          ctx.fillStyle = '#ff6666'
          ctx.fillRect(toX(x) - 1, toY(phi[i]) - 1, 2, 2)
        }
      }
    }
    
    // Etiketler
    ctx.fillStyle = '#888'
    ctx.font = '12px JetBrains Mono, monospace'
    ctx.textAlign = 'left'
    ctx.fillText(`E: ${E}`, 10, 20)
    ctx.fillText(`Lo: ${x0}`, padding, height - 15)
    ctx.textAlign = 'right'
    ctx.fillText(`Ls: ${x1}`, width - padding, height - 15)
    ctx.fillText(maxY.toFixed(2), padding - 5, padding + 5)
    ctx.fillText(minY.toFixed(2), padding - 5, height - padding + 15)
    
  }, [energy, xStart, xEnd, potentials, phi, canDraw, drawMode])
  
  // Schrödinger çözücü - VB6 Command9_Click'e sadık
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
      
      // Global phi array
      let phiArr = new Array(10200).fill(0)
      phiArr[0] = 0
      phiArr[1] = 1 / Math.pow(10, hassasiyet)
      
      let E2 = E
      let found = false
      let maxIterations = 5000
      
      // Ana döngü - VB6'daki Do...Loop
      for (let iter = 0; iter < maxIterations && !found; iter++) {
        // Her iterasyonda phi'yi sıfırla ve yeniden hesapla
        phiArr[0] = 0
        phiArr[1] = 1 / Math.pow(10, hassasiyet)
        
        let x_ = x0
        
        // VB6: For i = 1 To 10198
        for (let i = 1; i <= 10198; i++) {
          if (potentials.length === 0) {
            // Potansiyel yok
            phiArr[i + 1] = 2 * phiArr[i] - phiArr[i - 1] - 
              2 * Math.pow(10, massExponent) * dx * dx * E2 * phiArr[i]
          } else {
            // Potansiyel var - hangi bölgede olduğumuzu kontrol et
            let inPotential = false
            let V = 0
            
            for (const pot of potentials) {
              if (x_ >= pot.x0 && x_ < pot.xs) {
                inPotential = true
                V = pot.v
                break
              }
            }
            
            if (inPotential) {
              if (E2 >= V) {
                // Enerji potansiyelden büyük
                phiArr[i + 1] = 2 * phiArr[i] - phiArr[i - 1] - 
                  2 * Math.pow(10, massExponent) * dx * dx * (E2 - V) * phiArr[i]
              } else {
                // Enerji potansiyelden küçük (tünelleme)
                phiArr[i + 1] = 2 * phiArr[i] - phiArr[i - 1] + 
                  2 * Math.pow(10, massExponent) * dx * dx * (V - E2) * phiArr[i]
              }
            } else {
              // Potansiyel bölgesi dışında
              phiArr[i + 1] = 2 * phiArr[i] - phiArr[i - 1] - 
                2 * Math.pow(10, massExponent) * dx * dx * E2 * phiArr[i]
            }
          }
          x_ += dx
        }
        
        // Yakınsama kontrolü - VB6'daki If i > hassasiyet2 Then...
        if (Math.abs(phiArr[hassasiyet2]) < 1 / Math.pow(10, hassasiyet - 2)) {
          setStatusMessage('Değer yaklaşık olarak bulundu')
          setStatusType('success')
          found = true
          break
        }
        
        // Parametre güncelleme
        if (neDeğiş === 1) {
          // Enerji değiştir
          E2 = E2 + azArt * E * 0.01
          
          // Sınır kontrolü
          if (E2 <= -2 * E || E2 >= 2 * E) {
            setStatusMessage('Değer Bulunamadı')
            setStatusType('error')
            found = true
            break
          }
        } else {
          // Phi(1) değiştir
          phiArr[1] = phiArr[1] + azArt * (1 / Math.pow(10, hassasiyet + 1))
          
          if (Math.abs(phiArr[9999]) > 1 / Math.pow(10, hassasiyet - 2)) {
            setStatusMessage('Değer yaklaşık olarak bulundu')
            setStatusType('success')
            found = true
            break
          }
        }
      }
      
      if (!found) {
        setStatusMessage('Maksimum iterasyona ulaşıldı')
        setStatusType('warning')
      }
      
      // İstatistikleri hesapla
      let maxVal = 0, minVal = 0
      for (let i = 0; i < 10000; i++) {
        if (phiArr[i] > maxVal) maxVal = phiArr[i]
        if (phiArr[i] < minVal) minVal = phiArr[i]
      }
      
      // Enerji seviyesi (sıfır geçişleri)
      let crossings = 0
      for (let i = 1; i < hassasiyet2; i++) {
        if (Math.sign(phiArr[i]) !== Math.sign(phiArr[i + 1]) && 
            phiArr[i] !== 0 && phiArr[i + 1] !== 0) {
          crossings++
        }
      }
      
      setResults({
        realEnergy: E2.toExponential(6),
        realPhi1: phiArr[1].toExponential(6),
        phiMax: maxVal.toExponential(6),
        phiMin: minVal.toExponential(6),
        phiMaxValue: phiArr[9999].toExponential(6),
        energyLevel: (crossings + 1).toString()
      })
      
      setPhi([...phiArr])
      setCanDraw(true)
      setIsCalculating(false)
    }, 50)
  }, [energy, xStart, xEnd, potentials, massExponent, variable, changeMode, getPrecisionValues])
  
  // Potansiyel ekle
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
  
  // Dosya işlemleri
  const saveToFile = () => {
    const data = {
      signature: 571632,
      energy: parseFloat(energy),
      xStart: parseFloat(xStart),
      xEnd: parseFloat(xEnd),
      variable, changeMode, precision, massExponent,
      potentials, phi
    }
    const blob = new Blob([JSON.stringify(data)], { type: 'application/json' })
    const a = document.createElement('a')
    a.href = URL.createObjectURL(blob)
    a.download = 'quantum.json'
    a.click()
  }
  
  const loadFromFile = (e) => {
    const file = e.target.files[0]
    if (!file) return
    const reader = new FileReader()
    reader.onload = (ev) => {
      try {
        const data = JSON.parse(ev.target.result)
        if (data.signature !== 571632) { alert('Geçersiz dosya'); return }
        setEnergy(data.energy?.toString() || '100')
        setXStart(data.xStart?.toString() || '0')
        setXEnd(data.xEnd?.toString() || '20')
        setVariable(data.variable || 'energy')
        setChangeMode(data.changeMode || 'increase')
        setPrecision(data.precision || 2)
        setMassExponent(data.massExponent || 0)
        setPotentials(data.potentials || [])
        if (data.phi) { setPhi(data.phi); setCanDraw(true) }
        setStatusMessage('Dosya yüklendi')
        setStatusType('success')
      } catch { alert('Dosya okunamadı') }
    }
    reader.readAsText(file)
    e.target.value = ''
  }
  
  const exportCSV = () => {
    let csv = 'i,phi\n'
    for (let i = 0; i < 10200; i++) csv += `${i},${phi[i]}\n`
    const a = document.createElement('a')
    a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv' }))
    a.download = 'phi.csv'
    a.click()
  }
  
  const clearAll = () => {
    setEnergy('100')
    setXStart('0')
    setXEnd('20')
    setMassExponent(0)
    setPotentials([])
    setPhi(new Array(10200).fill(0))
    setResults({ realEnergy: '', realPhi1: '', phiMax: '', phiMin: '', phiMaxValue: '', energyLevel: '' })
    setStatusMessage('')
    setCanDraw(false)
  }
  
  useEffect(() => { drawCanvas() }, [drawCanvas])
  
  return (
    <div className="app">
      <header className="header">
        <h1>⚛️ Quantum Mechanics</h1>
        <p>Schrödinger Denklemi Çözücü</p>
        <div className="menu-bar">
          <label className="menu-btn">📂 Aç<input type="file" accept=".json" onChange={loadFromFile} hidden /></label>
          <button className="menu-btn" onClick={saveToFile}>💾 Kaydet</button>
          <button className="menu-btn" onClick={exportCSV}>📊 CSV</button>
          <button className="menu-btn" onClick={() => { setPhiViewRange('main'); setShowPhiModal(true) }}>📋 Phi(0-9999)</button>
          <button className="menu-btn" onClick={() => { setPhiViewRange('ext'); setShowPhiModal(true) }}>📋 Phi(10000+)</button>
        </div>
      </header>
      
      <div className="main-container">
        <div className="left-panel">
          <section>
            <h3>📊 Parametreler</h3>
            <div className="input-group">
              <label>Enerji (E)</label>
              <input type="number" value={energy} onChange={(e) => setEnergy(e.target.value)} />
            </div>
            <div className="input-row">
              <div className="input-group">
                <label>Lo (Başlangıç)</label>
                <input type="number" value={xStart} onChange={(e) => setXStart(e.target.value)} />
              </div>
              <div className="input-group">
                <label>Ls (Bitiş)</label>
                <input type="number" value={xEnd} onChange={(e) => setXEnd(e.target.value)} />
              </div>
            </div>
            <div className="input-group">
              <label>Kütle Üssü (10^n): {massExponent}</label>
              <input type="range" min="-10" max="10" value={massExponent} onChange={(e) => setMassExponent(parseInt(e.target.value))} />
            </div>
          </section>
          
          <section>
            <h3>⚙️ Seçenekler</h3>
            <div className="option-group">
              <label>Değişen:</label>
              <div className="radio-group">
                <label><input type="radio" checked={variable === 'energy'} onChange={() => setVariable('energy')} /> Enerji</label>
                <label><input type="radio" checked={variable === 'phi1'} onChange={() => setVariable('phi1')} /> Phi(1)</label>
              </div>
            </div>
            <div className="option-group">
              <label>Değişim:</label>
              <div className="radio-group">
                <label><input type="radio" checked={changeMode === 'increase'} onChange={() => setChangeMode('increase')} /> Artır</label>
                <label><input type="radio" checked={changeMode === 'decrease'} onChange={() => setChangeMode('decrease')} /> Azalt</label>
              </div>
            </div>
            <div className="option-group">
              <label>Hassasiyet:</label>
              <div className="radio-group">
                {[1, 2, 3].map(p => <label key={p}><input type="radio" checked={precision === p} onChange={() => setPrecision(p)} /> {p}</label>)}
              </div>
            </div>
            <div className="option-group">
              <label>Çizim:</label>
              <div className="radio-group">
                <label><input type="radio" checked={drawMode === 'line'} onChange={() => setDrawMode('line')} /> Çizgi</label>
                <label><input type="radio" checked={drawMode === 'point'} onChange={() => setDrawMode('point')} /> Nokta</label>
              </div>
            </div>
          </section>
          
          <section>
            <h3>⬛ Potansiyeller ({potentials.length})</h3>
            <div className="potential-list">
              {potentials.length === 0 ? <div className="empty">Potansiyel yok</div> : (
                <table><thead><tr><th>V</th><th>X₀</th><th>Xₛ</th><th></th></tr></thead>
                <tbody>{potentials.map((p, i) => (
                  <tr key={i}><td className="v">{p.v}</td><td className="x">{p.x0}</td><td className="x">{p.xs}</td>
                  <td><button className="delete-btn" onClick={() => setPotentials(potentials.filter((_, j) => j !== i))}>×</button></td></tr>
                ))}</tbody></table>
              )}
            </div>
            <div className="btn-row">
              <button className="btn btn-primary" onClick={() => setShowPotentialModal(true)}>+ Ekle</button>
              <button className="btn btn-danger" onClick={() => setPotentials([])}>Temizle</button>
            </div>
          </section>
          
          <div className="actions">
            <button className="btn btn-success btn-large" onClick={solveSchrodinger} disabled={isCalculating}>
              {isCalculating ? '⏳ Hesaplanıyor...' : '🔬 Fonksiyonu Bul'}
            </button>
            <button className="btn btn-primary btn-large" onClick={drawCanvas} disabled={!canDraw}>📈 Yeniden Çiz</button>
            <button className="btn btn-purple btn-large" onClick={clearAll}>🗑 Temizle</button>
          </div>
        </div>
        
        <div className="right-panel">
          <div className="canvas-container">
            <canvas ref={canvasRef} width={800} height={450} />
          </div>
          
          <div className="results-container">
            <h3>📋 Sonuçlar</h3>
            {statusMessage && <div className={`status ${statusType}`}>{statusMessage}</div>}
            <div className="results-grid">
              <div className="result-card" style={{ borderColor: '#4a9eff' }}><div className="label">Gerçek Enerji</div><div className="value" style={{ color: '#4a9eff' }}>{results.realEnergy || '—'}</div></div>
              <div className="result-card" style={{ borderColor: '#00ff88' }}><div className="label">Gerçek Phi(1)</div><div className="value" style={{ color: '#00ff88' }}>{results.realPhi1 || '—'}</div></div>
              <div className="result-card" style={{ borderColor: '#ffaa00' }}><div className="label">Phi Max</div><div className="value" style={{ color: '#ffaa00' }}>{results.phiMax || '—'}</div></div>
              <div className="result-card" style={{ borderColor: '#ff6b6b' }}><div className="label">Phi Min</div><div className="value" style={{ color: '#ff6b6b' }}>{results.phiMin || '—'}</div></div>
              <div className="result-card" style={{ borderColor: '#aa66ff' }}><div className="label">Phi(9999)</div><div className="value" style={{ color: '#aa66ff' }}>{results.phiMaxValue || '—'}</div></div>
              <div className="result-card" style={{ borderColor: '#ff66aa' }}><div className="label">Enerji Seviyesi</div><div className="value" style={{ color: '#ff66aa' }}>{results.energyLevel || '—'}</div></div>
            </div>
          </div>
        </div>
      </div>
      
      {showPotentialModal && (
        <div className="modal-overlay" onClick={() => setShowPotentialModal(false)}>
          <div className="modal" onClick={(e) => e.stopPropagation()}>
            <h3>Potansiyel Ekle</h3>
            <div className="input-group"><label>V (Potansiyel)</label><input type="number" value={newPotential.v} onChange={(e) => setNewPotential({ ...newPotential, v: e.target.value })} placeholder="0-999" /></div>
            <div className="input-group"><label>X₀ (Başlangıç)</label><input type="number" value={newPotential.x0} onChange={(e) => setNewPotential({ ...newPotential, x0: e.target.value })} /></div>
            <div className="input-group"><label>Xₛ (Bitiş)</label><input type="number" value={newPotential.xs} onChange={(e) => setNewPotential({ ...newPotential, xs: e.target.value })} /></div>
            <div className="btn-row"><button className="btn btn-success" onClick={addPotential}>Ekle</button><button className="btn btn-gray" onClick={() => setShowPotentialModal(false)}>İptal</button></div>
          </div>
        </div>
      )}
      
      {showPhiModal && (
        <div className="modal-overlay" onClick={() => setShowPhiModal(false)}>
          <div className="modal phi-modal" onClick={(e) => e.stopPropagation()}>
            <div className="modal-header">
              <h3 style={{ color: phiViewRange === 'main' ? '#4a9eff' : '#ff6b6b' }}>{phiViewRange === 'main' ? 'Phi (0-9999)' : 'Phi (10000-10199)'}</h3>
              <button className="close-btn" onClick={() => setShowPhiModal(false)}>×</button>
            </div>
            <div className="phi-list">
              {(() => { const s = phiViewRange === 'main' ? 0 : 10000, e = phiViewRange === 'main' ? 10000 : 10200; const items = []; for (let i = s; i < e; i++) items.push(<div key={i} style={{ color: phiViewRange === 'main' ? '#ccc' : '#ff6b6b' }}>phi({i}) = {phi[i]?.toExponential(8)}</div>); return items })()}
            </div>
            <div className="btn-row">
              <button className={`btn ${phiViewRange === 'main' ? 'btn-primary' : 'btn-gray'}`} onClick={() => setPhiViewRange('main')}>Ana</button>
              <button className={`btn ${phiViewRange === 'ext' ? 'btn-danger' : 'btn-gray'}`} onClick={() => setPhiViewRange('ext')}>Uzatılmış</button>
            </div>
          </div>
        </div>
      )}
      
      <footer><p>Quantum Mechanics Simulator | Bayram Kotan</p></footer>
    </div>
  )
}

export default App
