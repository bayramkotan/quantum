import { useState, useRef, useEffect } from 'react'
import './App.css'

function App() {
  const [energy, setEnergy] = useState('4')
  const [xStart, setXStart] = useState('0')
  const [xEnd, setXEnd] = useState('20')
  const [massExponent, setMassExponent] = useState(0)
  const [variable, setVariable] = useState('energy')
  const [changeMode, setChangeMode] = useState('increase')
  const [precision, setPrecision] = useState(2)
  const [drawMode, setDrawMode] = useState('line')
  const [potentials, setPotentials] = useState([
    { v: 2, x0: 8, xs: 15 },
    { v: 5, x0: 5, xs: 8 }
  ])
  const [showPotentialModal, setShowPotentialModal] = useState(false)
  const [newPotential, setNewPotential] = useState({ v: '', x0: '', xs: '' })
  const [showPhiModal, setShowPhiModal] = useState(false)
  const [phiViewRange, setPhiViewRange] = useState('main')
  const [phi, setPhi] = useState([])
  const [results, setResults] = useState({})
  const [statusMessage, setStatusMessage] = useState('')
  const [statusType, setStatusType] = useState('success')
  const [isCalculating, setIsCalculating] = useState(false)
  
  const canvasRef = useRef(null)
  
  // Sayfa yüklendiğinde otomatik hesapla
  useEffect(() => {
    solve()
  }, []) // Sadece ilk yüklemede çalışsın

  // Canvas çizimi
  useEffect(() => {
    const canvas = canvasRef.current
    if (!canvas) return
    
    const ctx = canvas.getContext('2d')
    const W = canvas.width
    const H = canvas.height
    
    ctx.fillStyle = '#0a0a15'
    ctx.fillRect(0, 0, W, H)
    
    const E = parseFloat(energy) || 100
    const Lo = parseFloat(xStart) || 0
    const Ls = parseFloat(xEnd) || 20
    
    if (Lo >= Ls) return
    
    const pad = 50
    const pW = W - pad * 2
    const pH = H - pad * 2
    
    let maxY = E
    let minY = 0
    
    // Potansiyellerin min/max değerlerini kontrol et (negatif potansiyeller için)
    potentials.forEach(p => { 
      if (p.v > maxY) maxY = p.v
      if (p.v < minY) minY = p.v
    })
    
    if (phi.length > 0) {
      for (let i = 0; i < 10000; i++) {
        if (phi[i] > maxY) maxY = phi[i]
        if (phi[i] < minY) minY = phi[i]
      }
    }
    
    // Alt ve üst sınırları ayarla
    if (minY >= 0) minY = -maxY * 0.1
    maxY *= 1.15
    minY *= 1.15
    
    const toX = x => pad + ((x - Lo) / (Ls - Lo)) * pW
    const toY = y => pad + pH - ((y - minY) / (maxY - minY)) * pH
    
    // Grid
    ctx.strokeStyle = '#1a1a2e'
    ctx.lineWidth = 1
    for (let i = 0; i <= 10; i++) {
      ctx.beginPath()
      ctx.moveTo(pad + pW * i / 10, pad)
      ctx.lineTo(pad + pW * i / 10, H - pad)
      ctx.stroke()
      ctx.beginPath()
      ctx.moveTo(pad, pad + pH * i / 10)
      ctx.lineTo(W - pad, pad + pH * i / 10)
      ctx.stroke()
    }
    
    // X ekseni
    ctx.strokeStyle = '#4a9eff'
    ctx.lineWidth = 1
    ctx.beginPath()
    ctx.moveTo(pad, toY(0))
    ctx.lineTo(W - pad, toY(0))
    ctx.stroke()
    
    // Duvarlar
    ctx.strokeStyle = '#00ff88'
    ctx.lineWidth = 3
    ctx.beginPath()
    ctx.moveTo(toX(Lo), toY(E))
    ctx.lineTo(toX(Lo), toY(0))
    ctx.stroke()
    ctx.beginPath()
    ctx.moveTo(toX(Ls), toY(E))
    ctx.lineTo(toX(Ls), toY(0))
    ctx.stroke()
    
    // Potansiyeller
    potentials.forEach(p => {
      ctx.strokeStyle = '#ffff00'
      ctx.lineWidth = 2
      // Sol dikey çizgi
      ctx.beginPath()
      ctx.moveTo(toX(p.x0), toY(0))
      ctx.lineTo(toX(p.x0), toY(p.v))
      ctx.stroke()
      // Sağ dikey çizgi
      ctx.beginPath()
      ctx.moveTo(toX(p.xs), toY(p.v))
      ctx.lineTo(toX(p.xs), toY(0))
      ctx.stroke()
      // Üst/alt yatay çizgi (kırmızı)
      ctx.strokeStyle = '#ff4444'
      ctx.beginPath()
      ctx.moveTo(toX(p.x0), toY(p.v))
      ctx.lineTo(toX(p.xs), toY(p.v))
      ctx.stroke()
    })
    
    // Dalga fonksiyonu
    if (phi.length > 0 && phi.some(v => v !== 0)) {
      const dx = (Ls - Lo) / 10000
      
      ctx.save()
      ctx.beginPath()
      ctx.rect(pad, pad, pW, pH)
      ctx.clip()
      
      ctx.strokeStyle = '#00ffff'
      ctx.lineWidth = 2
      
      if (drawMode === 'line') {
        ctx.beginPath()
        for (let i = 0; i < 10000; i++) {
          const x = Lo + i * dx
          const px = toX(x)
          const py = toY(phi[i])
          if (i === 0) ctx.moveTo(px, py)
          else ctx.lineTo(px, py)
        }
        ctx.stroke()
      } else {
        ctx.fillStyle = '#00ffff'
        for (let i = 0; i < 10000; i += 3) {
          const x = Lo + i * dx
          ctx.fillRect(toX(x) - 1, toY(phi[i]) - 1, 3, 3)
        }
      }
      
      ctx.restore()
    }
    
    // Etiketler
    ctx.fillStyle = '#888'
    ctx.font = '12px monospace'
    ctx.textAlign = 'left'
    ctx.fillText(`E: ${E}`, 10, 20)
    ctx.fillText(`Lo: ${Lo}`, pad, H - 10)
    ctx.textAlign = 'right'
    ctx.fillText(`Ls: ${Ls}`, W - pad, H - 10)
    ctx.fillText(maxY.toFixed(1), pad - 5, pad + 12)
    ctx.fillText(minY.toFixed(1), pad - 5, H - pad)
    
  }, [energy, xStart, xEnd, potentials, phi, drawMode])

  // Schrödinger çöz - VB6'ya tam sadık
  const solve = () => {
    let E = parseFloat(energy)
    const Lo = parseFloat(xStart)
    const Ls = parseFloat(xEnd)
    
    if (isNaN(E) || isNaN(Lo) || isNaN(Ls) || Lo >= Ls) {
      setStatusMessage('Geçerli değerler girin')
      setStatusType('error')
      return
    }
    
    // Negatif enerji kontrolü - pozitife çevir
    if (E < 0) {
      E = Math.abs(E)
      setEnergy(E.toString())
    }
    
    if (E === 0) {
      setStatusMessage('Enerji sıfır olamaz')
      setStatusType('error')
      return
    }
    
    setIsCalculating(true)
    setStatusMessage('Hesaplanıyor...')
    setStatusType('info')
    
    setTimeout(() => {
      // Hassasiyet değerleri - VB6'daki gibi
      const hassasiyet = precision === 1 ? 4 : precision === 2 ? 5 : 6
      const hassasiyet2 = precision === 1 ? 7000 : precision === 2 ? 8000 : 9000
      
      const dx = (Ls - Lo) / 10000
      const azArt = changeMode === 'increase' ? 1 : -1
      const neDegis = variable === 'energy' ? 1 : 0
      const mass = Math.pow(10, massExponent)
      
      // Global phi array - VB6'daki gibi
      let phiArr = new Array(10200).fill(0)
      phiArr[0] = 0
      phiArr[1] = 1 / Math.pow(10, hassasiyet)
      
      let E2 = E
      let found = false
      let maxIter = 10000
      
      // Ana döngü - VB6'daki Do...Loop
      for (let iter = 0; iter < maxIter && !found; iter++) {
        
        // x_ her iterasyonda sıfırla - VB6'daki gibi
        let x_ = Lo
        
        // Phi hesapla - VB6: For i = 1 To 10198
        for (let i = 1; i <= 10198; i++) {
          
          if (potentials.length === 0) {
            // Potansiyel yok
            phiArr[i + 1] = 2 * phiArr[i] - phiArr[i - 1] - 2 * mass * dx * dx * E2 * phiArr[i]
          } else {
            // Potansiyel var
            let inPot = false
            let V = 0
            
            for (const pot of potentials) {
              if (x_ >= pot.x0 && x_ < pot.xs) {
                inPot = true
                V = pot.v
                break
              }
            }
            
            if (inPot) {
              if (E2 >= V) {
                phiArr[i + 1] = 2 * phiArr[i] - phiArr[i - 1] - 2 * mass * dx * dx * (E2 - V) * phiArr[i]
              } else {
                phiArr[i + 1] = 2 * phiArr[i] - phiArr[i - 1] + 2 * mass * dx * dx * (V - E2) * phiArr[i]
              }
            } else {
              phiArr[i + 1] = 2 * phiArr[i] - phiArr[i - 1] - 2 * mass * dx * dx * E2 * phiArr[i]
            }
          }
          
          x_ += dx
        }
        
        // Parametre güncelle - VB6'daki gibi hesaplamadan SONRA
        if (neDegis === 1) {
          E2 = E2 + azArt * E * 0.05
        } else {
          phiArr[1] = phiArr[1] + azArt * (1 / Math.pow(10, hassasiyet + 1))
        }
        
        // Sınır kontrolü
        if (neDegis === 1) {
          // Enerji sadece pozitif olabilir
          if (E2 <= 0 || E2 >= 2 * E) {
            setStatusMessage('Değer Bulunamadı')
            setStatusType('error')
            found = true
            break
          }
        } else {
          const thresh = 1 / Math.pow(10, hassasiyet - 2)
          if (Math.abs(phiArr[9999]) > thresh) {
            setStatusMessage('Değer yaklaşık olarak bulundu')
            setStatusType('success')
            found = true
            break
          }
        }
        
        // Yakınsama kontrolü - VB6: If i > hassasiyet2 Then If phi(i) < threshold
        const threshold = 1 / Math.pow(10, hassasiyet - 2)
        if (Math.abs(phiArr[hassasiyet2]) < threshold) {
          setStatusMessage('Değer yaklaşık olarak bulundu')
          setStatusType('success')
          found = true
          break
        }
      }
      
      if (!found) {
        setStatusMessage('Maksimum iterasyon')
        setStatusType('warning')
      }
      
      // İstatistik
      let mx = -Infinity, mn = Infinity
      for (let i = 0; i < 10000; i++) {
        if (phiArr[i] > mx) mx = phiArr[i]
        if (phiArr[i] < mn) mn = phiArr[i]
      }
      
      let cross = 0
      for (let i = 1; i < hassasiyet2; i++) {
        if (phiArr[i] * phiArr[i-1] < 0) cross++
      }
      
      // Debug: phi değerlerini kontrol et
      console.log('Hesaplama bitti:', {
        E2,
        'phi[1]': phiArr[1],
        'phi[5000]': phiArr[5000],
        'phi[9999]': phiArr[9999],
        'max': mx,
        'min': mn
      })
      
      // Phi değerlerini normalize et - max değer E'nin %30'u olsun
      const maxAbs = Math.max(Math.abs(mx), Math.abs(mn))
      if (maxAbs > 0 && maxAbs < E * 0.1) {
        const scale = (E * 0.3) / maxAbs
        for (let i = 0; i < 10200; i++) {
          phiArr[i] = phiArr[i] * scale
        }
        // Yeniden max/min hesapla
        mx = mx * scale
        mn = mn * scale
        console.log('Normalize edildi, yeni max:', mx, 'min:', mn)
      }
      
      setResults({
        realEnergy: E2.toExponential(6),
        realPhi1: phiArr[1].toExponential(6),
        phiMax: mx.toExponential(6),
        phiMin: mn.toExponential(6),
        phi9999: phiArr[9999].toExponential(6),
        level: cross + 1
      })
      
      setPhi([...phiArr])
      setIsCalculating(false)
      
    }, 100)
  }

  const addPot = () => {
    let v = parseFloat(newPotential.v)
    const x0 = parseFloat(newPotential.x0)
    const xs = parseFloat(newPotential.xs)
    const Lo = parseFloat(xStart)
    const Ls = parseFloat(xEnd)
    
    if (isNaN(v) || isNaN(x0) || isNaN(xs)) { alert('Geçerli değer girin'); return }
    
    // Negatif potansiyel girilirse pozitife çevir
    if (v < 0) {
      v = Math.abs(v)
    }
    
    if (x0 < Lo || xs > Ls || x0 >= xs) { alert('Aralık hatalı'); return }
    
    setPotentials([...potentials, { v, x0, xs }])
    setNewPotential({ v: '', x0: '', xs: '' })
    setShowPotentialModal(false)
    
    // Otomatik hesapla
    setTimeout(() => solve(), 100)
  }

  const clearAll = () => {
    setPhi([])
    setResults({})
    setStatusMessage('')
    setPotentials([])
  }

  return (
    <div className="app">
      <header className="header">
        <h1>⚛️ Quantum Mechanics</h1>
        <p>Schrödinger Denklemi Çözücü</p>
      </header>
      
      <div className="main-container">
        <div className="left-panel">
          <section>
            <h3>📊 Parametreler</h3>
            <div className="input-group">
              <label>Enerji (E)</label>
              <input type="number" value={energy} onChange={e => setEnergy(e.target.value)} />
            </div>
            <div className="input-row">
              <div className="input-group">
                <label>Lo (Başlangıç)</label>
                <input type="number" value={xStart} onChange={e => setXStart(e.target.value)} />
              </div>
              <div className="input-group">
                <label>Ls (Bitiş)</label>
                <input type="number" value={xEnd} onChange={e => setXEnd(e.target.value)} />
              </div>
            </div>
            <div className="input-group">
              <label>Kütle Üssü (10^n): {massExponent}</label>
              <input type="range" min="-10" max="10" value={massExponent} onChange={e => setMassExponent(+e.target.value)} />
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
                {[1,2,3].map(p => <label key={p}><input type="radio" checked={precision===p} onChange={() => setPrecision(p)} /> {p}</label>)}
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
              {potentials.length === 0 ? <div className="empty">Potansiyel yok</div> : potentials.map((p,i) => (
                <div key={i} style={{display:'flex',justifyContent:'space-between',padding:'4px 0'}}>
                  <span>V={p.v}, X₀={p.x0}, Xₛ={p.xs}</span>
                  <button className="delete-btn" onClick={() => {
                    setPotentials(potentials.filter((_,j)=>j!==i))
                    setTimeout(() => solve(), 100)
                  }}>×</button>
                </div>
              ))}
            </div>
            <div className="btn-row">
              <button className="btn btn-primary" onClick={() => setShowPotentialModal(true)}>+ Ekle</button>
              <button className="btn btn-danger" onClick={() => {
                setPotentials([])
                setTimeout(() => solve(), 100)
              }}>Temizle</button>
            </div>
          </section>
          
          <div className="actions">
            <button className="btn btn-success btn-large" onClick={solve} disabled={isCalculating}>
              {isCalculating ? '⏳ Hesaplanıyor...' : '🔬 Fonksiyonu Bul'}
            </button>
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
              <div className="result-card" style={{borderColor:'#4a9eff'}}><div className="label">Gerçek Enerji</div><div className="value" style={{color:'#4a9eff'}}>{results.realEnergy || '—'}</div></div>
              <div className="result-card" style={{borderColor:'#00ff88'}}><div className="label">Gerçek Phi(1)</div><div className="value" style={{color:'#00ff88'}}>{results.realPhi1 || '—'}</div></div>
              <div className="result-card" style={{borderColor:'#ffaa00'}}><div className="label">Phi Max</div><div className="value" style={{color:'#ffaa00'}}>{results.phiMax || '—'}</div></div>
              <div className="result-card" style={{borderColor:'#ff6b6b'}}><div className="label">Phi Min</div><div className="value" style={{color:'#ff6b6b'}}>{results.phiMin || '—'}</div></div>
              <div className="result-card" style={{borderColor:'#aa66ff'}}><div className="label">Phi(9999)</div><div className="value" style={{color:'#aa66ff'}}>{results.phi9999 || '—'}</div></div>
              <div className="result-card" style={{borderColor:'#ff66aa'}}><div className="label">Enerji Seviyesi</div><div className="value" style={{color:'#ff66aa'}}>{results.level || '—'}</div></div>
            </div>
          </div>
        </div>
      </div>
      
      {showPotentialModal && (
        <div className="modal-overlay" onClick={() => setShowPotentialModal(false)}>
          <div className="modal" onClick={e => e.stopPropagation()}>
            <h3>Potansiyel Ekle</h3>
            <div className="input-group"><label>V</label><input type="number" value={newPotential.v} onChange={e => setNewPotential({...newPotential, v: e.target.value})} /></div>
            <div className="input-group"><label>X₀</label><input type="number" value={newPotential.x0} onChange={e => setNewPotential({...newPotential, x0: e.target.value})} /></div>
            <div className="input-group"><label>Xₛ</label><input type="number" value={newPotential.xs} onChange={e => setNewPotential({...newPotential, xs: e.target.value})} /></div>
            <div className="btn-row"><button className="btn btn-success" onClick={addPot}>Ekle</button><button className="btn btn-gray" onClick={() => setShowPotentialModal(false)}>İptal</button></div>
          </div>
        </div>
      )}
      
      {showPhiModal && (
        <div className="modal-overlay" onClick={() => setShowPhiModal(false)}>
          <div className="modal" style={{width:'400px',maxHeight:'70vh'}} onClick={e => e.stopPropagation()}>
            <h3>{phiViewRange === 'main' ? 'Phi (0-9999)' : 'Phi (10000-10199)'}</h3>
            <div style={{maxHeight:'400px',overflow:'auto',background:'#0a0a15',padding:'10px',borderRadius:'6px',fontSize:'11px'}}>
              {phi.length > 0 && Array.from({length: phiViewRange === 'main' ? 10000 : 200}, (_,i) => {
                const idx = phiViewRange === 'main' ? i : 10000 + i
                return <div key={idx}>phi({idx}) = {phi[idx]?.toExponential(8)}</div>
              })}
            </div>
            <div className="btn-row" style={{marginTop:'10px'}}>
              <button className="btn btn-primary" onClick={() => setPhiViewRange('main')}>0-9999</button>
              <button className="btn btn-danger" onClick={() => setPhiViewRange('ext')}>10000+</button>
              <button className="btn btn-gray" onClick={() => setShowPhiModal(false)}>Kapat</button>
            </div>
          </div>
        </div>
      )}
      
      <footer><p>Quantum Mechanics | Bayram Kotan</p></footer>
    </div>
  )
}

export default App
