# ⚛️ Quantum Mechanics - Schrödinger Denklemi Çözücü

Zamandan bağımsız Schrödinger denklemini sonlu farklar yöntemiyle çözen interaktif web uygulaması.

🌐 **[Canlı Demo](https://bayramkotan.github.io/quantum/)**

![Quantum Mechanics](https://img.shields.io/badge/React-18-blue?logo=react)
![Vite](https://img.shields.io/badge/Vite-5-purple?logo=vite)
![License](https://img.shields.io/badge/License-MIT-green)

## ✨ Özellikler

- 🔬 **Dalga Fonksiyonu Hesaplama** - Sonsuz potansiyel kuyusunda Schrödinger denkleminin sayısal çözümü
- 📊 **Potansiyel Bariyerler** - Özel potansiyel bölgeleri tanımlama
- 🎨 **Gerçek Zamanlı Görselleştirme** - Canvas ile dalga fonksiyonu çizimi
- 💾 **Dosya İşlemleri** - JSON kayıt/yükleme ve CSV export
- 📱 **Responsive Tasarım** - Mobil uyumlu arayüz

## 🚀 Kurulum

```bash
# Repoyu klonla
git clone https://github.com/bayramkotan/quantum.git
cd quantum

# Bağımlılıkları yükle
npm install

# Geliştirme sunucusunu başlat
npm run dev
```

## 📖 Kullanım

1. **Parametreleri Girin:**
   - Enerji (E): Parçacığın enerjisi
   - Lo: Başlangıç noktası
   - Ls: Bitiş noktası

2. **Potansiyel Ekleyin (opsiyonel):**
   - V: Potansiyel değeri
   - X₀, Xₛ: Potansiyel bölgesi

3. **Hesapla:** "Fonksiyonu Bul" butonuna tıklayın

## 🧮 Fizik

Uygulama şu denklemi çözer:

```
-ℏ²/2m · d²ψ/dx² + V(x)ψ = Eψ
```

Sonlu farklar yaklaşımı:

```
ψ(i+1) = 2ψ(i) - ψ(i-1) - 2m(dx)²(E-V)/ℏ² · ψ(i)
```

## 🛠️ Teknolojiler

- **React 18** - UI framework
- **Vite** - Build tool
- **Canvas API** - Grafik çizimi
- **GitHub Actions** - CI/CD

## 📁 Proje Yapısı

```
quantum/
├── src/
│   ├── App.jsx      # Ana bileşen
│   ├── App.css      # Stiller
│   ├── main.jsx     # Entry point
│   └── index.css    # Global stiller
├── .github/
│   └── workflows/
│       └── deploy.yml
├── index.html
├── package.json
└── vite.config.js
```

## 👨‍💻 Yazar

**Bayram Kotan**

## 📄 Lisans

MIT License
