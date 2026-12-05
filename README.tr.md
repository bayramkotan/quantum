<div align="center">

# Quantum

**Tek boyutlu Schrödinger denklemi için etkileşimli çözücü:<br>sonsuz kuyular, potansiyel bariyerleri, tünelleme, enerji bantları ve zaman evrimi — tarayıcıda.**

[![Deploy](https://github.com/bayramkotan/quantum/actions/workflows/deploy.yml/badge.svg)](https://github.com/bayramkotan/quantum/actions/workflows/deploy.yml)
[![Release](https://img.shields.io/github/v/release/bayramkotan/quantum?color=2b3fcf&label=s%C3%BCr%C3%BCm)](https://github.com/bayramkotan/quantum/releases)
[![Lisans: MIT](https://img.shields.io/badge/lisans-MIT-15233b.svg)](LICENSE)
![React 18](https://img.shields.io/badge/React-18-15233b?logo=react&logoColor=white)
![Vite 5](https://img.shields.io/badge/Vite-5-15233b?logo=vite&logoColor=white)

[**Uygulamayı aç**](https://bayramkotan.github.io/quantum/) &nbsp;·&nbsp; [English README](README.md) &nbsp;·&nbsp; [Değişiklik günlüğü](CHANGELOG.md)

<img src="docs/screenshot-paper.png" alt="Quantum: basamak ve bariyer içeren kuyuda n = 14 özdurumu, kendi enerji seviyesinde çizilmiş; sağda seviye merdiveni" width="100%">

</div>

---

Quantum, iki sonsuz yüksek duvar arasına hapsolmuş bir parçacığın durağan hâllerini çizer; kuyunun
içine istediğiniz kadar dikdörtgen potansiyel bloğu koyabilirsiniz. Bir enerji yazarsınız; program en
yakın özdurumu bulur, dalga fonksiyonu ψ(x)’i ve olasılık yoğunluğu |ψ(x)|²’yi kendi enerji seviyesinde
çizer, tüm spektrumu grafiğin yanında listeler ve parçacığın ne kadarının klasik fiziğin “olamaz”
dediği yerlerde bulunduğunu söyler.

Program, **2009’da İstanbul Üniversitesi’nde Visual Basic 6 ile yazılan** uygulamanın web sürümüdür.
Bu sürüm, orijinalin bütün kontrollerini korur — enerji, duvarlar, kütle üssü, *Değişen / Değişim /
Hassasiyet*, çizgi ya da nokta çizimi, phi değerleri penceresi, periyodik tekrar, kaydetme ve tablo
olarak dışa aktarma — ve sayısal çekirdeği hiçbir seviyeyi atlamayacak biçimde yeniden kurar.

## İçindekiler

- [Özellikler](#özellikler)
- [Görüntüler](#görüntüler)
- [Fizik](#fizik)
- [Çözücü nasıl çalışır](#çözücü-nasıl-çalışır)
- [Doğruluk](#doğruluk)
- [Kullanım](#kullanım)
- [Hazır örnekler](#hazır-örnekler)
- [Dosyalar, bağlantılar ve kısayollar](#dosyalar-bağlantılar-ve-kısayollar)
- [VB6’dan web’e](#vb6dan-webe)
- [Geliştirme](#geliştirme)
- [Sürüm yayınlama](#sürüm-yayınlama)
- [Lisans](#lisans)

## Özellikler

**Çözücü**
- Orijinaldeki 10 000 adımlık ızgarada (artı sağ duvarın ötesindeki 200 nokta) Numerov integrasyonu.
- Sturm düğüm sayımı ve ikiye bölme ile özdeğerler — aralığa alınmış, monoton, hiçbir seviyeyi kaçırmaz.
- *Fonksiyonu bul*, VB6’daki düğme gibi enerjinizden yukarı ya da aşağı doğru arar.
- Sabit enerji kipi (*Değişen: Phi(1)*), ψ’yi herhangi bir enerjide atar ve ψ(Ls)’nin sıfırlanıp sıfırlanmadığını bildirir.
- 10⁻¹⁰’dan 10¹⁰’a kütle (ħ = 1), üç hassasiyet düzeyi, otomatik çözünürlük koruması.
- Negatif enerji ve potansiyeller mutlak değerleriyle alınır.

**Sonucu görmek**
- Enerji diyagramı görünümü: her ψₙ, ders kitaplarındaki gibi kendi seviyesinde; ya da ham ψ(x) görünümü.
- Grafikle aynı enerji eksenini paylaşan, tıklanabilir seviye merdiveni; neredeyse dejenere çiftler yan yana çizilir.
- Klasik olarak yasak bölgeler (V > E) gölgeli, potansiyeller taralı, sonsuz duvarlar çift taralı.
- Tüm seviyeler bir arada, çizgi ya da nokta çizimi, imleçle x, V, ψ ve |ψ|² okuma.
- Beklenen değerler: ⟨x⟩, Δx, ⟨T⟩, ⟨V⟩, yasak bölgede bulunma olasılığı, ψ maks/min.
- Kuyu boşken analitik enerji ve bağıl hata sayısal değerin yanında gösterilir.

**Zaman evrimi**
- Seviyelere Shift ile tıklayıp süperpozisyon kurun, |Ψ(x, t)|² ve Re Ψ’yi oynatın: çift kuyuda
  parçacığın bariyerin içinden bir o yana bir bu yana tünellediğini izleyin.

**Çalışırken**
- Potansiyel blokları tabloda yerinde düzenlenir; Kronig–Penney enerji bantları dahil sekiz hazır örnek.
- Ayarları JSON olarak kaydetme ve açma, kurulumu bağlantı olarak paylaşma, CSV (Excel’de açılır) ve PNG indirme.
- Sanallaştırılmış tam ψ tablosu (0–9999 ve 10000–10199).
- Türkçe ve İngilizce arayüz; *kâğıt* ve *kara tahta* temaları; telefonda da çalışır.

## Görüntüler

<table>
<tr>
<td width="50%"><img src="docs/kronig-penney.png" alt="Kronig–Penney örgüsü: sekiz bariyer, en alt seviyeler sekizli bir bant oluşturur"></td>
<td width="50%"><img src="docs/double-well-evolution.png" alt="Çift kuyu: en alt üç seviyenin süperpozisyonu zamanla değişiyor"></td>
</tr>
<tr>
<td><b>Kronig–Penney.</b> Sekiz özdeş bariyer kuyu boyunca tekrarlanır; seviyeler sekizli bantlarda toplanır — katılardaki bant yapısının tek boyutlu kökeni.</td>
<td><b>Çift kuyu, zaman evrimi.</b> En alt iki durum neredeyse dejeneredir. Süperpozisyonları bariyerin içinden bir kuyudan ötekine geçer.</td>
</tr>
</table>

<img src="docs/screenshot-board.png" alt="Kara tahta teması, İngilizce arayüz: basamaklı harmonik potansiyel ve on iki seviyenin tamamı" width="100%">

<sub>Kara tahta teması, İngilizce arayüz: basamaklı harmonik potansiyel, tüm seviyeler çizili. Seviyeler, kuantum harmonik osilatördeki gibi neredeyse eşit aralıklıdır.</sub>

## Fizik

Program, tek boyutta zamandan bağımsız Schrödinger denklemini çözer:

$$-\frac{\hbar^2}{2m}\,\frac{d^2\psi}{dx^2} + V(x)\,\psi(x) = E\,\psi(x).$$

Birimler $\hbar = 1$ ve $m = 10^{\,n}$ olacak şekildedir; *n* kütle üssüdür. Parçacık $L_o$ ve $L_s$’deki
sonsuz duvarlar arasındadır, dolayısıyla

$$\psi(L_o) = \psi(L_s) = 0 .$$

Kuyunun içinde $V(x)$, eklediğiniz bloklar dışında sıfırdır. Her bloğun bir yüksekliği $V$ ve bir
aralığı $[X_0, X_s)$ vardır; bloklar çakışırsa, orijinal programdaki gibi listedeki ilk blok geçerlidir.
*Periyodik tekrarla* açıkken $L_o$’dan son bloğun sağ kenarına kadar olan desen tüm kuyuyu kaplar.

Boş kuyu için çözüm kapalı biçimde bilinir:

$$E_n = \frac{n^2 \pi^2 \hbar^2}{2 m L^2}, \qquad \psi_n(x) = \sqrt{\tfrac{2}{L}}\,\sin\!\frac{n\pi (x - L_o)}{L},$$

ve uygulama bunu sürekli bir sağlama olarak sayısal sonucun yanında gösterir.

$E < V$ olan yerde çözüm artık salınmaz, söner: $\psi \sim e^{-\kappa x}$, $\kappa = \sqrt{2m(V - E)}/\hbar$.
Yeterince ince bir bariyer, öbür tarafta sıfırdan farklı bir genlik bırakır: **tünelleme**. *Yasak
bölgede bulunma* değeri

$$P_{V>E} = \int_{V(x) > E} |\psi(x)|^2\,dx$$

olarak hesaplanır: aynı enerjideki klasik bir parçacığın asla bulunamayacağı yerlerdeki pay.

## Çözücü nasıl çalışır

**Izgara.** Kuyu boyunca $N = 10\,000$ adım, $\Delta x = (L_s - L_o)/N$, ve $L_s$’nin ötesinde, duvar
olmasaydı dalganın nasıl süreceğini gösteren 200 nokta daha (VB6 penceresindeki *10000–10199* aralığı).

**İntegrasyon.** Denklemi $\psi'' = -k^2(x)\,\psi$, $k^2 = 2m(E - V)$ olarak yazarsak Numerov adımı

$$\psi_{i+1}\Big(1 + \tfrac{h^2}{12}k^2_{i+1}\Big) = 2\psi_i\Big(1 - \tfrac{5h^2}{12}k^2_i\Big) - \psi_{i-1}\Big(1 + \tfrac{h^2}{12}k^2_{i-1}\Big)$$

olur; başlangıç $\psi_0 = 0$ ve $\psi_1 = 10^{-p}$’dir (*p*’yi hassasiyet seçer). Yüksek bir bariyerin
altında $10^{150}$’yi aşan değerler anında yeniden ölçeklenir; en ağır kütlelerde bile taşma olmaz.

**Özdeğerleri bulmak.** Sturm salınım teoremine göre $\psi(x; E)$’nin $(L_o, L_s]$ üzerindeki işaret
değişimi sayısı, $E$’nin altındaki özdeğer sayısına eşittir. Buna $\mathcal N(E)$ diyelim:

- *Fonksiyonu bul, Artır*: $n = \mathcal N(E) + 1$, enerjinizin üstündeki ilk seviye;
- *Fonksiyonu bul, Azalt*: $n = \mathcal N(E)$, enerjinize eşit ya da altındaki en yakın seviye;
- $E_n$, $\mathcal N \ge n$ olana kadar üst sınır ikiye katlanarak aralığa alınır, sonra seçilen
  toleransa ($10^{-6}$, $10^{-9}$ ya da $10^{-12}$, bağıl) kadar ikiye bölünür.

Sayım $E$’ye göre monoton olduğundan arama bir seviyeyi atlayamaz ya da yanlış seviyede duramaz;
çift kuyudaki gibi neredeyse dejenere çiftlerde bile.

**Normalizasyon ve gözlenebilirler.** Durumlar $\int |\psi|^2 dx = 1$ olacak biçimde ölçeklenir
(yamuk kuralı). Bunlardan $\langle x\rangle$, $\Delta x = \sqrt{\langle x^2\rangle - \langle x\rangle^2}$,
$\langle V\rangle$, $\langle T\rangle = E - \langle V\rangle$ ve $P_{V>E}$ hesaplanır.

**Zaman evrimi.** Seçilen seviyeler $S$ için

$$\Psi(x,t) = \frac{1}{\sqrt{|S|}} \sum_{n \in S} \psi_n(x)\, e^{-iE_n t/\hbar}$$

çizilir; saat, en yavaş vuru $2\pi\hbar / (E_{\max} - E_{\min})$ 1× hızda yaklaşık sekiz saniye sürecek
şekilde işler.

## Doğruluk

Boş kuyu, $L_o = 0$, $L_s = 20$, $m = 1$, hassasiyet 3 — sayısal enerji ile $E_n = n^2\pi^2/(2L^2)$ karşılaştırması:

| n | Analitik $E_n$ | Sayısal | Bağıl hata |
|--:|--:|--:|--:|
| 1 | 0.01233700550 | 0.01233700525 | 2.0 × 10⁻⁸ |
| 2 | 0.04934802201 | 0.04934802217 | 3.3 × 10⁻⁹ |
| 3 | 0.1110330495 | 0.1110330496 | 6.8 × 10⁻¹⁰ |
| 5 | 0.3084251375 | 0.3084251376 | 2.0 × 10⁻¹⁰ |
| 10 | 1.233700550 | 1.233700550 | 6.7 × 10⁻¹¹ |
| 20 | 4.934802201 | 4.934802201 | 3.3 × 10⁻¹¹ |

Otomatik testler (`npm test`) bu seviyeleri, normalizasyonu, düğüm sayılarını, 1/m ölçeklenmesini, iki
arama yönünü, negatif girdileri, tünelleme ağırlığını, sonlu kuyunun bağlı durumunu ve periyodik
döşemeyi denetler. Her sürümde, hiçbir şey yayınlanmadan önce çalışırlar.

## Kullanım

1. **Kuyuyu kurun.** Enerji *E*, duvarlar *Lo* ve *Ls*, kütle üssü. Uygulamak için Enter’a basın ya da alandan çıkın.
2. **Arama biçimini seçin.** *Değişen: Enerji*, enerjinizden yukarı (*Artır*) ya da aşağı (*Azalt*)
   bir özdurum bulur. *Değişen: Phi(1)* enerjiyi sabit tutar ve ψ’nin orada nasıl göründüğünü gösterir —
   durum satırı sınır koşulunun sağlanıp sağlanmadığını söyler.
3. **Potansiyel ekleyin.** Tabloda *V*, *X₀*, *Xₛ* değerlerini düzenleyin, satır ekleyip silin ya da
   bir örnekle başlayın. Her değişiklikte hesap yenilenir; *Fonksiyonu bul* görünümü arama sonucuna döndürür.
4. **Spektrumu gezin.** Bir seviyeyi göstermek için merdivende tıklayın ya da ↑ ↓ tuşlarını kullanın.
5. **Hareketi izleyin.** İki ya da daha fazla basamağa Shift ile tıklayıp *Oynat*’a basın.

| Kontrol | VB6 orijinalinde | Ne yapar |
|---|---|---|
| Enerji E | `Text1` | Özdeğer aramasının başlangıcı |
| Sol / sağ duvar | `Text2`, `Text3` | Sonsuz duvarların konumu |
| Kütle üssü | `Text4` + UpDown | $m = 10^n$ |
| Değişen: Enerji / Phi(1) | `Option5`, `Option6` | Özdeğer araması ya da sabit enerjide atış |
| Değişim: Artır / Azalt | `Option3`, `Option4` | Üstteki ilk seviye ya da alttaki en yakın seviye |
| Hassasiyet 1 / 2 / 3 | `Option7–9` | Başlangıç eğimi $10^{-4..-6}$ ve ikiye bölme toleransı |
| Çizgi / Nokta | `Option1`, `Option2` | ψ’nin nasıl çizileceği |
| Periyodik tekrarla | `Check1` | Blok desenini kuyu boyunca döşer |
| Potansiyel tablosu | `List1–3` | Her bloğun yüksekliği, başı ve sonu |
| ψ değerleri | *Phi değerini öğren* menüsü | 10 200 ızgara değerinin tablosu |
| CSV indir | *Excel olarak kaydet* | Her ızgara noktası için x, V, ψ, \|ψ\|² |
| Aç / Kaydet | *Aç / Kaydet* | Ayarlar JSON dosyası olarak |

## Hazır örnekler

| Örnek | Neye bakmalı |
|---|---|
| Varsayılan: basamak ve bariyer | E ≈ 4.23’te V = 5 bariyerinin solunda tutulan, bariyere sızan durum |
| Boş sonsuz kuyu | Sinüs dalgaları; analitik değeri sayısal enerjiyle karşılaştırın |
| Tek bariyer | Bariyer tepesinin altındaki seviyeler neredeyse çiftler hâlinde; üstünde açılırlar |
| Çift kuyu | Tünellemeyle ayrılan simetrik ve antisimetrik çiftler; en alt ikisini oynatın |
| Potansiyel basamağı | Kinetik enerjinin düştüğü yerde dalga boyu uzar, genlik büyür |
| Sonlu kare kuyu | Kenarların altında bağlı durumlar, kuyu duvarlarına uzanan kuyruklar |
| Harmonik basamak yaklaşımı | $\tfrac12 m\omega^2 x^2$’deki gibi neredeyse eşit aralıklı seviyeler |
| Kronig–Penney | Boşluklarla ayrılmış sekizer seviyelik izinli bantlar |

## Dosyalar, bağlantılar ve kısayollar

- **Kurulumu paylaşın.** Adres çubuğu her zaman güncel ayarları taşır; *Bağlantıyı kopyala* onu panoya koyar.
- **Ayar dosyası.** *Kaydet*, `quantum-config.json` yazar:

  ```json
  {
    "format": "quantum-config",
    "version": "0.0.2",
    "E": 4, "Lo": 0, "Ls": 20, "massExponent": 0,
    "variable": "energy", "direction": "increase", "precision": 2,
    "periodic": false,
    "blocks": [ { "v": 2, "x0": 8, "xs": 15 }, { "v": 5, "x0": 5, "xs": 8 } ]
  }
  ```

- **CSV.** 10 201 ızgara noktasının (kuyu ve ötesindeki 200 nokta) tümü için `i, x, V, psi, psi2` sütunları.
- **Klavye.** ↑ / ↓ seviyeler arasında gezer, Boşluk zaman evrimini oynatır ya da duraklatır.

## VB6’dan web’e

Orijinal `Form1.frm` (yaklaşık 2 400 satır), enerjiyi her seferinde %5 artırıyor ve 8 000. noktadaki ψ
bir eşiğin altına düşünce duruyordu. Bu alt seviyelerde işe yarıyordu, ama bir seviyenin üstünden
atlayabiliyor ya da yanlış seviyenin yakınında durabiliyordu; bariyerin altında da çözümün sönmesi
gereken yerde denklemin salınan biçimini kullanıyordu. Yeni sürüm ekrandaki girdileri ve sözcükleri
korur, çekirdeği değiştirir:

| | VB6 (2009) | Quantum web (2026) |
|---|---|---|
| İntegratör | İkinci mertebe sonlu fark | Numerov, dördüncü mertebe |
| Seviye arama | Sabit %5 enerji adımı | Sturm düğüm sayımı + ikiye bölme |
| Bariyer altında (E < V) | Salınan biçim | Sönen biçim — tünelleme |
| Çıktı | Normalize edilmemiş ψ | Normalize ψ, \|ψ\|², gözlenebilirler |
| Spektrum | Her seferinde tek seviye | Tüm merdiven, dejenereler ayrışmış |
| Dinamik | — | Zamanda süperpozisyonlar |

## Geliştirme

```bash
git clone https://github.com/bayramkotan/quantum.git
cd quantum
npm ci
npm run dev      # http://localhost:5173/quantum/
npm test         # çözücü testleri (Vitest)
npm run build    # dist/ içinde statik site
```

```
quantum/
├── index.html
├── public/favicon.svg
├── src/
│   ├── physics/solver.js        Numerov integratörü, düğüm sayımı, özdurumlar, gözlenebilirler
│   ├── components/
│   │   ├── Plot.jsx             canvas şekli: ızgara, taralı potansiyeller, ψ, |ψ|², imleç okuması
│   │   ├── Ladder.jsx           ortak enerji eksenindeki seviye merdiveni
│   │   ├── PotentialTable.jsx   düzenlenebilir blok listesi
│   │   └── PhiTable.jsx         sanallaştırılmış ψ tablosu
│   ├── lib/io.js                JSON / bağlantı / CSV / depolama yardımcıları
│   ├── presets.js               varsayılanlar ve hazır örnekler
│   ├── i18n.js                  Türkçe ve İngilizce metinler
│   ├── App.jsx
│   └── styles.css               kâğıt ve kara tahta temaları
├── tests/solver.test.js
└── .github/workflows/deploy.yml
```

Çözücü bağımlılığı olmayan saf JavaScript’tir ve tek başına kullanılabilir:

```js
import { makeProblem, searchFrom } from './src/physics/solver.js'

const problem = makeProblem({ Lo: 0, Ls: 20, blocks: [{ v: 5, x0: 5, xs: 8 }] })
const state = searchFrom(problem, 4, 'increase', 1e-9)
console.log(state.n, state.E, state.obs.forbidden)
```

## Sürüm yayınlama

`vX.Y.Z` etiketi gönderildiğinde `vX.Y.Z: GitHub Pages + Release` başlıklı tek bir iş akışı çalışır:
`npm ci` ile kurar, testleri çalıştırır, derler, siteyi GitHub Pages’e yayınlar ve derlenmiş siteyi
`quantum-vX.Y.Z-site.zip` olarak ekleyen bir GitHub Release oluşturur. İş akışı, Actions sekmesinden bir
sürüm numarası girilerek elle de çalıştırılabilir.

*Settings → Pages* altında **Source: GitHub Actions** seçili olmalıdır.

## Lisans

[MIT](LICENSE) © 2009, 2026 Bayram Kotan — [bayramkotan.com](https://bayramkotan.com)
