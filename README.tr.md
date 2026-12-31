<div align="center">

# Quantum

**Tek boyutlu Schrödinger denklemi için etkileşimli çözücü:<br>sonsuz kuyular, bariyerler, rampalar ve delta potansiyelleri, tünelleme, saçılma, enerji bantları, dalga paketleri ve zaman evrimi — tarayıcıda, masaüstünde ve komut satırında.**

`pip install qwell` &nbsp;·&nbsp; `cargo install qwell` &nbsp;·&nbsp; `npm install -g @bayramkotan/qwell`

[![PyPI](https://img.shields.io/pypi/v/qwell?color=2b3fcf&label=PyPI)](https://pypi.org/project/qwell/)
[![crates.io](https://img.shields.io/crates/v/qwell?color=2b3fcf&label=crates.io)](https://crates.io/crates/qwell)
[![npm](https://img.shields.io/npm/v/@bayramkotan/qwell?color=2b3fcf&label=npm)](https://www.npmjs.com/package/@bayramkotan/qwell)
[![Release](https://github.com/bayramkotan/quantum/actions/workflows/release.yml/badge.svg)](https://github.com/bayramkotan/quantum/actions/workflows/release.yml)
[![Lisans: MIT](https://img.shields.io/badge/lisans-MIT-15233b.svg)](https://github.com/bayramkotan/quantum/blob/main/LICENSE)

[**Uygulamayı aç**](https://bayramkotan.github.io/quantum/) &nbsp;·&nbsp; [English README](https://github.com/bayramkotan/quantum/blob/main/README.md) &nbsp;·&nbsp; [Değişiklik günlüğü](https://github.com/bayramkotan/quantum/blob/main/CHANGELOG.md)

<img src="https://bayramkotan.github.io/quantum/screens/screenshot-paper.png" alt="Quantum: basamak ve bariyer içeren kuyuda bir özdurum, kendi enerji seviyesinde çizilmiş; sağda seviye merdiveni" width="100%">

</div>

---

Quantum, iki sonsuz yüksek duvar arasına hapsolmuş bir parçacığın durağan hâllerini çizer; kuyunun
içine istediğiniz kadar potansiyel bloğu (düz ya da doğrusal rampa), delta potansiyeli ya da elle çizilmiş bir profil koyabilirsiniz. Bir enerji yazarsınız; program en
yakın özdurumu bulur, dalga fonksiyonu ψ(x)’i ve olasılık yoğunluğu |ψ(x)|²’yi kendi enerji seviyesinde
çizer, tüm spektrumu grafiğin yanında listeler ve parçacığın ne kadarının klasik fiziğin “olamaz”
dediği yerlerde bulunduğunu söyler.

Program, **2009’da İstanbul Üniversitesi’nde Visual Basic 6 ile yazılan** uygulamanın web sürümüdür.
Bu sürüm, orijinalin bütün kontrollerini korur — enerji, duvarlar, kütle üssü, *Değişen / Değişim /
Hassasiyet*, çizgi ya da nokta çizimi, phi değerleri penceresi, periyodik tekrar, kaydetme ve tablo
olarak dışa aktarma — ve sayısal çekirdeği hiçbir seviyeyi atlamayacak biçimde yeniden kurar.

Aynı çözücü **qwell** (quantum well, kuantum kuyusu) adıyla üç pakette dağıtılır: PyPI ve crates.io'da `qwell`, npm'de `@bayramkotan/qwell` (npm, yalın adı `quill`'e fazla benzediği için kabul etmiyor). Komut her yerde `qwell`. Python ve
Rust sürümleri, web uygulamasının çalıştırdığı JavaScript çözücünün satır satır karşılığıdır; üçü de
ortak bir referans sonuç dosyasına karşı test edilir, yani aynı sayıları verirler.

| Paket | Kurulum | Neler gelir |
|---|---|---|
| [PyPI](https://pypi.org/project/qwell/) | `pip install qwell` | Masaüstü uygulaması, komut satırı, Python kütüphanesi |
| [crates.io](https://crates.io/crates/qwell) | `cargo install qwell` | Hızlı komut satırı, Rust kütüphanesi |
| [npm](https://www.npmjs.com/package/@bayramkotan/qwell) | `npm install -g @bayramkotan/qwell` | Komut satırı, çevrimdışı web uygulaması (`qwell web`), JavaScript kütüphanesi |
| [Web](https://bayramkotan.github.io/quantum/) | kurulum yok | Etkileşimli uygulamanın tamamı |
| [Releases](https://github.com/bayramkotan/quantum/releases) | kurulum ya da taşınabilir | Masaüstü uygulaması: Windows setup.exe / zip, Linux AppImage / deb / tar.gz, macOS dmg / zip |

## İçindekiler

- [Kurulum](#kurulum)
- [Masaüstü uygulaması](#masaüstü-uygulaması)
- [Komut satırı](#komut-satırı)
- [Kütüphane olarak](#kütüphane-olarak)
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

## Kurulum

```bash
pip install qwell          # masaüstü uygulaması + CLI; çalıştır: qwell-gui (masaüstü), qwell ya da qw (CLI)
cargo install qwell        # yalnızca CLI, en hızlısı
npm install -g @bayramkotan/qwell   # CLI + çevrimdışı web uygulaması; ya da: npx @bayramkotan/qwell
```

`qwell-gui` masaüstü uygulamasını açar (Python sürümü). `qwell gui` her sürümde aynı işi yapar: Python
sürümü kuruluysa Rust ve Node komutları `qwell-gui`yi başlatır. `qwell web`, etkileşimli uygulamayı kendi
bilgisayarınızda çalıştırıp tarayıcıda açar; üç sürümde de internetsiz çalışır.

## Masaüstü uygulaması

Masaüstü uygulaması, etkileşimli uygulamanın tamamını menü çubuğu ve klavye kısayollarıyla yerel bir pencerede sunar:

| Menü | İçindekiler |
|---|---|
| **Dosya** | Yeni (Ctrl+N), Aç… (Ctrl+O), Son açılanlar, Kaydet (Ctrl+S), Farklı kaydet… (Ctrl+Shift+S), Dışa aktar ▸ seçili ψ CSV (Ctrl+E), grafik PNG (Ctrl+Shift+E), spektrum CSV / JSON, tüm özdurumlar CSV, saçılma CSV; paylaşım bağlantısını kopyala (Ctrl+Shift+C), tarayıcıda aç (Ctrl+Shift+B), çıkış (Ctrl+Q) |
| **Düzen** | Geri al (Ctrl+Z), yinele (Ctrl+Y), kes / kopyala / yapıştır, blokları ya da deltaları temizle, periyodik tekrar, varsayılan ayarlara dön (Ctrl+Shift+R) |
| **Görünüm** | Enerji diyagramı (Ctrl+1), ham ψ (Ctrl+2), tüm seviyeler (Ctrl+L), çizgi ya da nokta, kâğıt / kara tahta teması (Ctrl+T), Türkçe / English, yakınlaştırma (Ctrl++ / Ctrl+− / Ctrl+0), tam ekran (F11) |
| **Örnekler** | On hazır kurulum (Ctrl+Alt+1 … Ctrl+Alt+0) |
| **Araçlar** | Fonksiyonu bul (F5), sonraki / önceki seviye (Ctrl+↑ / Ctrl+↓), oynat / duraklat (Ctrl+Space), dalga paketi (Ctrl+P), saçılma paneli (Ctrl+K), elle çiz (Ctrl+D), ψ tablosu (Ctrl+G), yerleşik komut satırı (Ctrl+Shift+K) |
| **Yardım** | Kullanım kılavuzu (F1), klavye kısayolları (Ctrl+/), komut satırı başvurusu, web uygulaması, GitHub, sürüm notları, hata bildir, güncellemeleri denetle, hakkında |

Başlık dosya adını gösterir; kaydedilmemiş değişiklik varsa • işareti çıkar ve kapatırken sorulur.
`qwell-gui ayarlar.json` kayıtlı bir dosyayı açar; ayar seçenekleri de çalışır (`qwell-gui --preset kronig`).
Pencere boyutu, dil, tema, yakınlaştırma ve son açılan dosyalar hatırlanır.

Python olmadan kurmak için [Releases](https://github.com/bayramkotan/quantum/releases) sayfasından indirin:

| Sistem | Kurulum dosyası | Taşınabilir (kurulumsuz) |
|---|---|---|
| Windows | `qwell-<sürüm>-windows-x64-setup.exe` (Başlat menüsü, isteğe bağlı masaüstü simgesi, kaldırıcı; yönetici gerekmez) | `qwell-<sürüm>-windows-x64-portable.zip` — açıp `qwell.exe`yi çalıştırın |
| Linux | `qwell_<sürüm>_amd64.deb` (`sudo apt install ./qwell_<sürüm>_amd64.deb`, sonra `qwell-gui`) ya da `qwell-<sürüm>-linux-x86_64.AppImage` (`chmod +x` ve çalıştır) | `qwell-<sürüm>-linux-x86_64-portable.tar.gz` — açıp `./qwell`; `install-menu-entry.sh` menüye ekler |
| macOS | `qwell-<sürüm>-macos-arm64.dmg` (Uygulamalar’a sürükleyin) | `qwell-<sürüm>-macos-arm64-portable.zip` |

## Komut satırı

Uygulamanın yaptığı her şeyin kendi komutu var. `qw`, `qwell`'in kısa adıdır; Python, Rust ve Node
sürümleri aynı komutları alır ve aynı metni yazar (sürüm iş akışı bunu 72 komutta denetler).

| Komut | Ne yapar |
|---|---|
| `qwell levels` | ilk enerji seviyeleri (`--count N`) |
| `qwell search` | `-E` değerinden yukarı ya da aşağı bulunan özdurum (*Fonksiyonu bul*) |
| `qwell state N` | N. özdurum: ⟨x⟩, Δx, ⟨T⟩, ⟨V⟩ ve yasak bölge olasılığı |
| `qwell fixed` | sabit enerjide atılan ψ ve ψ(Ls)/ψmaks (*Değişen: Phi(1)*) |
| `qwell plot [N]` | ψ ve \|ψ\|²'yi terminalde çizer (`--width`, `--height`, `--only psi\|prob`) |
| `qwell potential` | bloklar ve V(x) profili |
| `qwell table [N]` | ψ değerleri, 0–9999 ya da duvarın ötesi 10000–10199 (`--range`, `--from`, `--to`, `--step`) |
| `qwell bands` | periyodik potansiyelde enerji bantları ve boşluklar |
| `qwell tunnel` | her seviyenin yasak bölgede bulunma olasılığı |
| `qwell scatter` | duvarlar kaldırılmışken geçiş T(E) ve yansıma R(E) (`--from`, `--to`, `--count`, `--out`) |
| `qwell analytic` | sayısal seviyeler ile E_n = n²π²/(2mL²) yan yana |
| `qwell evolve 1,2` | süperpozisyonun zaman evrimi: her adımda ⟨x⟩, Δx ve sol yarı olasılığı; `--out` \|Ψ(x,t)\|²'yi yazar |
| `qwell evolve --packet X0:SIGMA:K0` | Gauss dalga paketinin zaman evrimi, ilk `--count` seviyeyle yazılır (varsayılan 40) |
| `qwell export` | seviyeleri ya da durumları CSV veya JSON olarak yazar (`--what`, `--format`, `--out`) |
| `qwell config new \| show \| check` | ayar dosyası oluşturur, gösterir ya da doğrular |
| `qwell share` | aynı ayarları web uygulamasında açan bağlantı (`--open`) |
| `qwell presets [show AD]` | hazır örnekler |
| `qwell gui` / `qwell web` | menü çubuklu masaüstü uygulaması (`qwell-gui` de olur) / tarayıcıda uygulama, üç sürümde de çevrimdışı |
| `qwell update [--check]` | son sürüme günceller |
| `qwell info` | sürüm ve kurulum bilgisi |
| `qwell completion KABUK` | bash, zsh, fish ya da PowerShell için sekme tamamlama |
| `qwell help [KOMUT]` | yardım; `-v`, `-V` ve `--version` sürümü yazar |

Ayar seçenekleri hesap yapan her komutta geçerlidir:

```text
--preset AD          hazır örnek: default, empty, barrier, doubleWell, step, finiteWell, harmonic, kronig, ramp, delta
--config DOSYA       web uygulamasının kaydettiği ayarlar (quantum-config.json)
-E, --energy X       enerji E (varsayılan 4)
--lo X, --ls X       kuyunun duvarları (varsayılan 0 ve 20)
--mass N             kütle üssü, m = 10^N (varsayılan 0)
--block V:X0:XS[:V2] potansiyel bloğu, düz ya da V'den V2'ye rampa; birden fazlası için tekrarlayın
--delta S:X          X noktasında S·δ(x − X) delta potansiyeli; birden fazlası için tekrarlayın
--periodic           blok desenini kuyu boyunca tekrarlar
--precision 1|2|3    ikiye bölme toleransı 1e-6, 1e-9, 1e-12
--direction D        increase | decrease
--json               makinece okunabilir çıktı
```

```console
$ qwell bands --preset kronig
qwell 0.0.5 · Lo = 0, Ls = 20, m = 10^0, 2 blocks, periodic
  8 cells, so each band holds 8 levels
  band  levels  E min        E max        width        gap above
  1     1–8     0.424050133  0.894079606  0.470029473  0.9155563016
  2     9–16    1.809635908  3.527045322  1.717409414  0.8783558545
  3     17–24   4.405401176  7.752680336  3.34727916   —
```

```console
$ qwell scatter --preset barrier --from 0.5 --to 3 --count 6
qwell 0.0.5 · Lo = 0, Ls = 20, m = 10^0, 1 block
  scattering: walls taken away, V = 0 outside [Lo, Ls], wave coming in from the left
  at E = 1: T = 0.06329758582, R = 0.9367024142
  E    T              R              T  0 ─────────── 1
  0.5  0.01235401697  0.987645983
  1    0.06329758582  0.9367024142   #
  1.5  0.249999625    0.750000375    #####
  2    0.6825524756   0.3174475244   ##############
  2.5  0.9790920337   0.02090796627  ####################
  3    0.9875987098   0.01240129021  ####################
```

Web uygulamasında *Kaydet* ile kaydedilen dosya komut satırında olduğu gibi çalışır
(`qwell search --config quantum-config.json`); komut satırındaki seçenekler dosyanın, dosya da
`--preset`'in önüne geçer. `qwell share` ters yönde çalışır ve ayarları bir bağlantıya çevirir.

## Kütüphane olarak

**Python**

```python
from qwell import make_problem, search_from, spectrum

p = make_problem(0, 20, blocks=[{"v": 2, "x0": 8, "xs": 15}, {"v": 5, "x0": 5, "xs": 8}])
s = search_from(p, 4, "increase")
print(s.n, s.E, s.obs.forbidden)      # 14 4.2301144133… 0.1173…
print(spectrum(p, 5))                 # [(1, 0.1626…), (2, 0.1745…), …]
```

**Rust**

```rust
use qwell::{Block, Direction, Problem, Search, search_from};

let p = Problem::new(0.0, 20.0, &[Block::new(2.0, 8.0, 15.0), Block::new(5.0, 5.0, 8.0)], 0.0, false)?;
if let Search::Found(s) = search_from(&p, 4.0, Direction::Increase, 1e-9) {
    println!("{} {} {}", s.n.unwrap(), s.energy, s.obs.forbidden);
}
```

**JavaScript**

```js
import { makeProblem, searchFrom, spectrum } from '@bayramkotan/qwell'

const p = makeProblem({ Lo: 0, Ls: 20, blocks: [{ v: 2, x0: 8, xs: 15 }, { v: 5, x0: 5, xs: 8 }] })
const s = searchFrom(p, 4, 'increase', 1e-9)
console.log(s.n, s.E, s.obs.forbidden)
```

Rampalar, delta potansiyelleri, saçılma ve dalga paketleri üç kütüphanede de var: Python'da
`make_problem(..., deltas=[{"s": 1, "x": 10}])`, `transmission(p, E)`, `scatter_sweep`, `packet_coefficients`;
Rust'ta `Block::ramp`, `Problem::with_deltas`, `transmission`, `scatter_sweep`, `packet_coefficients`;
JavaScript'te `deltas`, `transmission`, `scatterSweep`, `packetCoefficients`.

## Özellikler

**Çözücü**
- Orijinaldeki 10 000 adımlık ızgarada (artı sağ duvarın ötesindeki 200 nokta) Numerov integrasyonu.
- Sturm düğüm sayımı ve ikiye bölme ile özdeğerler — aralığa alınmış, monoton, hiçbir seviyeyi kaçırmaz.
- *Fonksiyonu bul*, VB6’daki düğme gibi enerjinizden yukarı ya da aşağı doğru arar.
- Sabit enerji kipi (*Değişen: Phi(1)*), ψ’yi herhangi bir enerjide atar ve ψ(Ls)’nin sıfırlanıp sıfırlanmadığını bildirir.
- 10⁻¹⁰’dan 10¹⁰’a kütle (ħ = 1), üç hassasiyet düzeyi, otomatik çözünürlük koruması.
- Negatif enerji ve potansiyeller mutlak değerleriyle alınır.
- Potansiyeller: düz bloklar, doğrusal rampalar (V'den V₂'ye), S·δ(x − x₀) delta potansiyelleri ya da grafiğin üzerine elle çizilen profil.
- Saçılma kipi: duvarlar kaldırılır, T(E) ve R(E) aynı Numerov ızgarasıyla hesaplanır
  (T + R = 1 yuvarlama düzeyinde; bariyer ve delta formülleriyle örtüşür).
- Test takımında bağımsız bir sonlu fark Hamiltonyeniyle karşılaştırılır.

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
- Ya da bir Gauss dalga paketi (x₀, σ, k₀) başlatın; bariyere çarpıp bölünmesini ve yeniden toplanmasını izleyin.

**Çalışırken**
- Potansiyel blokları ve deltalar tabloda yerinde düzenlenir; Kronig–Penney enerji bantları dahil on hazır örnek.
- Ayarları JSON olarak kaydetme ve açma, kurulumu bağlantı olarak paylaşma, CSV (Excel’de açılır) ve PNG indirme.
- Sanallaştırılmış tam ψ tablosu (0–9999 ve 10000–10199).
- Türkçe ve İngilizce arayüz; *kâğıt* ve *kara tahta* temaları; telefonda ve çevrimdışı çalışır (kurulabilir web uygulaması).
- Ağır hesaplar (spektrum, saçılma eğrileri, dalga paketleri) Web Worker'da yapılır, sayfa takılmaz.

## Görüntüler

<table>
<tr>
<td width="50%"><img src="https://bayramkotan.github.io/quantum/screens/kronig-penney.png" alt="Kronig–Penney örgüsü: sekiz bariyer, en alt seviyeler sekizli bir bant oluşturur"></td>
<td width="50%"><img src="https://bayramkotan.github.io/quantum/screens/wave-packet.png" alt="Tek bariyere çarpmış bir Gauss dalga paketi"></td>
</tr>
<tr>
<td><b>Kronig–Penney.</b> Sekiz özdeş bariyer kuyu boyunca tekrarlanır; seviyeler sekizli bantlarda toplanır — katılardaki bant yapısının tek boyutlu kökeni.</td>
<td><b>Dalga paketi.</b> Bariyere gönderilen Gauss paketi geçen ve yansıyan iki parçaya bölünür, sonra duvarlar arasında gidip gelir.</td>
</tr>
<tr>
<td><img src="https://bayramkotan.github.io/quantum/screens/delta-ramp.png" alt="Ortasında delta potansiyeli olan doğrusal rampa"></td>
<td><img src="https://bayramkotan.github.io/quantum/screens/scattering.png" alt="Tek bariyerin enerjiye göre geçiş ve yansıma oranı"></td>
</tr>
<tr>
<td><b>Rampa ve delta.</b> Ortasında δ potansiyeli olan doğrusal potansiyel; ok deltayı ve şiddetini gösterir.</td>
<td><b>Saçılma.</b> Duvarlar kaldırılmışken tek bariyerin T(E) ve R(E) eğrileri; noktalı çizgi seçilen enerjidir.</td>
</tr>
</table>

<img src="https://bayramkotan.github.io/quantum/screens/screenshot-board.png" alt="Kara tahta teması, İngilizce arayüz: basamaklı harmonik potansiyel ve on iki seviyenin tamamı" width="100%">

<sub>Kara tahta teması, İngilizce arayüz: basamaklı harmonik potansiyel, tüm seviyeler çizili. Seviyeler, kuantum harmonik osilatördeki gibi neredeyse eşit aralıklıdır.</sub>

## Fizik

Program, tek boyutta zamandan bağımsız Schrödinger denklemini çözer:

$$-\frac{\hbar^2}{2m}\,\frac{d^2\psi}{dx^2} + V(x)\,\psi(x) = E\,\psi(x).$$

Birimler $\hbar = 1$ ve $m = 10^{\,n}$ olacak şekildedir; *n* kütle üssüdür. Parçacık $L_o$ ve $L_s$’deki
sonsuz duvarlar arasındadır, dolayısıyla

$$\psi(L_o) = \psi(L_s) = 0 .$$

Kuyunun içinde $V(x)$, eklediğiniz bloklar dışında sıfırdır. Her bloğun bir yüksekliği $V$ ve bir
aralığı $[X_0, X_s)$ vardır ya da blok bu aralıkta $V$'den $V_2$'ye doğrusal yükselir; bloklar çakışırsa, orijinal programdaki gibi listedeki ilk blok geçerlidir.
*Periyodik tekrarla* açıkken $L_o$’dan son bloğun sağ kenarına kadar olan desen tüm kuyuyu kaplar.

Boş kuyu için çözüm kapalı biçimde bilinir:

$$E_n = \frac{n^2 \pi^2 \hbar^2}{2 m L^2}, \qquad \psi_n(x) = \sqrt{\tfrac{2}{L}}\,\sin\!\frac{n\pi (x - L_o)}{L},$$

ve uygulama bunu sürekli bir sağlama olarak sayısal sonucun yanında gösterir.

$E < V$ olan yerde çözüm artık salınmaz, söner: $\psi \sim e^{-\kappa x}$, $\kappa = \sqrt{2m(V - E)}/\hbar$.
Yeterince ince bir bariyer, öbür tarafta sıfırdan farklı bir genlik bırakır: **tünelleme**. *Yasak
bölgede bulunma* değeri

$$P_{V>E} = \int_{V(x) > E} |\psi(x)|^2\,dx$$

olarak hesaplanır: aynı enerjideki klasik bir parçacığın asla bulunamayacağı yerlerdeki pay.

Bir delta potansiyeli $S\,\delta(x - x_0)$, eğimde $\psi'(x_0^+) - \psi'(x_0^-) = 2mS\,\psi(x_0)/\hbar^2$ sıçraması yaratır.

**Saçılma.** Duvarlar kaldırılıp $[L_o, L_s]$ dışında $V = 0$ alındığında soldan $e^{ikx}$ dalgası gelir.
Çözücü yalnız geçen dalgadan başlayarak sağdan sola integral alır ve solda sonucu gelen ve yansıyan
parçalara ayırır, $\psi = A e^{ikx} + B e^{-ikx}$. Böylece $T = 1/|A|^2$, $R = |B|^2/|A|^2$ olur.
Yüksekliği $V_0$, genişliği $a$ olan dikdörtgen bariyerde, tepenin altında

$$T = \left[1 + \frac{V_0^2 \sinh^2(\kappa a)}{4E(V_0 - E)}\right]^{-1},$$

delta için $T = [1 + mS^2/(2\hbar^2E)]^{-1}$; testler ikisini de denetler.

**Dalga paketleri.** $\Psi(x, 0) \propto e^{-(x - x_0)^2/4\sigma^2} e^{ik_0x}$ ilk 40 özduruma izdüşürülür,
$c_n = \int \psi_n \Psi\,dx$, ve $\Psi(x,t) = \sum_n c_n \psi_n(x) e^{-iE_nt/\hbar}$ olarak ilerler. Boş
kuyuda paket $T_{rev} = 2\pi\hbar/E_1$ sonra bütün olarak geri döner.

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
| Doğrusal rampa | Enerji arttıkça seviyeler sıklaşır; düzgün alandaki parçacığın Airy durumları gibi |
| Ortada delta | Çift durumlar delta tarafından yukarı itilir; deltada düğümü olan tek durumlar onu hissetmez |

## Dosyalar, bağlantılar ve kısayollar

- **Kurulumu paylaşın.** Adres çubuğu her zaman güncel ayarları taşır; *Bağlantıyı kopyala* onu panoya koyar.
- **Ayar dosyası.** *Kaydet*, `quantum-config.json` yazar:

  ```json
  {
    "format": "quantum-config",
    "version": "0.0.4",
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
npm run dev                 # web uygulaması: http://localhost:5173/quantum/
npm test                    # JavaScript çözücü, golden veri ve CLI (Vitest)
pip install -e ".[dev]" && python -m pytest -q    # Python sürümü
cargo test                  # Rust sürümü
npm run golden              # tests/golden.json'ı JavaScript çözücüden yeniden yazar
npm run build && npm run screens   # README görüntüleri, derlenmiş siteden (Playwright)
cargo build --release && node tools/cli_parity.mjs   # üç sürümde aynı çıktı
```

```
quantum/
├── src/
│   ├── physics/solver.js        çözücü: Numerov, düğüm sayımı, özdurumlar, gözlenebilirler, saçılma, paketler
│   ├── physics/jobs.js · worker.js   Web Worker'daki ağır hesaplar
│   ├── components/              Plot, Ladder, PotentialTable, PhiTable, ScatterChart (web uygulaması)
│   ├── lib/io.js · useJob.js · presets.js · i18n.js · App.jsx · styles.css
│   └── qwell/                   Python sürümü: solver.py, cli.py, fmt.py, gui.py, server.py, presets.py, config.py
├── js/                          Node sürümü: qwell.js (kütüphane), commands.js + cli.js (CLI)
├── rust/                        Rust sürümü: lib.rs (kütüphane + testler), cli.rs + fmt.rs (CLI), main.rs + qw.rs (qwell, qw)
├── build.rs                     web/ varsa Rust programının içine gömer
├── tests/
│   ├── golden.json              üç sürümün ortak referans sonuçları
│   ├── solver.test.js · golden.test.js
│   └── test_core.py
├── packaging/                   PyInstaller masaüstü derlemesi
├── public/                      simgeler, manifest ve service worker (çevrimdışı kullanım)
├── tools/make_golden.mjs · cli_parity.mjs · screenshots.mjs
├── package.json · pyproject.toml · Cargo.toml
└── .github/workflows/release.yml
```

## Sürüm yayınlama

Bir sürüm, etiket gönderildikten sonra başlatılan ve `vX.Y.Z: kısa başlık` adını taşıyan tek bir iş
akışı koşusudur:

```bash
gh workflow run release.yml -f version=vX.Y.Z -f title="kısa başlık"
```

Koşu, `src/qwell/__init__.py`, `package.json` ve `Cargo.toml` dosyalarındaki sürümün aynı olduğunu
denetler; JavaScript, Python ve Rust testlerini ve komut satırı eşlik denetimini çalıştırır; web uygulamasını derler, README görüntülerini
ondan çeker ve ikisini GitHub Pages'e yayınlar; Windows, Linux ve macOS için taşınabilir masaüstü uygulamalarını derler; GitHub Release'i
oluşturur ve Trusted Publishing ile PyPI, npm ve crates.io'ya yayınlar. Bir registry'de zaten bulunan
sürüm atlanır; derlenemeyen bir masaüstü platformu sürümü düşürmez, sürümün dışında bırakılır.

## Lisans

[MIT](https://github.com/bayramkotan/quantum/blob/main/LICENSE) © 2009, 2026 Bayram Kotan — [bayramkotan.com](https://bayramkotan.com)
