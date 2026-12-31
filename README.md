<div align="center">

# Quantum

**An interactive solver for the one-dimensional Schrödinger equation:<br>infinite wells, barriers, ramps and delta spikes, tunnelling, scattering, energy bands, wave packets and time evolution — in the browser, on the desktop and on the command line.**

`pip install qwell` &nbsp;·&nbsp; `cargo install qwell` &nbsp;·&nbsp; `npm install -g @bayramkotan/qwell`

[![PyPI](https://img.shields.io/pypi/v/qwell?color=2b3fcf&label=PyPI)](https://pypi.org/project/qwell/)
[![crates.io](https://img.shields.io/crates/v/qwell?color=2b3fcf&label=crates.io)](https://crates.io/crates/qwell)
[![npm](https://img.shields.io/npm/v/@bayramkotan/qwell?color=2b3fcf&label=npm)](https://www.npmjs.com/package/@bayramkotan/qwell)
[![Release](https://github.com/bayramkotan/quantum/actions/workflows/release.yml/badge.svg)](https://github.com/bayramkotan/quantum/actions/workflows/release.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-15233b.svg)](https://github.com/bayramkotan/quantum/blob/main/LICENSE)

[**Open the live app**](https://bayramkotan.github.io/quantum/) &nbsp;·&nbsp; [Türkçe README](https://github.com/bayramkotan/quantum/blob/main/README.tr.md) &nbsp;·&nbsp; [Changelog](https://github.com/bayramkotan/quantum/blob/main/CHANGELOG.md)

<img src="https://bayramkotan.github.io/quantum/screens/screenshot-paper.png" alt="Quantum: an eigenstate of a well with a step and a barrier, drawn on its energy level, with the level ladder on the right" width="100%">

</div>

---

Quantum draws the stationary states of a particle trapped between two infinitely high walls, with any
number of potential blocks (flat, or linear ramps), delta spikes or a hand-drawn profile placed inside. You type an energy; it finds the nearest
eigenstate, draws the wavefunction ψ(x) and the probability density |ψ(x)|² on its energy level, lists
the whole spectrum beside the plot, and tells you how much of the particle sits where classical physics
says it cannot be.

It is the web edition of a program written in **Visual Basic 6 at Istanbul University in 2009**. This version keeps every control of the original — energy, walls, mass exponent, *Değişen / Değişim / Hassasiyet*,
line or point drawing, the phi value viewer, periodic repetition, saving and spreadsheet export — and
rebuilds the numerics so that no level is ever skipped.

The same solver ships in three packages as **qwell** (quantum well): `qwell` on PyPI and crates.io, `@bayramkotan/qwell` on npm (npm refuses the bare name as too close to `quill`). The command is `qwell` everywhere. The Python and
Rust editions are line-by-line ports of the JavaScript solver the web app runs, and all three are tested
against one shared file of reference results, so they print the same numbers.

| Package | Install | What you get |
|---|---|---|
| [PyPI](https://pypi.org/project/qwell/) | `pip install qwell` | Desktop app, command line, Python library |
| [crates.io](https://crates.io/crates/qwell) | `cargo install qwell` | Fast command line, Rust library |
| [npm](https://www.npmjs.com/package/@bayramkotan/qwell) | `npm install -g @bayramkotan/qwell` | Command line, the web app offline (`qwell web`), JavaScript library |
| [Web](https://bayramkotan.github.io/quantum/) | nothing to install | The full interactive app |
| [Releases](https://github.com/bayramkotan/quantum/releases) | installer or portable | Desktop app: Windows setup.exe / zip, Linux AppImage / deb / tar.gz, macOS dmg / zip |

## Contents

- [Install](#install)
- [Desktop app](#desktop-app)
- [Command line](#command-line)
- [As a library](#as-a-library)
- [Features](#features)
- [Gallery](#gallery)
- [The physics](#the-physics)
- [How the solver works](#how-the-solver-works)
- [Accuracy](#accuracy)
- [Using the app](#using-the-app)
- [Built-in examples](#built-in-examples)
- [Files, links and shortcuts](#files-links-and-shortcuts)
- [From VB6 to the web](#from-vb6-to-the-web)
- [Development](#development)
- [Releasing](#releasing)
- [License](#license)

## Install

```bash
pip install qwell          # desktop app + CLI; run: qwell-gui (desktop), qwell or qw (CLI)
cargo install qwell        # CLI only, the fastest
npm install -g @bayramkotan/qwell   # CLI + the web app offline; or: npx @bayramkotan/qwell
```

`qwell-gui` opens the desktop app (Python edition). `qwell gui` does the same in every edition: the Rust
and Node commands start `qwell-gui` when the Python edition is installed. `qwell web` serves the
interactive app on your machine and opens it in the browser, offline, in all three editions.

## Desktop app

The desktop app is the full interactive app in a native window, with a menu bar and keyboard shortcuts:

| Menu | What is in it |
|---|---|
| **File** | New (Ctrl+N), Open… (Ctrl+O), Open Recent, Save (Ctrl+S), Save As… (Ctrl+Shift+S), Export ▸ selected ψ CSV (Ctrl+E), plot PNG (Ctrl+Shift+E), spectrum CSV / JSON, all eigenstates CSV, scattering CSV; Copy share link (Ctrl+Shift+C), Open in browser (Ctrl+Shift+B), Quit (Ctrl+Q) |
| **Edit** | Undo (Ctrl+Z), Redo (Ctrl+Y), cut / copy / paste, clear blocks or deltas, periodic repetition, back to the defaults (Ctrl+Shift+R) |
| **View** | Energy diagram (Ctrl+1), raw ψ (Ctrl+2), all levels (Ctrl+L), line or points, paper / blackboard theme (Ctrl+T), Turkish / English, zoom (Ctrl++ / Ctrl+− / Ctrl+0), full screen (F11) |
| **Examples** | The ten built-in set-ups (Ctrl+Alt+1 … Ctrl+Alt+0) |
| **Tools** | Find the function (F5), next / previous level (Ctrl+↑ / Ctrl+↓), play / pause (Ctrl+Space), wave packet (Ctrl+P), scattering panel (Ctrl+K), draw by hand (Ctrl+D), ψ table (Ctrl+G), a built-in command line (Ctrl+Shift+K) |
| **Help** | User guide (F1), keyboard shortcuts (Ctrl+/), command-line reference, web app, GitHub, release notes, report a problem, check for updates, about |

The title shows the file name and a • for unsaved changes; closing asks before throwing changes away.
`qwell-gui settings.json` opens a saved file, and settings options work too
(`qwell-gui --preset kronig`). Window size, language, theme, zoom and recent files are remembered.

Without Python, download it from [Releases](https://github.com/bayramkotan/quantum/releases):

| System | Installer | Portable (no installation) |
|---|---|---|
| Windows | `qwell-<version>-windows-x64-setup.exe` (Start menu, optional desktop icon, uninstaller; no admin needed) | `qwell-<version>-windows-x64-portable.zip` — unzip and run `qwell.exe` |
| Linux | `qwell_<version>_amd64.deb` (`sudo apt install ./qwell_<version>_amd64.deb`, then `qwell-gui`) or `qwell-<version>-linux-x86_64.AppImage` (`chmod +x` and run) | `qwell-<version>-linux-x86_64-portable.tar.gz` — unpack and run `./qwell`; `install-menu-entry.sh` adds it to the menu |
| macOS | `qwell-<version>-macos-arm64.dmg` (drag to Applications) | `qwell-<version>-macos-arm64-portable.zip` |

## Command line

Everything the app does has its own command. `qw` is a short name for `qwell`, and the Python, Rust
and Node editions take the same commands and print the same text (the release workflow checks this
on 72 commands).

| Command | What it does |
|---|---|
| `qwell levels` | the first energy levels (`--count N`) |
| `qwell search` | the eigenstate found from `-E`, upward or downward (*Find the function*) |
| `qwell state N` | eigenstate N with ⟨x⟩, Δx, ⟨T⟩, ⟨V⟩ and the forbidden-region probability |
| `qwell fixed` | ψ shot at a fixed energy, with ψ(Ls)/ψmax (*Vary: Phi(1)*) |
| `qwell plot [N]` | ψ and \|ψ\|² drawn in the terminal (`--width`, `--height`, `--only psi\|prob`) |
| `qwell potential` | the blocks and a profile of V(x) |
| `qwell table [N]` | ψ values, 0–9999 or past the wall 10000–10199 (`--range`, `--from`, `--to`, `--step`) |
| `qwell bands` | energy bands and gaps of a periodic potential |
| `qwell tunnel` | the forbidden-region probability of each level |
| `qwell scatter` | transmission T(E) and reflection R(E) with the walls taken away (`--from`, `--to`, `--count`, `--out`) |
| `qwell analytic` | numerical levels next to E_n = n²π²/(2mL²) |
| `qwell evolve 1,2` | a superposition in time: ⟨x⟩, Δx and the left-half probability per step; `--out` writes \|Ψ(x,t)\|² |
| `qwell evolve --packet X0:SIGMA:K0` | a Gaussian wave packet in time, written in the first `--count` levels (default 40) |
| `qwell export` | levels or states as CSV or JSON (`--what`, `--format`, `--out`) |
| `qwell config new \| show \| check` | write, print or validate a settings file |
| `qwell share` | a link that opens the same settings in the web app (`--open`) |
| `qwell presets [show NAME]` | the built-in examples |
| `qwell gui` / `qwell web` | the desktop app with its menu bar (also `qwell-gui`) / the app in the browser, offline in every edition |
| `qwell update [--check]` | update to the latest release |
| `qwell info` | version and installation details |
| `qwell completion SHELL` | tab completion for bash, zsh, fish or PowerShell |
| `qwell help [COMMAND]` | help; `-v`, `-V` and `--version` print the version |

Settings options work with every command that computes:

```text
--preset NAME        built-in example: default, empty, barrier, doubleWell, step, finiteWell, harmonic, kronig, ramp, delta
--config FILE        settings saved by the web app (quantum-config.json)
-E, --energy X       energy E (default 4)
--lo X, --ls X       walls of the well (default 0 and 20)
--mass N             mass exponent, m = 10^N (default 0)
--block V:X0:XS[:V2] potential block, flat or a ramp from V to V2; repeat for several
--delta S:X          delta spike S·δ(x − X); repeat for several
--periodic           repeat the block pattern across the well
--precision 1|2|3    bisection tolerance 1e-6, 1e-9, 1e-12
--direction D        increase | decrease
--json               machine-readable output
```

```console
$ qwell plot 2 --preset doubleWell --width 48 --height 9
qwell 0.0.4 · Lo = 0, Ls = 20, m = 10^0, 3 blocks
n = 2   E = 0.1458575309   nodes = 1
|              ****             ..               |
|::::::::::  **.  .**  ::::    .  ..   ::::::::: |
|:::::::::: *.     ..* ::::  ..     .  ::::::::: |
|:::::::::**.        .*:::: .        . ::::::::: |
|*********..----------.****.----------..*********|
|                          *          **         |
|                           *        *           |
|                            **    **            |
|                              ****              |
0                       10                      20
  * ψ    . |ψ|²    : V(x), scaled    - zero    | infinite walls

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

A file saved with *Save* in the web app runs unchanged on the command line
(`qwell search --config quantum-config.json`); options on the command line override the file, and
the file overrides `--preset`. `qwell share` goes the other way and turns the settings into a link.

## As a library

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

Ramps, delta spikes, scattering and wave packets are in all three libraries: `make_problem(..., deltas=[{"s": 1, "x": 10}])`,
`transmission(p, E)`, `scatter_sweep`, `packet_coefficients` in Python; `Block::ramp`, `Problem::with_deltas`,
`transmission`, `scatter_sweep`, `packet_coefficients` in Rust; `deltas`, `transmission`, `scatterSweep`,
`packetCoefficients` in JavaScript.

## Features

**Solver**
- Numerov integration on the original 10 000-step grid (plus the 200 points past the right wall).
- Eigenvalues by Sturm node counting and bisection — bracketed, monotonic, never misses a level.
- *Find the function* searches up or down from your energy, exactly like the VB6 button did.
- Fixed-energy mode (*Değişen: Phi(1)*) shoots ψ at any energy and reports whether ψ(Ls) vanishes.
- Mass from 10⁻¹⁰ to 10¹⁰ (ħ = 1), three precision settings, automatic resolution guard.
- Negative energies and potentials are taken as their absolute value.
- Potentials: flat blocks, linear ramps (V to V₂), delta spikes S·δ(x − x₀), or a profile drawn by hand on the plot.
- Scattering mode: the walls are taken away and T(E), R(E) are computed with the same Numerov grid
  (T + R = 1 to rounding; matches the barrier and delta formulas).
- Cross-checked against an independent finite-difference Hamiltonian in the test suite.

**Seeing the result**
- Energy-diagram view: each ψₙ drawn on its own level, textbook style; or the raw ψ(x) view.
- A clickable level ladder that shares the plot's energy axis; near-degenerate pairs are drawn side by side.
- Classically forbidden regions (V > E) shaded, cross-hatched potentials, hatched infinite walls.
- Every level at once, line or point drawing, and a hover read-out of x, V, ψ and |ψ|².
- Expectation values: ⟨x⟩, Δx, ⟨T⟩, ⟨V⟩, the probability inside forbidden regions, ψ max/min.
- With an empty well, the analytic energy and the relative error are shown next to the numerical one.

**Time evolution**
- Shift-click levels to build a superposition and play |Ψ(x, t)|² and Re Ψ: watch a particle tunnel back
  and forth through the barrier of a double well.
- Or start a Gaussian wave packet (x₀, σ, k₀) and watch it hit a barrier, split, and revive.

**Working with it**
- Potential blocks and deltas edited in place; ten ready-made examples, including Kronig–Penney energy bands.
- Save and open settings as JSON, share a set-up as a link, download CSV (opens in Excel) and PNG.
- The full ψ table (0–9999 and 10000–10199), virtualised.
- Turkish and English interface; *paper* and *blackboard* themes; works on phones and offline (installable web app).
- Heavy work (the spectrum, scattering curves, wave packets) runs in a Web Worker, so the page stays responsive.

## Gallery

<table>
<tr>
<td width="50%"><img src="https://bayramkotan.github.io/quantum/screens/kronig-penney.png" alt="Kronig–Penney lattice: eight barriers, the lowest levels gather into a band of eight"></td>
<td width="50%"><img src="https://bayramkotan.github.io/quantum/screens/wave-packet.png" alt="A Gaussian wave packet after hitting a single barrier"></td>
</tr>
<tr>
<td><b>Kronig–Penney.</b> Eight identical barriers repeat across the well; the levels collect into bands of eight, the one-dimensional origin of band structure in solids.</td>
<td><b>Wave packet.</b> A Gaussian packet sent at a barrier splits into a transmitted and a reflected part, then bounces between the walls.</td>
</tr>
<tr>
<td><img src="https://bayramkotan.github.io/quantum/screens/delta-ramp.png" alt="A linear ramp with a delta spike in the middle"></td>
<td><img src="https://bayramkotan.github.io/quantum/screens/scattering.png" alt="Transmission and reflection of a single barrier against energy"></td>
</tr>
<tr>
<td><b>Ramp and delta spike.</b> A linear potential with a δ spike in the middle; the arrow marks the spike and its strength.</td>
<td><b>Scattering.</b> T(E) and R(E) of the single barrier with the walls taken away; the dotted line is the chosen energy.</td>
</tr>
</table>

<img src="https://bayramkotan.github.io/quantum/screens/screenshot-board.png" alt="Blackboard theme, English interface: a stepped harmonic potential with all twelve levels drawn" width="100%">

<sub>Blackboard theme, English interface: a stepped harmonic potential with every level drawn. The levels are almost evenly spaced, as for the quantum harmonic oscillator.</sub>

## The physics

The program solves the time-independent Schrödinger equation in one dimension,

$$-\frac{\hbar^2}{2m}\,\frac{d^2\psi}{dx^2} + V(x)\,\psi(x) = E\,\psi(x),$$

in units where $\hbar = 1$ and $m = 10^{\,n}$ with *n* the mass exponent. The particle is confined
between infinite walls at $L_o$ and $L_s$, so

$$\psi(L_o) = \psi(L_s) = 0 .$$

Inside, $V(x)$ is zero except on the blocks you add. Each block has a height $V$ and an extent
$[X_0, X_s)$, or rises linearly from $V$ to $V_2$ across it; where blocks overlap, the first one in the
list wins, as in the original program. A delta spike $S\,\delta(x - x_0)$ puts a jump
$\psi'(x_0^+) - \psi'(x_0^-) = 2mS\,\psi(x_0)/\hbar^2$ into the slope. With
*Repeat periodically* the pattern from $L_o$ to the right edge of the last block tiles the whole well.

For an empty well the answer is known in closed form,

$$E_n = \frac{n^2 \pi^2 \hbar^2}{2 m L^2}, \qquad \psi_n(x) = \sqrt{\tfrac{2}{L}}\,\sin\!\frac{n\pi (x - L_o)}{L},$$

and the app shows it beside the numerical result as a running check.

Where $E < V$ the solution no longer oscillates but decays, $\psi \sim e^{-\kappa x}$ with
$\kappa = \sqrt{2m(V - E)}/\hbar$. A thin enough barrier leaves a non-zero amplitude on the far side:
**tunnelling**. The read-out *Probability in forbidden region* is

$$P_{V>E} = \int_{V(x) > E} |\psi(x)|^2\,dx ,$$

the share of the particle found where a classical particle with the same energy could never be.

**Scattering.** With the walls taken away and $V = 0$ outside $[L_o, L_s]$, a wave $e^{ikx}$ comes in
from the left. The solver integrates from the right, starting from the transmitted wave alone, and splits
the result on the left into incoming and reflected parts, $\psi = A e^{ikx} + B e^{-ikx}$. Then
$T = 1/|A|^2$ and $R = |B|^2/|A|^2$. For a rectangular barrier of height $V_0$ and width $a$ below the top,

$$T = \left[1 + \frac{V_0^2 \sinh^2(\kappa a)}{4E(V_0 - E)}\right]^{-1},$$

and for a delta spike $T = [1 + mS^2/(2\hbar^2E)]^{-1}$; the tests check both.

**Wave packets.** $\Psi(x, 0) \propto e^{-(x - x_0)^2/4\sigma^2} e^{ik_0x}$ is projected on the first
40 eigenstates, $c_n = \int \psi_n \Psi\,dx$, and evolves as $\Psi(x,t) = \sum_n c_n \psi_n(x) e^{-iE_nt/\hbar}$.
In the empty well the packet comes back whole after $T_{rev} = 2\pi\hbar/E_1$.

## How the solver works

**Grid.** $N = 10\,000$ steps across the well, $\Delta x = (L_s - L_o)/N$, and 200 more points beyond
$L_s$ that show how the wave would continue if the wall were not there (the *10000–10199* range of the
VB6 viewer).

**Integration.** Writing the equation as $\psi'' = -k^2(x)\,\psi$ with $k^2 = 2m(E - V)$, the Numerov
step is

$$\psi_{i+1}\Big(1 + \tfrac{h^2}{12}k^2_{i+1}\Big) = 2\psi_i\Big(1 - \tfrac{5h^2}{12}k^2_i\Big) - \psi_{i-1}\Big(1 + \tfrac{h^2}{12}k^2_{i-1}\Big),$$

started from $\psi_0 = 0$ and $\psi_1 = 10^{-p}$ (the precision setting chooses *p*). Values that grow
past $10^{150}$ under a tall barrier are rescaled on the fly, so the heaviest masses do not overflow.

**Finding eigenvalues.** By the Sturm oscillation theorem, the number of sign changes of $\psi(x; E)$
on $(L_o, L_s]$ equals the number of eigenvalues below $E$. Call it $\mathcal N(E)$. Then

- *Find the function, Increase* picks $n = \mathcal N(E) + 1$, the first level above your energy;
- *Find the function, Decrease* picks $n = \mathcal N(E)$, the closest level at or below it;
- $E_n$ is bracketed by doubling an upper bound until $\mathcal N \ge n$, then bisected to the chosen
  tolerance ($10^{-6}$, $10^{-9}$ or $10^{-12}$, relative).

Because the count is monotonic in $E$, the search can neither skip a level nor land on the wrong one,
even for nearly degenerate pairs such as the double well.

**Normalisation and observables.** States are scaled so that $\int |\psi|^2 dx = 1$ (trapezoid rule).
From them the app computes $\langle x\rangle$, $\Delta x = \sqrt{\langle x^2\rangle - \langle x\rangle^2}$,
$\langle V\rangle$, $\langle T\rangle = E - \langle V\rangle$ and $P_{V>E}$.

**Time evolution.** For the selected levels $S$,

$$\Psi(x,t) = \frac{1}{\sqrt{|S|}} \sum_{n \in S} \psi_n(x)\, e^{-iE_n t/\hbar},$$

and the clock runs so that the slowest beat, $2\pi\hbar / (E_{\max} - E_{\min})$, takes about eight
seconds at speed 1×.

## Accuracy

Empty well, $L_o = 0$, $L_s = 20$, $m = 1$, precision 3 — numerical energy against
$E_n = n^2\pi^2/(2L^2)$:

| n | Analytic $E_n$ | Numerical | Relative error |
|--:|--:|--:|--:|
| 1 | 0.01233700550 | 0.01233700525 | 2.0 × 10⁻⁸ |
| 2 | 0.04934802201 | 0.04934802217 | 3.3 × 10⁻⁹ |
| 3 | 0.1110330495 | 0.1110330496 | 6.8 × 10⁻¹⁰ |
| 5 | 0.3084251375 | 0.3084251376 | 2.0 × 10⁻¹⁰ |
| 10 | 1.233700550 | 1.233700550 | 6.7 × 10⁻¹¹ |
| 20 | 4.934802201 | 4.934802201 | 3.3 × 10⁻¹¹ |

The automated tests (`npm test`) check these levels, normalisation, node counts, the 1/m scaling, both
search directions, negative inputs, tunnelling weight, a finite well's bound state and the periodic
tiling. They run on every release before anything is published.

## Using the app

1. **Set the well.** Energy *E*, walls *Lo* and *Ls*, and the mass exponent. Press Enter or leave a field to apply.
2. **Choose how to search.** *Vary: Energy* finds an eigenstate from your energy, upward (*Increase*) or
   downward (*Decrease*). *Vary: Phi(1)* keeps the energy fixed and shows what ψ looks like there — the
   status line says whether the boundary condition is met.
3. **Add potentials.** Edit *V*, *X₀*, *Xₛ* in the table, add or remove rows, or start from an example.
   Everything recomputes as you type; *Find the function* resets the view to the search result.
4. **Explore the spectrum.** Click a rung of the ladder to show that level, or use ↑ and ↓.
5. **Watch it move.** Shift-click two or more rungs and press *Play*.

| Control | In the VB6 original | What it does |
|---|---|---|
| Energy E | `Text1` | Start of the eigenvalue search |
| Left / right wall | `Text2`, `Text3` | Positions of the infinite walls |
| Mass exponent | `Text4` + UpDown | $m = 10^n$ |
| Vary: Energy / Phi(1) | `Option5`, `Option6` | Eigenvalue search, or a shot at fixed energy |
| Direction: Increase / Decrease | `Option3`, `Option4` | Next level above, or closest level below |
| Precision 1 / 2 / 3 | `Option7–9` | Starting slope $10^{-4..-6}$ and bisection tolerance |
| Line / Points | `Option1`, `Option2` | How ψ is drawn |
| Repeat periodically | `Check1` | Tile the block pattern across the well |
| Potentials table | `List1–3` | Height, start and end of each block |
| ψ values | *Phi değerini öğren* menu | Table of all 10 200 grid values |
| Download CSV | *Excel olarak kaydet* | x, V, ψ, \|ψ\|² for every grid point |
| Open / Save | *Aç / Kaydet* | Settings as a JSON file |

## Built-in examples

| Example | What to look for |
|---|---|
| Default: step and barrier | A state at E ≈ 4.23 trapped left of a V = 5 barrier, leaking into it |
| Empty infinite well | Sine waves; compare the analytic column with the numerical energy |
| Single barrier | Levels below the barrier top come in near pairs; above it they spread out |
| Double well | Symmetric and antisymmetric pairs split by tunnelling; animate the lowest two |
| Potential step | Wavelength changes, and amplitude grows, where the kinetic energy drops |
| Finite square well | Bound states below the edges with tails reaching into the walls of the well |
| Stepped harmonic approximation | Almost equally spaced levels, as for $\tfrac12 m\omega^2 x^2$ |
| Kronig–Penney | Allowed bands of eight levels separated by gaps |
| Linear ramp | Levels crowd together as E grows, like the Airy states of a particle in a uniform field |
| Delta spike in the middle | Even states are pushed up by the spike; odd states, with a node at the spike, do not feel it |

## Files, links and shortcuts

- **Share a set-up.** The address bar always holds the current settings; *Copy link* puts it on the clipboard.
- **Settings file.** *Save* writes `quantum-config.json`:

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

- **CSV.** Columns `i, x, V, psi, psi2` for all 10 201 grid points: the well and the 200 points beyond it.
- **Keyboard.** ↑ / ↓ move between levels, Space plays or pauses the time evolution.

## From VB6 to the web

The original `Form1.frm` (about 2 400 lines) stepped the energy by 5 % at a time and stopped when ψ at
the 8 000th point fell below a threshold. That worked for the low levels but could jump over a level or
stop near the wrong one, and under a barrier it kept the oscillating form of the equation where the
solution should decay. The web version keeps the same inputs and words on the screen and replaces the core:

| | VB6 (2009) | Quantum web (2026) |
|---|---|---|
| Integrator | Second-order finite difference | Numerov, fourth order |
| Level search | Fixed 5 % energy steps | Sturm node count + bisection |
| Under a barrier (E < V) | Oscillating form | Decaying form — tunnelling |
| Output | Unnormalised ψ | Normalised ψ, \|ψ\|², observables |
| Spectrum | One level at a time | Whole ladder, degeneracies resolved |
| Dynamics | — | Superpositions in time |

## Development

```bash
git clone https://github.com/bayramkotan/quantum.git
cd quantum
npm ci
npm run dev                 # web app: http://localhost:5173/quantum/
npm test                    # JavaScript solver, golden data and CLI (Vitest)
pip install -e ".[dev]" && python -m pytest -q    # Python edition
cargo test                  # Rust edition
npm run golden              # rewrite tests/golden.json from the JavaScript solver
npm run build && npm run screens   # README pictures from the built site (Playwright)
cargo build --release && node tools/cli_parity.mjs   # same output in all three editions
```

```
quantum/
├── src/
│   ├── physics/solver.js        the solver: Numerov, node counting, eigenstates, observables, scattering, packets
│   ├── physics/jobs.js · worker.js   heavy work in a Web Worker
│   ├── components/              Plot, Ladder, PotentialTable, PhiTable, ScatterChart (the web app)
│   ├── lib/io.js · useJob.js · presets.js · i18n.js · App.jsx · styles.css
│   └── qwell/                   Python edition: solver.py, cli.py, fmt.py, gui.py, server.py, presets.py, config.py
├── js/                          Node edition: qwell.js (library), commands.js + cli.js (CLI)
├── rust/                        Rust edition: lib.rs (library + tests), cli.rs + fmt.rs (CLI), main.rs + qw.rs (qwell, qw)
├── build.rs                     bundles web/ into the Rust binary when present
├── tests/
│   ├── golden.json              reference results shared by all three editions
│   ├── solver.test.js · golden.test.js
│   └── test_core.py
├── packaging/                   PyInstaller desktop build
├── public/                      icons, manifest and service worker (offline use)
├── tools/make_golden.mjs · cli_parity.mjs · screenshots.mjs
├── package.json · pyproject.toml · Cargo.toml
└── .github/workflows/release.yml
```

## Releasing

A release is one workflow run, titled `vX.Y.Z: short title`, started after the tag is pushed:

```bash
gh workflow run release.yml -f version=vX.Y.Z -f title="short title"
```

It checks that `src/qwell/__init__.py`, `package.json` and `Cargo.toml` carry the same version, runs
the JavaScript, Python and Rust tests and the command-line parity check, builds the web app, takes the
README pictures from it, publishes both to GitHub Pages, builds the
portable desktop apps for Windows, Linux and macOS, creates the GitHub Release and publishes to PyPI,
npm and crates.io through Trusted Publishing. A version already on a registry is skipped, and a desktop
platform that does not build is left out of the release instead of failing it.

## License

[MIT](https://github.com/bayramkotan/quantum/blob/main/LICENSE) © 2009, 2026 Bayram Kotan — [bayramkotan.com](https://bayramkotan.com)
