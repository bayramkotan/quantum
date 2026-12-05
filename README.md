<div align="center">

# Quantum

**An interactive solver for the one-dimensional Schrödinger equation:<br>infinite wells, potential barriers, tunnelling, energy bands and time evolution — in the browser.**

[![Deploy](https://github.com/bayramkotan/quantum/actions/workflows/deploy.yml/badge.svg)](https://github.com/bayramkotan/quantum/actions/workflows/deploy.yml)
[![Release](https://img.shields.io/github/v/release/bayramkotan/quantum?color=2b3fcf&label=release)](https://github.com/bayramkotan/quantum/releases)
[![License: MIT](https://img.shields.io/badge/license-MIT-15233b.svg)](LICENSE)
![React 18](https://img.shields.io/badge/React-18-15233b?logo=react&logoColor=white)
![Vite 5](https://img.shields.io/badge/Vite-5-15233b?logo=vite&logoColor=white)

[**Open the live app**](https://bayramkotan.github.io/quantum/) &nbsp;·&nbsp; [Türkçe README](README.tr.md) &nbsp;·&nbsp; [Changelog](CHANGELOG.md)

<img src="docs/screenshot-paper.png" alt="Quantum: the n = 14 eigenstate of a well with a step and a barrier, drawn on its energy level, with the level ladder on the right" width="100%">

</div>

---

Quantum draws the stationary states of a particle trapped between two infinitely high walls, with any
number of rectangular potential blocks placed inside. You type an energy; it finds the nearest
eigenstate, draws the wavefunction ψ(x) and the probability density |ψ(x)|² on its energy level, lists
the whole spectrum beside the plot, and tells you how much of the particle sits where classical physics
says it cannot be.

It is the web edition of a program written in **Visual Basic 6 at Istanbul University in 2009**. This version keeps every control of the original — energy, walls, mass exponent, *Değişen / Değişim / Hassasiyet*,
line or point drawing, the phi value viewer, periodic repetition, saving and spreadsheet export — and
rebuilds the numerics so that no level is ever skipped.

## Contents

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

## Features

**Solver**
- Numerov integration on the original 10 000-step grid (plus the 200 points past the right wall).
- Eigenvalues by Sturm node counting and bisection — bracketed, monotonic, never misses a level.
- *Find the function* searches up or down from your energy, exactly like the VB6 button did.
- Fixed-energy mode (*Değişen: Phi(1)*) shoots ψ at any energy and reports whether ψ(Ls) vanishes.
- Mass from 10⁻¹⁰ to 10¹⁰ (ħ = 1), three precision settings, automatic resolution guard.
- Negative energies and potentials are taken as their absolute value.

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

**Working with it**
- Potential blocks edited in place; eight ready-made examples, including Kronig–Penney energy bands.
- Save and open settings as JSON, share a set-up as a link, download CSV (opens in Excel) and PNG.
- The full ψ table (0–9999 and 10000–10199), virtualised.
- Turkish and English interface; *paper* and *blackboard* themes; works on phones.

## Gallery

<table>
<tr>
<td width="50%"><img src="docs/kronig-penney.png" alt="Kronig–Penney lattice: eight barriers, the lowest levels gather into a band of eight"></td>
<td width="50%"><img src="docs/double-well-evolution.png" alt="Double well: a superposition of the three lowest levels evolving in time"></td>
</tr>
<tr>
<td><b>Kronig–Penney.</b> Eight identical barriers repeat across the well; the levels collect into bands of eight, the one-dimensional origin of band structure in solids.</td>
<td><b>Double well, time evolution.</b> The two lowest states are almost degenerate. Their superposition moves from one well to the other through the barrier.</td>
</tr>
</table>

<img src="docs/screenshot-board.png" alt="Blackboard theme, English interface: a stepped harmonic potential with all twelve levels drawn" width="100%">

<sub>Blackboard theme, English interface: a stepped harmonic potential with every level drawn. The levels are almost evenly spaced, as for the quantum harmonic oscillator.</sub>

## The physics

The program solves the time-independent Schrödinger equation in one dimension,

$$-\frac{\hbar^2}{2m}\,\frac{d^2\psi}{dx^2} + V(x)\,\psi(x) = E\,\psi(x),$$

in units where $\hbar = 1$ and $m = 10^{\,n}$ with *n* the mass exponent. The particle is confined
between infinite walls at $L_o$ and $L_s$, so

$$\psi(L_o) = \psi(L_s) = 0 .$$

Inside, $V(x)$ is zero except on the blocks you add. Each block has a height $V$ and an extent
$[X_0, X_s)$; where blocks overlap, the first one in the list wins, as in the original program. With
*Repeat periodically* the pattern from $L_o$ to the right edge of the last block tiles the whole well.

For an empty well the answer is known in closed form,

$$E_n = \frac{n^2 \pi^2 \hbar^2}{2 m L^2}, \qquad \psi_n(x) = \sqrt{\tfrac{2}{L}}\,\sin\!\frac{n\pi (x - L_o)}{L},$$

and the app shows it beside the numerical result as a running check.

Where $E < V$ the solution no longer oscillates but decays, $\psi \sim e^{-\kappa x}$ with
$\kappa = \sqrt{2m(V - E)}/\hbar$. A thin enough barrier leaves a non-zero amplitude on the far side:
**tunnelling**. The read-out *Probability in forbidden region* is

$$P_{V>E} = \int_{V(x) > E} |\psi(x)|^2\,dx ,$$

the share of the particle found where a classical particle with the same energy could never be.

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

## Files, links and shortcuts

- **Share a set-up.** The address bar always holds the current settings; *Copy link* puts it on the clipboard.
- **Settings file.** *Save* writes `quantum-config.json`:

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
npm run dev      # http://localhost:5173/quantum/
npm test         # solver tests (Vitest)
npm run build    # static site in dist/
```

```
quantum/
├── index.html
├── public/favicon.svg
├── src/
│   ├── physics/solver.js        Numerov integrator, node counting, eigenstates, observables
│   ├── components/
│   │   ├── Plot.jsx             canvas figure: grid, hatched potentials, ψ, |ψ|², hover read-out
│   │   ├── Ladder.jsx           energy-level ladder on the shared energy axis
│   │   ├── PotentialTable.jsx   editable block list
│   │   └── PhiTable.jsx         virtualised ψ value table
│   ├── lib/io.js                JSON / link / CSV / storage helpers
│   ├── presets.js               defaults and built-in examples
│   ├── i18n.js                  Turkish and English text
│   ├── App.jsx
│   └── styles.css               paper and blackboard themes
├── tests/solver.test.js
└── .github/workflows/deploy.yml
```

The solver is plain JavaScript with no dependencies and can be imported on its own:

```js
import { makeProblem, searchFrom } from './src/physics/solver.js'

const problem = makeProblem({ Lo: 0, Ls: 20, blocks: [{ v: 5, x0: 5, xs: 8 }] })
const state = searchFrom(problem, 4, 'increase', 1e-9)
console.log(state.n, state.E, state.obs.forbidden)
```

## Releasing

Pushing a tag `vX.Y.Z` starts one workflow run titled `vX.Y.Z: GitHub Pages + Release`. It installs
with `npm ci`, runs the tests, builds, publishes the site to GitHub Pages and creates a GitHub Release
with the built site attached as `quantum-vX.Y.Z-site.zip`. The workflow can also be run by hand from the
Actions tab with a version number.

GitHub Pages must be set to **Source: GitHub Actions** under *Settings → Pages*.

## License

[MIT](LICENSE) © 2009, 2026 Bayram Kotan — [bayramkotan.com](https://bayramkotan.com)
