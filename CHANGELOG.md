# Changelog

## v0.0.6 — 2026-12-31

A real desktop app: its own command, a full menu bar, keyboard shortcuts, installers and portable builds.

### Desktop app
- New command `qwell-gui [FILE.json] [settings options]` (Python edition). `qwell gui` in the Rust and Node editions now starts it instead of opening the browser, and says how to install it when it is missing.
- Menu bar: File (new, open, open recent, save, save as, export the selected ψ, the plot, the spectrum, all eigenstates and the scattering curve, copy the share link, open in the browser), Edit (undo, redo, cut, copy, paste, clear blocks or deltas, periodic, defaults), View (energy diagram, raw ψ, all levels, line or points, theme, language, zoom, full screen), Examples (all ten), Tools (find, next / previous level, play, wave packet, scattering, draw by hand, ψ table, a built-in command line) and Help (user guide in Turkish and English, keyboard shortcuts, command-line reference, links, check for updates, about).
- Keyboard shortcuts for every menu item; the title shows the file name and a mark for unsaved changes, and closing asks before discarding them.
- Window size, language, theme, zoom and the recent-files list are remembered.
- The web app exposes `window.qwellApi`, which the window drives; in the desktop window the web toolbar gives way to the menu bar.

### Installers and portable builds
- Windows: an Inno Setup installer (Start menu, optional desktop icon, uninstaller, no admin rights needed) and a portable zip.
- Linux: an AppImage, a .deb package (`qwell-gui` on the PATH, menu entry, icon) and a portable tar.gz with a script that adds a menu entry.
- macOS: a .dmg and a portable zip of the app.
- App icons for all three systems.

## v0.0.5 — 2026-12-31

New potentials, scattering, wave packets, and the rest of the open list.

### Physics, in all three editions
- Linear ramps: a block can rise from `v` to `v2` (`--block V:X0:XS:V2`, the V₂ column in the app).
- Delta spikes S·δ(x − x₀) (`--delta S:X`, the new "Delta potentials" table).
- Scattering with the walls taken away: T(E) and R(E) (`qwell scatter`, `transmission`, `scatterSweep`). T + R = 1 to rounding, and the results match the barrier and delta formulas.
- Gaussian wave packets written in the first 40 eigenstates (`qwell evolve --packet X0:SIGMA:K0`, `packetCoefficients`).
- Two new examples: `ramp` and `delta`.

### Web app
- Draw V(x) by hand on the plot; the drawing becomes blocks when you let go.
- A scattering panel with the T(E) and R(E) curves and the values at the chosen energy.
- Wave-packet controls (x₀, σ, k₀) in the time-evolution panel.
- The spectrum, scattering curves and packets are worked out in a Web Worker, so the page stays responsive.
- Works offline and can be installed (manifest, icons, service worker).

### Packages
- The Rust binary bundles the web app, so `qwell web` (and `qwell gui`) work offline in the Rust edition too.
- README pictures are taken from each release's build and published with the site.

### Tests
- A finite-difference Hamiltonian cross-checks the Numerov levels for four examples.
- Barrier and delta transmission against their formulas, the delta-well ground state, ramps and packets, in JavaScript, Python and Rust.
- The command-line parity check covers 96 commands.

## v0.0.4 — 2026-12-30

Everything the app does now has its own command, in all three editions, with `qw` as a short name.

### New commands
- `plot [N]`: ψ and |ψ|² drawn in the terminal, with V(x) and the walls (`--width`, `--height`, `--only psi|prob`).
- `potential`: the blocks as a table and a profile of V(x).
- `table [N]`: ψ values for any part of the grid, including the 200 points past the wall (`--range`, `--from`, `--to`, `--step`).
- `bands`: energy bands and gaps of a periodic potential (one band per number of cells).
- `tunnel`: the forbidden-region probability, ⟨x⟩ and Δx of each level.
- `analytic`: numerical levels next to E_n = n²π²/(2mL²) with the relative error.
- `evolve 1,2[,…]`: a superposition in time, with ⟨x⟩, Δx and the left-half probability per step; `--out` writes |Ψ(x,t)|² and Re Ψ as CSV.
- `export`: levels or states as CSV or JSON (`--what`, `--format`, `--count`, `--step`, `--out`).
- `config new | show | check`: write, print or validate a settings file in the web app's format.
- `share`: a link that opens the same settings in the web app (`--open`).
- `presets show NAME`, `update [--check]`, `info`, `completion bash|zsh|fish|powershell`, `help [COMMAND]`.
- `-v`, `-V`, `--version` and `--Version` all print the version; `state N`, `plot N` and `table N` take the level directly.
- `qwell web` and the desktop window open with the settings given on the command line.

### Editions
- Python: `src/qwell/fmt.py` formats numbers and JSON exactly as JavaScript does; `qw` entry point.
- Rust: the command line moves to `rust/cli.rs` and `rust/fmt.rs`; second binary `qw`; `qwell web` opens the live app.
- Node: `qw` bin next to `qwell`.

### Tests
- `tools/cli_parity.mjs` runs the Node, Python and Rust editions on 72 commands (including the files they write) and fails if their output differs; it runs in the release workflow.
- New Vitest, pytest and Rust tests for the plot size, Kronig–Penney bands, double-well evolution, share links and completion scripts.

## v0.0.3 — 2026-12-28

The solver ships as **qwell** on PyPI and crates.io and as **@bayramkotan/qwell** on npm (npm refuses the bare name as too close to `quill`); the command is `qwell` everywhere.

### Packages
- PyPI (`pip install qwell`): Python port of the solver, the `qwell` command line and a desktop window that shows the web app in a native Qt window (PySide6 + Qt WebEngine).
- crates.io (`cargo install qwell`): Rust port of the solver as a library and the `qwell` command line.
- npm (`npm install -g @bayramkotan/qwell`): the web app's own solver as a library, the `qwell` command line and `qwell web`, which serves the bundled web app offline.
- Portable desktop builds for Windows, Linux and macOS attached to each GitHub Release.

### Command line (same in all three editions)
- `levels`, `search`, `state`, `fixed`, `presets`, `web`, `version`; Python also has `gui`.
- `--preset`, `--config` (files saved by the web app), `--energy`, `--lo`, `--ls`, `--mass`, `--block V:X0:XS`, `--periodic`, `--precision`, `--direction`, `--level`, `--count`, `--csv`, `--json`.

### Tests
- `tests/golden.json`, written by the JavaScript solver, is the reference for the Python and Rust ports; all three agree to the last digit or two.
- JavaScript (Vitest), Python (pytest) and Rust (cargo test) suites run in the release workflow.

### Release
- One workflow run per release, started with `gh workflow run release.yml -f version=… -f title=…` and titled `vX.Y.Z: title`: tests, GitHub Pages, desktop builds, GitHub Release, PyPI, npm and crates.io (Trusted Publishing).
- READMEs in English and Turkish gain install, command-line and library sections.

## v0.0.2 — 2026-12-05

A rebuild of the solver and the interface. Every control of the VB6 original is kept.

### Solver
- Numerov integration on the original 10 000-step grid, plus 200 points past the right wall.
- Eigenvalues by Sturm node counting and bisection: no level is ever skipped, even near-degenerate pairs.
- *Find the function* searches up (*Increase*) or down (*Decrease*) from the given energy.
- *Vary: Phi(1)* now means a shot at fixed energy, with the boundary residual ψ(Ls)/ψmax reported.
- Under a barrier (E < V) the solution decays, so tunnelling is modelled correctly.
- Normalised states; ⟨x⟩, Δx, ⟨T⟩, ⟨V⟩ and the probability in classically forbidden regions.
- Analytic comparison for the empty well.
- Periodic repetition of the block pattern (VB6 `Check1`).
- Overflow-safe for masses from 10⁻¹⁰ to 10¹⁰; a resolution guard for levels the grid cannot resolve.

### Interface
- Energy-diagram view with each ψₙ on its own level, and a raw ψ view.
- Clickable level ladder on the plot's energy axis; near-degenerate levels drawn side by side.
- Time evolution of superpositions (Shift-click levels, then *Play*).
- Editable potential table and eight built-in examples, including Kronig–Penney bands.
- Save / open settings as JSON, shareable links, CSV and PNG export, virtualised ψ table.
- Turkish and English interface; paper and blackboard themes; keyboard shortcuts; responsive layout.

### Project
- Solver tests with Vitest, run on every release.
- One workflow run per release, titled with the version: tests, build, GitHub Pages deploy and a GitHub Release.
- New READMEs in English and Turkish, with screenshots and the numerical method.

## v0.0.1 — 2026-01-26

First React + Vite port of the 2009 VB6 program, deployed to GitHub Pages.
