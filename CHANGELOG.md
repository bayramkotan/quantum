# Changelog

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
