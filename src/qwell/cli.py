"""qwell command line (Python edition) — a line-by-line port of js/commands.js.

tools/cli_parity.mjs runs the Node, Python and Rust editions on the same commands
and compares their output, so all three print the same thing.
"""

from __future__ import annotations

import base64
import copy
import json
import math
import os
import platform
import subprocess
import sys
import urllib.request
import webbrowser

from . import __version__
from .config import sanitise_config
from .fmt import expo, fixed, js_number, pad_end, sig, table_lines, to_json
from .presets import DEFAULT_CONFIG, PRESET_NOTES, PRESETS
from .solver import (
    PRECISION,
    SearchError,
    analytic_level,
    eigenstate,
    fixed_energy,
    is_empty_well,
    make_problem,
    max_resolvable_level,
    packet_coefficients,
    scatter_sweep,
    search_from,
    spectrum,
    transmission,
)

VERSION = __version__
LIVE_URL = "https://bayramkotan.github.io/quantum/"
REPO_URL = "https://github.com/bayramkotan/quantum"

COMMANDS = [
    ("levels", "the first energy levels", "qwell levels [--count N]"),
    ("search", 'eigenstate found from --energy, up or down ("Find the function")', "qwell search [-E X] [--direction increase|decrease]"),
    ("state", "eigenstate number N with all its observables", "qwell state N [--csv FILE]"),
    ("fixed", 'shoot ψ at a fixed energy and report ψ(Ls) ("Vary: Phi(1)")', "qwell fixed [-E X] [--csv FILE]"),
    ("plot", "draw ψ and |ψ|² in the terminal", "qwell plot [N] [--width W] [--height H] [--only psi|prob]"),
    ("potential", "the potential V(x): blocks and profile", "qwell potential [--width W]"),
    ("table", "ψ value table (0–9999 and 10000–10199)", "qwell table [N] [--range main|ext] [--from I] [--to J] [--step K]"),
    ("bands", "energy bands and gaps of a periodic potential", "qwell bands [--count N]"),
    ("tunnel", "probability in the classically forbidden region, level by level", "qwell tunnel [--count N]"),
    ("scatter", "transmission T(E) and reflection R(E) with the walls taken away", "qwell scatter [--from E1] [--to E2] [--count N] [--out FILE]"),
    ("analytic", "numerical levels against the empty-well formula", "qwell analytic [--count N]"),
    ("evolve", "time evolution of a superposition of levels", "qwell evolve 1,2[,3…] | --packet X0:SIGMA:K0 [--count M] [--t-end T] [--frames F] [--out FILE] [--step K]"),
    ("export", "levels or states as CSV or JSON", "qwell export [--what levels|states] [--format csv|json] [--count N] [--step K] [--out FILE]"),
    ("config", "settings files: new, show, check", "qwell config new [FILE] | config show | config check FILE"),
    ("share", "link that opens these settings in the web app", "qwell share [--open]"),
    ("presets", 'built-in examples; "presets show NAME" prints one', "qwell presets [show NAME]"),
    ("web", "open the interactive app in the browser", "qwell web"),
    ("gui", "open the desktop app with its menu bar (Python edition; also qwell-gui)", "qwell gui [FILE.json]"),
    ("update", "update qwell to the latest release", "qwell update [--check]"),
    ("info", "version and installation details", "qwell info"),
    ("completion", "shell completion script: bash, zsh, fish, powershell", "qwell completion bash|zsh|fish|powershell"),
    ("version", "print the version", "qwell version"),
    ("help", "help for a command", "qwell help [COMMAND]"),
]
COMMAND_NAMES = [c[0] for c in COMMANDS]

OPTIONS = [
    ("--preset NAME", "start from a built-in example (see: qwell presets)"),
    ("--config FILE", "settings saved by the web app (quantum-config.json)"),
    ("-E, --energy X", "energy E (default 4)"),
    ("--lo X, --ls X", "walls of the infinite well (default 0 and 20)"),
    ("--mass N", "mass exponent, m = 10^N (default 0)"),
    ("--block V:X0:XS[:V2]", "potential block, flat or a ramp from V to V2; repeat for several"),
    ("--delta S:X", "delta spike of strength S at X; repeat for several"),
    ("--periodic", "repeat the block pattern across the well"),
    ("--precision 1|2|3", "bisection tolerance 1e-6, 1e-9, 1e-12 (default 2)"),
    ("--direction D", "increase | decrease (default increase)"),
    ("--level N", "level number (same as the N after state, plot, table)"),
    ("--count N", "number of levels"),
    ("--levels LIST", "levels for evolve, e.g. 1,2"),
    ("--packet X0:SIGMA:K0", "evolve: start from a Gaussian wave packet"),
    ("--t-end T", "evolve: end time (default one slowest beat period)"),
    ("--frames F", "evolve: number of time steps (default 40)"),
    ("--width W, --height H", "plot size in characters (default 72 × 21)"),
    ("--only psi|prob", "plot: draw only ψ or only |ψ|²"),
    ("--range main|ext", "table: the well (0–9999) or past the wall (10000–10199)"),
    ("--from I, --to J, --step K", "table / export / evolve: grid indices and stride"),
    ("--from E1, --to E2", "scatter: energy range"),
    ("--what levels|states", "export: what to write (default levels)"),
    ("--format csv|json", "export: file format (default csv)"),
    ("--out FILE", "write to a file instead of the terminal"),
    ("--csv FILE", "state, search, fixed: write x, V, ψ, |ψ|² for every grid point"),
    ("--open", "share: open the link in the browser"),
    ("--check", "update: only check for a newer release"),
    ("--json", "machine-readable output"),
    ("-h, --help", "help"),
    ("-v, --version", "version"),
]


class UsageError(Exception):
    pass


class RunError(Exception):
    pass


def js_round(x: float) -> int:
    return int(math.floor(x + 0.5))


def main_help():
    lines = [
        f"qwell {VERSION} — the one-dimensional Schrödinger equation in an infinite well",
        "",
        "Usage: qwell <command> [options]      (short name: qw)",
        "",
        "Commands",
    ]
    lines += [f"  {pad_end(n, 12)}{s}" for n, s, _ in COMMANDS]
    lines += ["", "Options"]
    lines += [f"  {pad_end(o, 28)}{d}" for o, d in OPTIONS]
    lines += [
        "",
        "Examples",
        "  qwell levels --preset kronig --count 16",
        "  qwell search -E 4 --block 2:8:15 --block 5:5:8",
        "  qwell plot 3 --preset doubleWell",
        "  qwell evolve 1,2 --preset doubleWell",
        "  qwell scatter --preset barrier",
        "  qwell evolve --packet 6:1:2",
        "  qwell help evolve",
    ]
    return lines


def command_help(name):
    for n, s, u in COMMANDS:
        if n == name:
            return [
                f"qwell {n} — {s}",
                "",
                f"Usage: {u}",
                "",
                "Settings options (--preset, --config, -E, --lo, --ls, --mass, --block, --delta, --periodic, --precision) apply to every command that computes.",
                "See: qwell --help",
            ]
    return None


# ───────────────────────────── arguments ─────────────────────────────

VALUE_FLAGS = {
    "--preset": "preset", "--config": "config", "-E": "E", "--energy": "E", "--lo": "Lo", "--ls": "Ls",
    "--mass": "massExponent", "--precision": "precision", "--direction": "direction", "--level": "level",
    "--count": "count", "--csv": "csv", "--levels": "levels", "--t-end": "tEnd", "--frames": "frames",
    "--width": "width", "--height": "height", "--only": "only", "--range": "range", "--from": "from",
    "--to": "to", "--step": "step", "--what": "what", "--format": "format", "--out": "out",
    "--packet": "packet",
}
NUMERIC = {"E", "Lo", "Ls", "massExponent", "precision", "level", "count", "tEnd", "frames", "width", "height", "from", "to", "step"}
BOOL_FLAGS = {"--json": "json", "--periodic": "periodic", "--open": "open", "--check": "check", "-h": "help", "--help": "help"}
VERSION_FLAGS = {"-v", "-V", "--version", "--Version"}


def to_number(v, name):
    s = str(v).replace(",", ".").strip()
    try:
        x = float(s)
    except ValueError:
        raise UsageError(f"{name}: not a number: {v}") from None
    if s == "" or not math.isfinite(x) or s.lower() in ("nan", "inf", "-inf", "infinity", "-infinity"):
        raise UsageError(f"{name}: not a number: {v}")
    return int(x) if x.is_integer() and "." not in s and "e" not in s.lower() else x


def _is_negative_number(a: str) -> bool:
    return len(a) > 1 and a[0] == "-" and a[1].isdigit()


def parse_args(argv):
    out = {"command": None, "positionals": [], "blocks": [], "deltas": [], "flags": {}}
    i = 0
    while i < len(argv):
        a = argv[i]
        if a in VERSION_FLAGS:
            out["flags"]["version"] = True
        elif a in BOOL_FLAGS:
            out["flags"][BOOL_FLAGS[a]] = True
        elif a in VALUE_FLAGS:
            if i + 1 >= len(argv):
                raise UsageError(f"{a} needs a value")
            key = VALUE_FLAGS[a]
            out["flags"][key] = to_number(argv[i + 1], a) if key in NUMERIC else argv[i + 1]
            i += 1
        elif a == "--block":
            if i + 1 >= len(argv):
                raise UsageError("--block needs a value")
            parts = argv[i + 1].split(":")
            if len(parts) not in (3, 4):
                raise UsageError(f"--block wants V:X0:XS or V:X0:XS:V2, got {argv[i + 1]}")
            nums = [to_number(p, "--block") for p in parts]
            blk = {"v": nums[0], "x0": nums[1], "xs": nums[2]}
            if len(nums) == 4:
                blk["v2"] = nums[3]
            out["blocks"].append(blk)
            i += 1
        elif a == "--delta":
            if i + 1 >= len(argv):
                raise UsageError("--delta needs a value")
            parts = argv[i + 1].split(":")
            if len(parts) != 2:
                raise UsageError(f"--delta wants S:X, got {argv[i + 1]}")
            sv, x = (to_number(p, "--delta") for p in parts)
            out["deltas"].append({"s": sv, "x": x})
            i += 1
        elif a.startswith("-") and not _is_negative_number(a):
            raise UsageError(f"unknown option {a}")
        elif out["command"] is None:
            out["command"] = a
        else:
            out["positionals"].append(a)
        i += 1
    return out


def _read_json(path):
    try:
        with open(path, encoding="utf-8") as fh:
            return json.load(fh)
    except FileNotFoundError:
        raise UsageError(f"{path}: no such file") from None
    except (ValueError, OSError):
        raise UsageError(f"{path}: not valid JSON") from None


def build_config(args) -> dict:
    """defaults ← preset ← config file ← explicit options"""
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    f = args["flags"]
    if "preset" in f:
        if f["preset"] not in PRESETS:
            raise UsageError(f"unknown preset {f['preset']} (see: qwell presets)")
        cfg.update(copy.deepcopy(PRESETS[f["preset"]]))
    if "config" in f:
        raw = _read_json(f["config"])
        if not isinstance(raw, dict):
            raise UsageError(f"{f['config']}: not valid JSON")
        if raw.get("format") not in (None, "quantum-config"):
            raise UsageError(f"{f['config']}: not a quantum-config file")
        cfg.update(raw)
    for k in ("E", "Lo", "Ls", "massExponent", "precision", "direction"):
        if k in f:
            cfg[k] = f[k]
    if f.get("periodic"):
        cfg["periodic"] = True
    if args["blocks"]:
        cfg["blocks"] = args["blocks"]
    if args["deltas"]:
        cfg["deltas"] = args["deltas"]
    if cfg["direction"] not in ("increase", "decrease"):
        raise UsageError("--direction must be increase or decrease")
    if cfg["precision"] not in (1, 2, 3):
        raise UsageError("--precision must be 1, 2 or 3")
    clean = sanitise_config(cfg)
    if not clean["Ls"] > clean["Lo"]:
        raise UsageError("Ls must be greater than Lo")
    return clean


def int_flag(f, key, fallback, lo, hi):
    v = fallback if key not in f else js_round(f[key])
    if v < lo or v > hi:
        name = "t-end" if key == "tEnd" else key
        raise UsageError(f"--{name} must be between {lo} and {hi}")
    return v


def level_arg(args):
    if args["positionals"]:
        raw = to_number(args["positionals"][0], "level")
    elif args["flags"].get("level") is not None:
        raw = args["flags"]["level"]
    else:
        return None
    n = js_round(raw)
    if n < 1:
        raise UsageError("the level must be 1 or more")
    return n


# ───────────────────────────── shared output pieces ─────────────────────────────

def physics(c):
    return {k: c[k] for k in ("E", "Lo", "Ls", "massExponent", "precision", "direction", "periodic", "blocks", "deltas")}


def pretty(o):
    return to_json(o, 2).split("\n")


def header(cfg, problem):
    n = len(problem.blocks)
    d = len(problem.deltas)
    deltas = f", {d} delta{'' if d == 1 else 's'}" if d else ""
    return (
        f"qwell {VERSION} · Lo = {sig(cfg['Lo'])}, Ls = {sig(cfg['Ls'])}, m = 10^{cfg['massExponent']}, "
        f"{n} block{'' if n == 1 else 's'}{deltas}{', periodic' if cfg['periodic'] else ''}"
    )


def state_report(problem, st):
    o = st.obs
    r = {
        "n": st.n, "E": st.E, "nodes": st.nodes, "meanX": o.mean_x, "deltaX": o.delta_x, "meanT": o.mean_t,
        "meanV": o.mean_v, "forbidden": o.forbidden, "psiMax": o.max, "psiMin": o.min,
    }
    if st.n is None:
        r["residual"] = st.residual
    if st.n and is_empty_well(problem):
        r["analytic"] = analytic_level(problem, st.n)
    return r


def state_lines(r):
    rows = [
        ("level n", "—" if r["n"] is None else r["n"]),
        ("energy E", sig(r["E"])),
        ("nodes", r["nodes"]),
        ("<x>", sig(r["meanX"])),
        ("Δx", sig(r["deltaX"])),
        ("<T>", sig(r["meanT"])),
        ("<V>", sig(r["meanV"])),
        ("P(V > E)", f"{sig(r['forbidden'] * 100)} %"),
        ("ψ max", sig(r["psiMax"])),
        ("ψ min", sig(r["psiMin"])),
    ]
    if "residual" in r:
        rows.append(("ψ(Ls)/ψ max", sig(r["residual"])))
    if "analytic" in r:
        rows.append(("analytic E", sig(r["analytic"])))
    return [f"  {pad_end(k, 13)}{v}" for k, v in rows]


def grid_csv(problem, st):
    lines = ["i,x,V,psi,psi2"]
    for i in range(problem.total + 1):
        p = st.psi[i]
        lines.append(f"{i},{sig(problem.Lo + i * problem.dx)},{js_number(problem.V[i])},{expo(p, 10)},{expo(p * p, 10)}")
    return "\n".join(lines) + "\n"


def _write(path, text):
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)


def resolve_state(args, cfg, problem, tol):
    n = level_arg(args)
    if n is not None:
        return eigenstate(problem, n, tol)
    st = search_from(problem, cfg["E"], cfg["direction"], tol)
    if isinstance(st, SearchError):
        if st.error == "noLevelBelow":
            raise RunError("there is no level below this energy; use --direction increase or a higher --energy")
        raise RunError(f"level n = {st.n} is beyond the grid resolution; lower --mass or --energy")
    return st


def share_url(cfg):
    return LIVE_URL + "#s=" + base64.b64encode(to_json(cfg, None).encode("utf-8")).decode("ascii")


def config_file(cfg):
    return to_json({"format": "quantum-config", "version": VERSION, **cfg}, 2) + "\n"


def emit(out, path, text):
    if path:
        _write(path, text)
        out.append(f"written {path}")
    else:
        out.extend(text[:-1].split("\n") if text.endswith("\n") else text.split("\n"))


# ───────────────────────────── terminal pictures ─────────────────────────────

def plot_lines(problem, st, W, H, only):
    N, V = problem.N, problem.V

    def idx(c):
        return int(math.floor(c * N / (W - 1) + 0.5))

    def row_of(a):
        return min(H - 1, max(0, int(math.floor((1 - a) * (H - 1) / 2 + 0.5))))

    grid = [[" "] * W for _ in range(H)]
    peak = 0.0
    peak_p = 0.0
    for i in range(N + 1):
        peak = max(peak, abs(st.psi[i]))
        peak_p = max(peak_p, st.psi[i] * st.psi[i])
    z = row_of(0)
    for c in range(W):
        grid[z][c] = "-"
    if problem.v_max > 0:
        for c in range(W):
            f = V[idx(c)] / problem.v_max
            if f > 0:
                for r in range(row_of(0.85 * f), z):
                    grid[r][c] = ":"
    if only != "psi" and peak_p > 0:
        for c in range(W):
            grid[row_of(0.95 * st.psi[idx(c)] ** 2 / peak_p)][c] = "."
    if only != "prob" and peak > 0:
        for c in range(W):
            grid[row_of(st.psi[idx(c)] / peak)][c] = "*"
    if st.n:
        title = f"n = {st.n}   E = {sig(st.E)}   nodes = {st.nodes}"
    else:
        title = f"E = {sig(st.E)}   (fixed-energy shot, not an eigenstate unless ψ(Ls) = 0)"
    left, right, mid = sig(problem.Lo), sig(problem.Ls), sig((problem.Lo + problem.Ls) / 2)
    axis = [" "] * (W + 2)

    def put(s, at):
        for k, ch in enumerate(s):
            if 0 <= at + k < len(axis):
                axis[at + k] = ch

    put(left, 0)
    put(mid, (W + 2 - len(mid)) // 2)
    put(right, W + 2 - len(right))
    return (
        [title]
        + ["|" + "".join(row) + "|" for row in grid]
        + ["".join(axis).rstrip(), "  * ψ    . |ψ|²    : V(x), scaled    - zero    | infinite walls"]
    )


def potential_lines(cfg, problem, W):
    H = 8
    lines = [header(cfg, problem)]
    if not problem.blocks and not problem.deltas:
        lines.append("  no blocks: V = 0 everywhere inside the walls")
    elif problem.blocks:
        ramps = any(b.v2 is not None for b in problem.blocks)
        if ramps:
            lines += table_lines(
                ["block", "V", "V2", "x0", "xs"],
                [[k + 1, sig(b.v), "—" if b.v2 is None else sig(b.v2), sig(b.x0), sig(b.xs)] for k, b in enumerate(problem.blocks)],
            )
        else:
            lines += table_lines(
                ["block", "V", "x0", "xs"],
                [[k + 1, sig(b.v), sig(b.x0), sig(b.xs)] for k, b in enumerate(problem.blocks)],
            )
    if problem.deltas:
        lines += table_lines(["delta", "S", "x"], [[k + 1, sig(d.s), sig(d.x)] for k, d in enumerate(problem.deltas)])
    if problem.period > 0:
        lines.append(f"  periodic: the pattern repeats every {sig(problem.period)} ({js_round(problem.L / problem.period)} cells)")
    lines.append(f"  V min = {sig(problem.v_min)}, V max = {sig(problem.v_max)}")
    if problem.v_max > 0:
        def idx(c):
            return int(math.floor(c * problem.N / (W - 1) + 0.5))

        levels = [js_round(problem.V[idx(c)] / problem.v_max * H) for c in range(W)]
        for r in range(H):
            lines.append("|" + "".join("#" if H - r <= l else " " for l in levels) + "|")
        lines.append("+" + "-" * W + "+")
        lo, ls = sig(problem.Lo), sig(problem.Ls)
        lines.append((lo + " " * max(1, W + 2 - len(lo) - len(ls)) + ls).rstrip())
    return lines


# ───────────────────────────── commands ─────────────────────────────

def cmd_levels(args, cfg, problem, tol):
    count = int_flag(args["flags"], "count", 10, 1, 60)
    levels = spectrum(problem, count, tol)
    empty = is_empty_well(problem)
    if args["flags"].get("json"):
        rows = [({"n": n, "E": E, "analytic": analytic_level(problem, n)} if empty else {"n": n, "E": E}) for n, E in levels]
        return pretty({"version": VERSION, "config": physics(cfg), "levels": rows})
    rows = [([n, sig(E), sig(analytic_level(problem, n))] if empty else [n, sig(E)]) for n, E in levels]
    return [header(cfg, problem)] + table_lines(["n", "E", "analytic"] if empty else ["n", "E"], rows)


def cmd_state(args, cfg, problem, tol, kind):
    f = args["flags"]
    if kind == "state":
        st = eigenstate(problem, level_arg(args) or 1, tol)
    elif kind == "search":
        st = resolve_state({**args, "positionals": [], "flags": {**f, "level": None}}, cfg, problem, tol)
    else:
        st = fixed_energy(problem, cfg["E"], math.pow(10, -PRECISION[cfg["precision"]]["phi1_exp"]))
    out = []
    if f.get("csv"):
        _write(f["csv"], grid_csv(problem, st))
    report = state_report(problem, st)
    if f.get("json"):
        out += pretty({"version": VERSION, "config": physics(cfg), "state": report})
    else:
        out += [header(cfg, problem)] + state_lines(report)
        if f.get("csv"):
            out.append(f"  {pad_end('written', 13)}{f['csv']}")
    return out


def cmd_plot(args, cfg, problem, tol):
    f = args["flags"]
    W = int_flag(f, "width", 72, 20, 400)
    H = int_flag(f, "height", 21, 7, 200)
    only = f.get("only")
    if only is not None and only not in ("psi", "prob"):
        raise UsageError("--only must be psi or prob")
    st = resolve_state(args, cfg, problem, tol)
    return [header(cfg, problem)] + plot_lines(problem, st, W, H, only)


def cmd_potential(args, cfg, problem, tol):
    W = int_flag(args["flags"], "width", 72, 20, 400)
    if args["flags"].get("json"):
        blocks = [b.as_dict() for b in problem.blocks]
        deltas = [d.as_dict() for d in problem.deltas]
        return pretty({"version": VERSION, "config": physics(cfg), "blocks": blocks, "deltas": deltas, "period": problem.period, "vMin": problem.v_min, "vMax": problem.v_max})
    return potential_lines(cfg, problem, W)


def cmd_table(args, cfg, problem, tol):
    f = args["flags"]
    rng = f.get("range", "main")
    if rng not in ("main", "ext"):
        raise UsageError("--range must be main or ext")
    lo = 0 if rng == "main" else problem.N
    hi = problem.N - 1 if rng == "main" else problem.total - 1
    frm = int_flag(f, "from", lo, lo, hi)
    to = int_flag(f, "to", hi, frm, hi)
    step = int_flag(f, "step", 100 if rng == "main" else 10, 1, 100000)
    st = resolve_state(args, cfg, problem, tol)
    rows = [[i, fixed(problem.Lo + i * problem.dx, 4), expo(st.psi[i], 8)] for i in range(frm, to + 1, step)]
    if f.get("json"):
        return pretty({"n": st.n, "E": st.E, "range": rng, "rows": [{"i": r[0], "x": problem.Lo + r[0] * problem.dx, "psi": st.psi[r[0]]} for r in rows]})
    title = f"ψ of level n = {st.n}, E = {sig(st.E)}" if st.n else f"ψ at E = {sig(st.E)}"
    return [header(cfg, problem), f"{title} · indices {frm}–{to}, step {step}"] + table_lines(["i", "x", "ψ"], rows)


def cmd_bands(args, cfg, problem, tol):
    if not problem.period > 0:
        raise RunError("bands need a periodic potential: add --periodic or use --preset kronig")
    cells = js_round(problem.L / problem.period)
    if cells < 2:
        raise RunError("the pattern fits only once in the well; make the period shorter or the well wider")
    count = int_flag(args["flags"], "count", min(60, 3 * cells), cells, 60)
    levels = spectrum(problem, count, tol)
    bands = []
    k = 0
    while k + cells <= len(levels):
        sl = levels[k:k + cells]
        bands.append({"band": len(bands) + 1, "from": sl[0][0], "to": sl[-1][0], "Emin": sl[0][1], "Emax": sl[-1][1]})
        k += cells
    for j, b in enumerate(bands):
        b["width"] = b["Emax"] - b["Emin"]
        b["gap"] = bands[j + 1]["Emin"] - b["Emax"] if j + 1 < len(bands) else None
    if args["flags"].get("json"):
        return pretty({"version": VERSION, "config": physics(cfg), "cells": cells, "bands": bands})
    return [header(cfg, problem), f"  {cells} cells, so each band holds {cells} levels"] + table_lines(
        ["band", "levels", "E min", "E max", "width", "gap above"],
        [[b["band"], f"{b['from']}–{b['to']}", sig(b["Emin"]), sig(b["Emax"]), sig(b["width"]), "—" if b["gap"] is None else sig(b["gap"])] for b in bands],
    )


def cmd_tunnel(args, cfg, problem, tol):
    count = int_flag(args["flags"], "count", 10, 1, 60)
    rows = []
    for n in range(1, min(count, max_resolvable_level(problem)) + 1):
        s = eigenstate(problem, n, tol)
        rows.append({"n": n, "E": s.E, "forbidden": s.obs.forbidden, "meanX": s.obs.mean_x, "deltaX": s.obs.delta_x})
    if args["flags"].get("json"):
        return pretty({"version": VERSION, "config": physics(cfg), "levels": rows})
    return [header(cfg, problem)] + table_lines(
        ["n", "E", "P(V > E)", "<x>", "Δx"],
        [[r["n"], sig(r["E"]), f"{sig(r['forbidden'] * 100)} %", sig(r["meanX"]), sig(r["deltaX"])] for r in rows],
    )


def cmd_scatter(args, cfg, problem, tol):
    f = args["flags"]
    count = int_flag(f, "count", 40, 2, 2000)
    top = max(problem.v_max, cfg["E"])
    e_to = f["to"] if "to" in f else (2 * top if top > 0 else 1)
    e_from = f["from"] if "from" in f else e_to / count
    if not (e_from > 0) or not (e_to > e_from):
        raise UsageError("scatter wants energies 0 < --from < --to")
    k_max = math.pi / (12 * problem.dx)
    e_max = (k_max * k_max) / (2 * problem.mass)
    if e_to > e_max:
        raise UsageError(f"--to is beyond the grid resolution (at most {sig(e_max)})")
    points = scatter_sweep(problem, e_from, e_to, count)
    at = transmission(problem, cfg["E"]) if cfg["E"] > 0 else None
    out_path = f.get("out")
    if out_path:
        _write(out_path, "\n".join(["E,T,R"] + [f"{expo(p['E'], 15)},{expo(p['T'], 15)},{expo(p['R'], 15)}" for p in points]) + "\n")
    out = []
    if f.get("json"):
        out += pretty({"version": VERSION, "config": physics(cfg), "at": at, "from": e_from, "to": e_to, "points": points})
    else:
        out += [header(cfg, problem), "  scattering: walls taken away, V = 0 outside [Lo, Ls], wave coming in from the left"]
        if at:
            out.append(f"  at E = {sig(at['E'])}: T = {sig(at['T'])}, R = {sig(at['R'])}")
        out += table_lines(
            ["E", "T", "R", "T  0 ─────────── 1"],
            [[sig(p["E"]), sig(p["T"]), sig(p["R"]), "#" * js_round(p["T"] * 20)] for p in points],
        )
    if out_path:
        out.append(f"written {out_path}")
    return out


def cmd_analytic(args, cfg, problem, tol):
    count = int_flag(args["flags"], "count", 10, 1, 60)
    rows = []
    for n, E in spectrum(problem, count, tol):
        a = analytic_level(problem, n)
        rows.append({"n": n, "E": E, "analytic": a, "error": abs(E - a) / a})
    if args["flags"].get("json"):
        return pretty({"version": VERSION, "config": physics(cfg), "levels": rows})
    out = [header(cfg, problem), "  analytic: E_n = n²π² / (2 m L²)"]
    if not is_empty_well(problem):
        out.append("  note: the formula is for the empty well; the numerical column includes your blocks")
    out += table_lines(["n", "numerical", "analytic", "rel. error"], [[r["n"], sig(r["E"]), sig(r["analytic"]), expo(r["error"], 2)] for r in rows])
    return out


def parse_level_list(s):
    parts = [p.strip() for p in str(s).split(",") if p.strip() != ""]
    ns = [js_round(to_number(p, "levels")) for p in parts]
    if not ns or any(n < 1 for n in ns):
        raise UsageError("levels must be a list like 1,2")
    return sorted(set(ns))


def parse_packet(s):
    parts = str(s).split(":")
    if len(parts) != 3:
        raise UsageError(f"--packet wants X0:SIGMA:K0, got {s}")
    x0, sigma, k0 = (to_number(p, "--packet") for p in parts)
    if not sigma > 0:
        raise UsageError("--packet: SIGMA must be positive")
    return {"x0": x0, "sigma": sigma, "k0": k0}


def cmd_evolve(args, cfg, problem, tol):
    f = args["flags"]
    lst = args["positionals"][0] if args["positionals"] else f.get("levels")
    packet = None
    if "packet" in f:
        if lst is not None:
            raise UsageError("evolve takes either levels or --packet, not both")
        pk = parse_packet(f["packet"])
        basis = int_flag(f, "count", 40, 1, 60)
        states, c_a, c_b, captured = packet_coefficients(problem, pk["x0"], pk["sigma"], pk["k0"], basis, tol)
        ns = [st.n for st in states]
        packet = {**pk, "captured": captured}
    else:
        if lst is None:
            raise UsageError("evolve needs levels, e.g. qwell evolve 1,2, or --packet X0:SIGMA:K0")
        ns = parse_level_list(lst)
        states = [eigenstate(problem, n, tol) for n in ns]
        c_a = [1 / math.sqrt(len(states))] * len(states)
        c_b = [0.0] * len(states)
    Es = [s.E for s in states]
    spread = max(Es) - min(Es)
    if "tEnd" in f:
        t_end = f["tEnd"]
    elif packet:
        t_end = (2 * math.pi) / Es[0]
    else:
        t_end = (2 * math.pi) / (spread if spread > 0 else Es[0])
    if not t_end > 0:
        raise UsageError("--t-end must be positive")
    frames = int_flag(f, "frames", 40, 1, 10000)
    step = int_flag(f, "step", 10, 1, 100000)
    N, dx, Lo = problem.N, problem.dx, problem.Lo
    mid = (problem.Lo + problem.Ls) / 2
    summary = []
    csv = ["frame,t,i,x,prob,re"]
    out_path = f.get("out")
    xs = [Lo + i * dx for i in range(N + 1)]
    ws = [(0.5 if i == 0 or i == N else 1.0) * dx for i in range(N + 1)]
    for fr in range(frames + 1):
        t = t_end * fr / frames
        re = [0.0] * (N + 1)
        im = [0.0] * (N + 1)
        for k, st in enumerate(states):
            co = math.cos(-st.E * t)
            si = math.sin(-st.E * t)
            cr = c_a[k] * co - c_b[k] * si
            ci = c_a[k] * si + c_b[k] * co
            psi = st.psi
            for i in range(N + 1):
                re[i] += cr * psi[i]
                im[i] += ci * psi[i]
        px = px2 = left = 0.0
        for i in range(N + 1):
            w = ws[i]
            p = re[i] * re[i] + im[i] * im[i]
            x = xs[i]
            px += w * p * x
            px2 += w * p * x * x
            if x < mid:
                left += w * p
            if out_path and i % step == 0:
                csv.append(f"{fr},{sig(t)},{i},{sig(x)},{expo(p, 8)},{expo(re[i], 8)}")
        summary.append({"frame": fr, "t": t, "meanX": px, "deltaX": math.sqrt(max(0.0, px2 - px * px)), "left": left})
    out = []
    if out_path:
        _write(out_path, "\n".join(csv) + "\n")
    if f.get("json"):
        doc = {"version": VERSION, "config": physics(cfg)}
        if packet:
            doc["packet"] = packet
        doc.update({"levels": ns, "energies": Es, "tEnd": t_end, "frames": summary})
        out += pretty(doc)
    else:
        if packet:
            out += [header(cfg, problem), f"  Ψ(0) = Gaussian packet x0 = {sig(packet['x0'])}, σ = {sig(packet['sigma'])}, k0 = {sig(packet['k0'])} in {len(ns)} levels ({sig(packet['captured'] * 100)} % of it kept),  t from 0 to {sig(t_end)} in {frames} steps"]
        else:
            out += [header(cfg, problem), f"  Ψ = (ψ{' + ψ'.join(str(n) for n in ns)}) / √{len(ns)},  t from 0 to {sig(t_end)} in {frames} steps"]
        out += table_lines(
            ["frame", "t", "<x>", "Δx", "P(x < mid)"],
            [[s["frame"], sig(s["t"]), sig(s["meanX"]), sig(s["deltaX"]), f"{sig(s['left'] * 100)} %"] for s in summary],
        )
    if out_path:
        out.append(f"written {out_path}")
    return out


def cmd_export(args, cfg, problem, tol):
    f = args["flags"]
    what = f.get("what", "levels")
    fmt = f.get("format", "csv")
    if what not in ("levels", "states"):
        raise UsageError("--what must be levels or states")
    if fmt not in ("csv", "json"):
        raise UsageError("--format must be csv or json")
    empty = is_empty_well(problem)
    if what == "levels":
        levels = spectrum(problem, int_flag(f, "count", 10, 1, 60), tol)
        if fmt == "json":
            rows = [({"n": n, "E": E, "analytic": analytic_level(problem, n)} if empty else {"n": n, "E": E}) for n, E in levels]
            text = to_json({"version": VERSION, "config": physics(cfg), "levels": rows}, 2) + "\n"
        else:
            head = "n,E,analytic" if empty else "n,E"
            body = [
                f"{n},{expo(E, 15)},{expo(analytic_level(problem, n), 15)}" if empty else f"{n},{expo(E, 15)}" for n, E in levels
            ]
            text = "\n".join([head] + body) + "\n"
    else:
        count = int_flag(f, "count", 4, 1, 60)
        step = int_flag(f, "step", 10, 1, 100000)
        states = [eigenstate(problem, n, tol) for n in range(1, min(count, max_resolvable_level(problem)) + 1)]
        idx = list(range(0, problem.N + 1, step))
        if fmt == "json":
            text = to_json(
                {
                    "version": VERSION,
                    "config": physics(cfg),
                    "step": step,
                    "x": [problem.Lo + i * problem.dx for i in idx],
                    "V": [problem.V[i] for i in idx],
                    "states": [{"n": s.n, "E": s.E, "nodes": s.nodes, "psi": [s.psi[i] for i in idx]} for s in states],
                },
                None,
            ) + "\n"
        else:
            lines = ["i,x,V," + ",".join(f"psi{s.n}" for s in states)]
            for i in idx:
                lines.append(f"{i},{sig(problem.Lo + i * problem.dx)},{js_number(problem.V[i])}," + ",".join(expo(s.psi[i], 10) for s in states))
            text = "\n".join(lines) + "\n"
    out = []
    emit(out, f.get("out"), text)
    return out


KNOWN_KEYS = {"format", "version", *DEFAULT_CONFIG.keys()}


def _finite(v):
    try:
        return math.isfinite(float(v)) and not isinstance(v, bool)
    except (TypeError, ValueError):
        return False


def check_config(path):
    try:
        with open(path, encoding="utf-8") as fh:
            raw = json.load(fh)
    except FileNotFoundError:
        return ["no such file"], []
    except (ValueError, OSError):
        return ["not valid JSON"], []
    errors, warnings = [], []
    if not isinstance(raw, dict):
        return ["the file must hold a JSON object"], warnings
    if raw.get("format") is not None and raw["format"] != "quantum-config":
        errors.append(f'format is "{raw["format"]}", expected "quantum-config"')
    for k in raw:
        if k not in KNOWN_KEYS:
            warnings.append(f'unknown key "{k}" is ignored')
    for k in ("E", "Lo", "Ls", "massExponent", "levelCount"):
        if k in raw and not _finite(raw[k]):
            errors.append(f"{k} is not a number")
    c = sanitise_config(raw)
    if _finite(raw.get("E")) and float(raw["E"]) < 0:
        warnings.append("E is negative; its absolute value is used")
    if not c["Ls"] > c["Lo"]:
        errors.append("Ls must be greater than Lo")
    if "precision" in raw and not (_finite(raw["precision"]) and float(raw["precision"]) in (1, 2, 3)):
        errors.append("precision must be 1, 2 or 3")
    if "direction" in raw and raw["direction"] not in ("increase", "decrease"):
        errors.append("direction must be increase or decrease")
    if "blocks" in raw and not isinstance(raw["blocks"], list):
        errors.append("blocks must be a list")
    for k, b in enumerate(raw["blocks"] if isinstance(raw.get("blocks"), list) else []):
        vals = [b.get(key) if isinstance(b, dict) else None for key in ("v", "x0", "xs")]
        if not all(_finite(v) for v in vals):
            errors.append(f"block {k + 1}: v, x0 and xs must be numbers")
            continue
        v, x0, xs = (float(x) for x in vals)
        if v < 0:
            warnings.append(f"block {k + 1}: negative height {sig(v)} is used as {sig(-v)}")
        if "v2" in b and b["v2"] is not None:
            if not _finite(b["v2"]):
                errors.append(f"block {k + 1}: v2 must be a number")
            elif float(b["v2"]) < 0:
                warnings.append(f"block {k + 1}: negative v2 {sig(float(b['v2']))} is used as {sig(-float(b['v2']))}")
        if not xs > x0:
            errors.append(f"block {k + 1}: xs must be greater than x0")
        elif xs <= c["Lo"] or x0 >= c["Ls"]:
            warnings.append(f"block {k + 1}: lies outside the well and has no effect")
    if "deltas" in raw and not isinstance(raw["deltas"], list):
        errors.append("deltas must be a list")
    for k, d in enumerate(raw["deltas"] if isinstance(raw.get("deltas"), list) else []):
        vals = [d.get(key) if isinstance(d, dict) else None for key in ("s", "x")]
        if not all(_finite(v) for v in vals):
            errors.append(f"delta {k + 1}: s and x must be numbers")
            continue
        sv, x = (float(t) for t in vals)
        if sv < 0:
            warnings.append(f"delta {k + 1}: negative strength {sig(sv)} is used as {sig(-sv)}")
        if x <= c["Lo"] or x >= c["Ls"]:
            warnings.append(f"delta {k + 1}: lies on or outside the walls and has no effect")
    return errors, warnings


def cmd_config(args):
    pos = args["positionals"]
    sub = pos[0] if pos else None
    if sub == "new":
        cfg = build_config(args)
        path = pos[1] if len(pos) > 1 else args["flags"].get("out", "quantum-config.json")
        _write(path, config_file(cfg))
        return [f"written {path}"]
    if sub == "show":
        return config_file(build_config(args))[:-1].split("\n")
    if sub == "check":
        path = pos[1] if len(pos) > 1 else args["flags"].get("config")
        if not path:
            raise UsageError("config check needs a file: qwell config check quantum-config.json")
        errors, warnings = check_config(path)
        out = [f"error: {e}" for e in errors] + [f"warning: {w}" for w in warnings]
        if not errors:
            tail = f" ({len(warnings)} warning{'' if len(warnings) == 1 else 's'})" if warnings else ""
            out.append(f"{path}: ok{tail}")
        if errors:
            raise RunError("\n".join(out))
        return out
    raise UsageError("config needs a subcommand: new, show or check")


def cmd_share(args):
    url = share_url(build_config(args))
    if args["flags"].get("open"):
        webbrowser.open(url)
    return [url]


def cmd_presets(args):
    pos = args["positionals"]
    if pos and pos[0] == "show":
        name = pos[1] if len(pos) > 1 else None
        if not name or name not in PRESETS:
            raise UsageError(f"unknown preset {name} (see: qwell presets)" if name else "unknown preset (see: qwell presets)")
        return pretty(PRESETS[name])
    if pos:
        raise UsageError(f"unknown presets subcommand {pos[0]}")
    if args["flags"].get("json"):
        return pretty(PRESETS)
    return [f"  {pad_end(k, 12)}{PRESET_NOTES.get(k, '')}" for k in PRESETS]


COMPLETION_VALUES = [
    ("--preset", list(PRESET_NOTES.keys())),
    ("--direction", ["increase", "decrease"]),
    ("--precision", ["1", "2", "3"]),
    ("--only", ["psi", "prob"]),
    ("--range", ["main", "ext"]),
    ("--what", ["levels", "states"]),
    ("--format", ["csv", "json"]),
]
COMPLETION_OPTIONS = [
    "--preset", "--config", "--energy", "--lo", "--ls", "--mass", "--block", "--delta", "--periodic", "--precision",
    "--direction", "--level", "--count", "--levels", "--packet", "--t-end", "--frames", "--width", "--height", "--only",
    "--range", "--from", "--to", "--step", "--what", "--format", "--out", "--csv", "--open", "--check",
    "--json", "--help", "--version",
]


def completion_script(shell):
    cmds = " ".join(COMMAND_NAMES)
    opts = " ".join(COMPLETION_OPTIONS)
    values = dict(COMPLETION_VALUES)
    if shell in ("bash", "zsh"):
        lines = [f'# qwell completion — add to your shell profile: eval "$(qwell completion {shell})"']
        if shell == "zsh":
            lines.append("autoload -U +X bashcompinit && bashcompinit")
        lines += [
            "_qwell() {",
            "  local cur prev",
            '  cur="${COMP_WORDS[COMP_CWORD]}"',
            '  prev="${COMP_WORDS[COMP_CWORD-1]}"',
            '  case "$prev" in',
        ]
        lines += [f'    {o}) COMPREPLY=($(compgen -W "{" ".join(v)}" -- "$cur")); return ;;' for o, v in COMPLETION_VALUES]
        lines += [
            '    --config|--out|--csv) COMPREPLY=($(compgen -f -- "$cur")); return ;;',
            "  esac",
            '  if [ "$COMP_CWORD" -eq 1 ]; then',
            f'    COMPREPLY=($(compgen -W "{cmds}" -- "$cur"))',
            "  else",
            f'    COMPREPLY=($(compgen -W "{opts}" -- "$cur"))',
            "  fi",
            "}",
            "complete -F _qwell qwell qw",
        ]
        return "\n".join(lines)
    if shell == "fish":
        lines = ["# qwell completion — save as ~/.config/fish/completions/qwell.fish"]
        for prog in ("qwell", "qw"):
            lines.append(f'complete -c {prog} -f -n "__fish_use_subcommand" -a "{cmds}"')
            for o in COMPLETION_OPTIONS:
                v = values.get(o)
                lines.append(f"complete -c {prog} -l {o[2:]}" + (f' -xa "{" ".join(v)}"' if v else ""))
        return "\n".join(lines)
    if shell == "powershell":
        vals = [f"    '{o}' = @({', '.join(repr_ps(x) for x in v)})" for o, v in COMPLETION_VALUES]
        return "\n".join(
            [
                "# qwell completion — add to $PROFILE: qwell completion powershell | Out-String | Invoke-Expression",
                "Register-ArgumentCompleter -Native -CommandName qwell, qw -ScriptBlock {",
                "  param($wordToComplete, $commandAst, $cursorPosition)",
                f"  $commands = @({', '.join(repr_ps(c) for c in COMMAND_NAMES)})",
                f"  $options = @({', '.join(repr_ps(o) for o in COMPLETION_OPTIONS)})",
                "  $values = @{",
                *vals,
                "  }",
                "  $words = $commandAst.CommandElements | ForEach-Object { $_.ToString() }",
                '  $prev = if ($words.Count -ge 2) { $words[$words.Count - 1] } else { "" }',
                '  if ($wordToComplete -ne "" -and $words.Count -ge 2) { $prev = $words[$words.Count - 2] }',
                "  if ($values.ContainsKey($prev)) { $list = $values[$prev] }",
                '  elseif ($words.Count -le 2 -and -not $wordToComplete.StartsWith("-")) { $list = $commands }',
                "  else { $list = $options }",
                "  $list | Where-Object { $_ -like \"$wordToComplete*\" } | ForEach-Object { [System.Management.Automation.CompletionResult]::new($_, $_, 'ParameterValue', $_) }",
                "}",
            ]
        )
    return None


def repr_ps(s):
    return f"'{s}'"


def cmd_completion(args):
    shell = args["positionals"][0] if args["positionals"] else None
    s = completion_script(shell)
    if not s:
        raise UsageError("completion needs a shell: bash, zsh, fish or powershell")
    return s.split("\n")


# ── environment-dependent commands (not part of the cross-edition parity test) ──

def cmd_info():
    from .server import web_available

    try:
        import PySide6  # noqa: F401

        qt = f"PySide6 {PySide6.__version__}"
        try:
            import PySide6.QtWebEngineWidgets  # noqa: F401

            qt += " with Qt WebEngine (qwell gui works)"
        except ImportError:
            qt += " without Qt WebEngine (qwell gui opens the browser)"
    except ImportError:
        qt = "PySide6 not installed (qwell gui opens the browser)"
    return [
        f"qwell {VERSION} (Python edition, PyPI qwell)",
        f"  python      {platform.python_version()} on {sys.platform}-{platform.machine().lower()}",
        f"  package     {os.path.dirname(os.path.abspath(__file__))}",
        f"  web app     {'bundled (qwell web works offline)' if web_available() else 'not bundled (qwell web opens the live app)'}",
        f"  desktop     {qt}",
        f"  live app    {LIVE_URL}",
        f"  source      {REPO_URL}",
        "  also        cargo install qwell · npm install -g @bayramkotan/qwell",
    ]


def cmd_update(args):
    try:
        with urllib.request.urlopen("https://pypi.org/pypi/qwell/json", timeout=15) as r:
            latest = json.load(r)["info"]["version"]
    except Exception:  # noqa: BLE001
        print("qwell: could not reach PyPI", file=sys.stderr)
        return 1
    if latest == VERSION:
        print(f"qwell {VERSION} is up to date")
        return 0
    print(f"qwell {VERSION} → {latest} available")
    if args["flags"].get("check"):
        return 0
    cmd = [sys.executable, "-m", "pip", "install", "--upgrade", "qwell"]
    r = subprocess.run(cmd, capture_output=True, text=True)
    if r.returncode != 0 and "externally-managed" in (r.stderr + r.stdout):
        r = subprocess.run(cmd + ["--break-system-packages"], capture_output=True, text=True)
    sys.stdout.write(r.stdout[-2000:])
    if r.returncode != 0:
        sys.stderr.write(r.stderr[-2000:])
        return 1
    return 0


SETTINGS_FLAGS = ("preset", "config", "E", "Lo", "Ls", "massExponent", "precision", "direction", "periodic")


def settings_fragment(args):
    """#s=… for the web app, only when the command line sets something (else the app keeps its last session)."""
    if not args["blocks"] and not args["deltas"] and not any(k in args["flags"] for k in SETTINGS_FLAGS):
        return ""
    return share_url(build_config(args))[len(LIVE_URL):]


def serve_web(args):
    from .server import serve_and_open

    return serve_and_open(settings_fragment(args))


# ───────────────────────────── entry point ─────────────────────────────

COMPUTE = {
    "levels": cmd_levels,
    "search": lambda a, c, p, t: cmd_state(a, c, p, t, "search"),
    "state": lambda a, c, p, t: cmd_state(a, c, p, t, "state"),
    "fixed": lambda a, c, p, t: cmd_state(a, c, p, t, "fixed"),
    "plot": cmd_plot,
    "potential": cmd_potential,
    "table": cmd_table,
    "bands": cmd_bands,
    "tunnel": cmd_tunnel,
    "scatter": cmd_scatter,
    "analytic": cmd_analytic,
    "evolve": cmd_evolve,
    "export": cmd_export,
}


def execute(argv, default="gui"):
    """Runs one command; returns (code, lines, errors) without printing."""
    try:
        args = parse_args(argv)
    except UsageError as e:
        return 2, [], [f"qwell: {e}", "Try: qwell --help"]
    f = args["flags"]
    if f.get("version") and not args["command"]:
        return 0, [f"qwell {VERSION}"], []
    cmd = args["command"] or default
    if f.get("help") or cmd == "help":
        topic = (args["positionals"][0] if args["positionals"] else None) if cmd == "help" else args["command"]
        if topic and topic not in COMMAND_NAMES:
            return 2, [], [f"qwell: unknown command {topic}", "Try: qwell --help"]
        return 0, (command_help(topic) if topic else main_help()), []
    try:
        if cmd == "version":
            return 0, [f"qwell {VERSION}"], []
        if cmd == "presets":
            return 0, cmd_presets(args), []
        if cmd == "config":
            return 0, cmd_config(args), []
        if cmd == "share":
            return 0, cmd_share(args), []
        if cmd == "completion":
            return 0, cmd_completion(args), []
        if cmd == "info":
            return 0, cmd_info(), []
        fn = COMPUTE.get(cmd)
        if fn is None:
            return 2, [], [f"qwell: unknown command {cmd}", "Try: qwell --help"]
        cfg = build_config(args)
        problem = make_problem(cfg["Lo"], cfg["Ls"], cfg["blocks"], cfg["massExponent"], cfg["periodic"], cfg["deltas"])
        return 0, fn(args, cfg, problem, PRECISION[cfg["precision"]]["tol"]), []
    except UsageError as e:
        return 2, [], [f"qwell: {e}"]
    except RunError as e:
        msg = str(e).split("\n")
        return 1, [], [f"qwell: {msg[0]}"] + msg[1:]


def main(argv=None) -> int:
    argv = sys.argv[1:] if argv is None else list(argv)
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8")
            except (OSError, ValueError):
                pass
    try:
        pre = parse_args(argv)
    except UsageError:
        pre = None
    if pre is not None and not pre["flags"].get("help"):
        cmd = pre["command"]
        if cmd in ("web", "update", "gui") or (cmd is None and not pre["flags"].get("version")):
            try:
                if cmd == "update":
                    return cmd_update(pre)
                if cmd == "web":
                    return serve_web(pre)
                build_config(pre)  # validate options before opening a window
            except (UsageError, RunError) as e:
                print(f"qwell: {e}", file=sys.stderr)
                return 2
            from .gui import run

            json_path = next((p for p in pre["positionals"] if str(p).lower().endswith(".json")), None)
            return run(settings_fragment(pre), json_path)
    code, lines, errors = execute(argv)
    if lines:
        print("\n".join(lines))
    if errors:
        print("\n".join(errors), file=sys.stderr)
    return code


if __name__ == "__main__":
    raise SystemExit(main())
