"""qwell command line — the same commands and options as the Node and Rust editions."""

from __future__ import annotations

import json
import math
import sys

from . import __version__
from .config import load_config, physics, sanitise_config
from .presets import DEFAULT_CONFIG, PRESET_NOTES, PRESETS
from .solver import (
    PRECISION,
    SearchError,
    analytic_level,
    eigenstate,
    fixed_energy,
    is_empty_well,
    make_problem,
    search_from,
    spectrum,
)

HELP = f"""qwell {__version__} — the one-dimensional Schrödinger equation in an infinite well

Usage: qwell <command> [options]

Commands
  gui         open the desktop app (default)
  levels      the first energy levels
  search      eigenstate found from --energy, upward or downward ("Find the function")
  state       eigenstate number --level
  fixed       shoot ψ at a fixed --energy and report ψ(Ls) ("Vary: Phi(1)")
  presets     list the built-in examples
  web         open the interactive web app in the browser
  version     print the version

Options
  --preset NAME          start from a built-in example (see: qwell presets)
  --config FILE          settings saved by the web app (quantum-config.json)
  -E, --energy X         energy E                        (default 4)
  --lo X, --ls X         walls of the infinite well      (default 0 and 20)
  --mass N               mass exponent, m = 10^N         (default 0)
  --block V:X0:XS        potential block; repeat for several
  --periodic             repeat the block pattern across the well
  --precision 1|2|3      bisection tolerance 1e-6, 1e-9, 1e-12 (default 2)
  --direction D          increase | decrease             (default increase)
  --level N              level for "state"
  --count N              number of levels for "levels"   (default 10)
  --csv FILE             write x, V, ψ, |ψ|² for every grid point
  --json                 machine-readable output
  -h, --help             this help

Examples
  qwell levels --preset kronig --count 16
  qwell search -E 4 --block 2:8:15 --block 5:5:8
  qwell state --level 3 --preset doubleWell --csv psi3.csv
"""


class UsageError(Exception):
    pass


def _num(v: str, name: str) -> float:
    try:
        x = float(str(v).replace(",", "."))
    except ValueError:
        raise UsageError(f"{name}: not a number: {v}") from None
    if not math.isfinite(x):
        raise UsageError(f"{name}: not a number: {v}")
    return x


def parse_args(argv):
    out = {"command": None, "blocks": [], "flags": {}}
    i = 0
    value_flags = {
        "--preset": "preset",
        "--config": "config",
        "-E": "E",
        "--energy": "E",
        "--lo": "Lo",
        "--ls": "Ls",
        "--mass": "massExponent",
        "--precision": "precision",
        "--direction": "direction",
        "--level": "level",
        "--count": "count",
        "--csv": "csv",
    }
    numeric = {"E", "Lo", "Ls", "massExponent", "precision", "level", "count"}
    while i < len(argv):
        a = argv[i]
        if a in ("-h", "--help"):
            out["flags"]["help"] = True
        elif a == "--json":
            out["flags"]["json"] = True
        elif a == "--periodic":
            out["flags"]["periodic"] = True
        elif a in value_flags:
            if i + 1 >= len(argv):
                raise UsageError(f"{a} needs a value")
            key = value_flags[a]
            val = argv[i + 1]
            out["flags"][key] = _num(val, a) if key in numeric else val
            i += 1
        elif a == "--block":
            if i + 1 >= len(argv):
                raise UsageError("--block needs a value")
            parts = argv[i + 1].split(":")
            if len(parts) != 3:
                raise UsageError(f"--block wants V:X0:XS, got {argv[i + 1]}")
            v, x0, xs = (_num(p, "--block") for p in parts)
            out["blocks"].append({"v": v, "x0": x0, "xs": xs})
            i += 1
        elif a.startswith("-"):
            raise UsageError(f"unknown option {a}")
        elif out["command"] is None:
            out["command"] = a
        else:
            raise UsageError(f"unexpected argument {a}")
        i += 1
    return out


def build_config(args) -> dict:
    """defaults ← preset ← config file ← explicit options"""
    cfg = dict(DEFAULT_CONFIG)
    flags = args["flags"]
    if "preset" in flags:
        if flags["preset"] not in PRESETS:
            raise UsageError(f"unknown preset {flags['preset']} (see: qwell presets)")
        cfg.update(PRESETS[flags["preset"]])
    if "config" in flags:
        cfg.update(load_config(flags["config"]))
    for k in ("E", "Lo", "Ls", "massExponent", "precision", "direction"):
        if k in flags:
            cfg[k] = flags[k]
    if flags.get("periodic"):
        cfg["periodic"] = True
    if args["blocks"]:
        cfg["blocks"] = args["blocks"]
    if cfg["direction"] not in ("increase", "decrease"):
        raise UsageError("--direction must be increase or decrease")
    if cfg["precision"] not in (1, 2, 3):
        raise UsageError("--precision must be 1, 2 or 3")
    clean = sanitise_config(cfg)
    if not clean["Ls"] > clean["Lo"]:
        raise UsageError("Ls must be greater than Lo")
    return clean


def sig(v) -> str:
    """Ten significant digits, trailing zeros dropped (as Number(x.toPrecision(10)) in JavaScript)."""
    if isinstance(v, int) and not isinstance(v, bool):
        return str(v)
    x = float(v)
    if not math.isfinite(x):
        return str(x)
    y = float(f"{x:.9e}")
    if y == 0:
        return "0"
    if 1e-6 <= abs(y) < 1e21:
        from decimal import Decimal

        d = format(Decimal(repr(y)), "f")
        if "." in d:
            d = d.rstrip("0").rstrip(".")
        return d
    mant, exp = repr(y).split("e")
    return f"{mant}e{int(exp):+d}" if int(exp) > 0 else f"{mant}e{int(exp)}"


def _num_out(v):
    """Integral floats print without .0 in JSON, like JavaScript."""
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return int(v)
    return v


def _clean_json(o):
    if isinstance(o, dict):
        return {k: _clean_json(v) for k, v in o.items()}
    if isinstance(o, list):
        return [_clean_json(v) for v in o]
    return _num_out(o)


def _header(cfg, problem) -> str:
    n = len(problem.blocks)
    per = ", periodic" if cfg["periodic"] else ""
    return (
        f"qwell {__version__} · Lo = {sig(cfg['Lo'])}, Ls = {sig(cfg['Ls'])}, "
        f"m = 10^{cfg['massExponent']}, {n} block{'' if n == 1 else 's'}{per}"
    )


def _state_report(problem, st) -> dict:
    o = st.obs
    r = {
        "n": st.n,
        "E": st.E,
        "nodes": st.nodes,
        "meanX": o.mean_x,
        "deltaX": o.delta_x,
        "meanT": o.mean_t,
        "meanV": o.mean_v,
        "forbidden": o.forbidden,
        "psiMax": o.max,
        "psiMin": o.min,
    }
    if st.n is None:
        r["residual"] = st.residual
    if st.n and is_empty_well(problem):
        r["analytic"] = analytic_level(problem, st.n)
    return r


def _print_state(r) -> None:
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
    for k, v in rows:
        print(f"  {k:<13}{v}")


def write_csv(path, problem, st) -> None:
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        fh.write("i,x,V,psi,psi2\n")
        for i in range(problem.total + 1):
            p = st.psi[i]
            fh.write(f"{i},{problem.Lo + i * problem.dx:.10g},{_num_out(problem.V[i])},{p:.10e},{p * p:.10e}\n")


def main(argv=None) -> int:
    argv = sys.argv[1:] if argv is None else list(argv)
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
        except (OSError, ValueError):
            pass
    try:
        args = parse_args(argv)
    except UsageError as e:
        print(f"qwell: {e}\nTry: qwell --help", file=sys.stderr)
        return 2
    flags = args["flags"]
    if flags.get("help"):
        print(HELP)
        return 0
    cmd = args["command"] or "gui"
    if cmd == "version":
        print(f"qwell {__version__}")
        return 0
    if cmd == "presets":
        if flags.get("json"):
            print(json.dumps(_clean_json(PRESETS), indent=2, ensure_ascii=False))
        else:
            for k in PRESETS:
                print(f"  {k:<12}{PRESET_NOTES.get(k, '')}")
        return 0
    if cmd == "gui":
        from .gui import run

        return run()
    if cmd == "web":
        from .server import serve_and_open

        return serve_and_open()
    if cmd not in ("levels", "search", "state", "fixed"):
        print(f"qwell: unknown command {cmd}\nTry: qwell --help", file=sys.stderr)
        return 2

    try:
        cfg = build_config(args)
    except (UsageError, ValueError, OSError) as e:
        print(f"qwell: {e}", file=sys.stderr)
        return 2
    problem = make_problem(cfg["Lo"], cfg["Ls"], cfg["blocks"], cfg["massExponent"], cfg["periodic"])
    tol = PRECISION[cfg["precision"]]["tol"]

    if cmd == "levels":
        count = max(1, min(60, int(math.floor(flags.get("count", 10) + 0.5))))
        levels = spectrum(problem, count, tol)
        empty = is_empty_well(problem)
        if flags.get("json"):
            rows = []
            for n, E in levels:
                row = {"n": n, "E": E}
                if empty:
                    row["analytic"] = analytic_level(problem, n)
                rows.append(row)
            print(json.dumps(_clean_json({"version": __version__, "config": physics(cfg), "levels": rows}), indent=2))
            return 0
        print(_header(cfg, problem))
        print(f"  {'n':>3}  {'E':<18}{'analytic' if empty else ''}")
        for n, E in levels:
            tail = sig(analytic_level(problem, n)) if empty else ""
            print(f"  {n:>3}  {sig(E):<18}{tail}")
        return 0

    if cmd == "search":
        st = search_from(problem, cfg["E"], cfg["direction"], tol)
        if isinstance(st, SearchError):
            if st.error == "noLevelBelow":
                print("qwell: there is no level below this energy; use --direction increase or a higher --energy", file=sys.stderr)
            else:
                print(f"qwell: level n = {st.n} is beyond the grid resolution; lower --mass or --energy", file=sys.stderr)
            return 1
    elif cmd == "state":
        n = int(math.floor(flags.get("level", 1) + 0.5))
        if n < 1:
            print("qwell: --level must be 1 or more", file=sys.stderr)
            return 2
        st = eigenstate(problem, n, tol)
    else:
        st = fixed_energy(problem, cfg["E"], math.pow(10, -PRECISION[cfg["precision"]]["phi1_exp"]))

    if "csv" in flags:
        write_csv(flags["csv"], problem, st)
    report = _state_report(problem, st)
    if flags.get("json"):
        print(json.dumps(_clean_json({"version": __version__, "config": physics(cfg), "state": report}), indent=2, ensure_ascii=False))
    else:
        print(_header(cfg, problem))
        _print_state(report)
        if "csv" in flags:
            print(f"  written      {flags['csv']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
