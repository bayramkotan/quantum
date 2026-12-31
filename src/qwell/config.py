"""Settings in the web app's format (quantum-config.json), cleaned the same way as src/lib/io.js."""

from __future__ import annotations

import copy
import json
import math

from .presets import DEFAULT_CONFIG

_NUM_KEYS = ("E", "Lo", "Ls", "massExponent", "levelCount")
_BOOL_KEYS = ("periodic", "showPsi", "showProb", "showForbidden", "showAll")


def _num(v):
    try:
        x = float(v)
    except (TypeError, ValueError):
        return None
    return x if math.isfinite(x) else None


def _js_round(x: float) -> int:
    """Math.round: halves go up (Python's round() goes to even)."""
    return int(math.floor(x + 0.5))


def sanitise_config(raw) -> dict:
    """Keep only known keys with the right types; the result is always usable."""
    out = copy.deepcopy(DEFAULT_CONFIG)
    if not isinstance(raw, dict):
        return out
    for k in _NUM_KEYS:
        if k in raw:
            x = _num(raw[k])
            if x is not None:
                out[k] = x
    if _num(raw.get("precision")) in (1, 2, 3):
        out["precision"] = int(_num(raw["precision"]))
    if raw.get("variable") in ("energy", "phi1"):
        out["variable"] = raw["variable"]
    if raw.get("direction") in ("increase", "decrease"):
        out["direction"] = raw["direction"]
    if raw.get("drawMode") in ("line", "points"):
        out["drawMode"] = raw["drawMode"]
    if raw.get("view") in ("diagram", "raw"):
        out["view"] = raw["view"]
    for k in _BOOL_KEYS:
        if isinstance(raw.get(k), bool):
            out[k] = raw[k]
    if isinstance(raw.get("blocks"), list):
        blocks = []
        for b in raw["blocks"]:
            if not isinstance(b, dict):
                continue
            v, x0, xs = _num(b.get("v")), _num(b.get("x0")), _num(b.get("xs"))
            if None in (v, x0, xs):
                continue
            blk = {"v": abs(v), "x0": x0, "xs": xs}
            if b.get("v2") is not None and _num(b.get("v2")) is not None:
                blk["v2"] = abs(_num(b.get("v2")))
            blocks.append(blk)
        out["blocks"] = blocks[:256]
    if isinstance(raw.get("deltas"), list):
        deltas = []
        for d in raw["deltas"]:
            if not isinstance(d, dict):
                continue
            sv, x = _num(d.get("s")), _num(d.get("x"))
            if None in (sv, x):
                continue
            deltas.append({"s": abs(sv), "x": x})
        out["deltas"] = deltas[:64]
    out["E"] = abs(out["E"])
    out["massExponent"] = max(-10, min(10, _js_round(out["massExponent"])))
    out["levelCount"] = max(4, min(40, _js_round(out["levelCount"])))
    return out


def load_config(path: str) -> dict:
    with open(path, encoding="utf-8") as fh:
        raw = json.load(fh)
    if raw.get("format") not in (None, "quantum-config"):
        raise ValueError("not a quantum-config file")
    return raw


def physics(cfg: dict) -> dict:
    """The keys that decide the numbers (what --json prints back)."""
    return {k: cfg[k] for k in ("E", "Lo", "Ls", "massExponent", "precision", "direction", "periodic", "blocks", "deltas")}
