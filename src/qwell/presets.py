"""Default settings and built-in examples — the same as the web app's src/presets.js."""

from __future__ import annotations

import copy

DEFAULT_CONFIG = {
    "E": 4,
    "Lo": 0,
    "Ls": 20,
    "massExponent": 0,
    "variable": "energy",
    "direction": "increase",
    "precision": 2,
    "drawMode": "line",
    "periodic": False,
    "levelCount": 16,
    "view": "diagram",
    "showPsi": True,
    "showProb": True,
    "showForbidden": True,
    "showAll": False,
    "blocks": [
        {"v": 2, "x0": 8, "xs": 15},
        {"v": 5, "x0": 5, "xs": 8},
    ],
    "deltas": [],
}


def _harmonic_blocks():
    out = []
    for x in range(20):
        c = x + 0.5 - 10
        # toFixed(4) in the JS edition
        out.append({"v": float(f"{0.03 * c * c:.4f}"), "x0": x, "xs": x + 1})
    return out


def _with(**kw):
    cfg = copy.deepcopy(DEFAULT_CONFIG)
    cfg.update(kw)
    return cfg


PRESETS = {
    "default": copy.deepcopy(DEFAULT_CONFIG),
    "empty": _with(E=0.1, blocks=[], levelCount=10),
    "barrier": _with(E=1, blocks=[{"v": 1.5, "x0": 9, "xs": 11}], levelCount=14),
    "doubleWell": _with(
        E=0.2,
        blocks=[{"v": 3, "x0": 0, "xs": 4}, {"v": 3, "x0": 9, "xs": 11}, {"v": 3, "x0": 16, "xs": 20}],
        levelCount=10,
    ),
    "step": _with(E=1, blocks=[{"v": 1, "x0": 10, "xs": 20}], levelCount=14),
    "finiteWell": _with(E=0.3, blocks=[{"v": 2, "x0": 0, "xs": 7}, {"v": 2, "x0": 13, "xs": 20}], levelCount=12),
    "harmonic": _with(E=0.5, blocks=_harmonic_blocks(), levelCount=12),
    "kronig": _with(
        E=0.3,
        periodic=True,
        blocks=[{"v": 3, "x0": 0, "xs": 0.5}, {"v": 0, "x0": 0.5, "xs": 2.5}],
        Ls=20,
        levelCount=24,
    ),
    "ramp": _with(E=0.5, blocks=[{"v": 0, "x0": 0, "xs": 20, "v2": 2}], levelCount=12),
    "delta": _with(E=0.1, blocks=[], deltas=[{"s": 1, "x": 10}], levelCount=12),
}

PRESET_NOTES = {
    "default": "step and barrier (the start-up set-up)",
    "empty": "empty infinite well",
    "barrier": "single barrier, tunnelling",
    "doubleWell": "double well, symmetric splitting",
    "step": "potential step",
    "finiteWell": "finite square well",
    "harmonic": "stepped harmonic approximation",
    "kronig": "Kronig–Penney lattice, energy bands",
    "ramp": "linear ramp across the well",
    "delta": "one delta spike in the middle",
}
