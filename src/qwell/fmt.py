"""Number and JSON formatting that matches JavaScript exactly, so every edition prints the same text."""

from __future__ import annotations

import json
import math
from decimal import Decimal


def js_number(x) -> str:
    """Number.prototype.toString() of JavaScript (shortest round-trip digits, JS exponent rules)."""
    if isinstance(x, bool):
        return "true" if x else "false"
    if isinstance(x, int):
        return str(x)
    x = float(x)
    if math.isnan(x):
        return "NaN"
    if math.isinf(x):
        return "Infinity" if x > 0 else "-Infinity"
    if x == 0:
        return "0"
    sign = "-" if x < 0 else ""
    t = Decimal(repr(abs(x))).as_tuple()
    digits = "".join(str(d) for d in t.digits).rstrip("0") or "0"
    # repr may carry trailing zeros (e.g. 100.0); recompute the exponent from the stripped digits
    stripped = len("".join(str(d) for d in t.digits)) - len(digits)
    exp = t.exponent + stripped
    k = len(digits)
    n = k + exp  # position of the decimal point
    if k <= n <= 21:
        s = digits + "0" * (n - k)
    elif 0 < n <= 21:
        s = digits[:n] + "." + digits[n:]
    elif -6 < n <= 0:
        s = "0." + "0" * (-n) + digits
    else:
        e = n - 1
        mant = digits[0] + ("." + digits[1:] if k > 1 else "")
        s = f"{mant}e{'+' if e >= 0 else '-'}{abs(e)}"
    return sign + s


def sig(v) -> str:
    """Number(x.toPrecision(10)).toString()"""
    if isinstance(v, int) and not isinstance(v, bool):
        return str(v)
    x = float(v)
    if not math.isfinite(x):
        return js_number(x)
    return js_number(float(f"{x:.9e}"))


def expo(v: float, d: int) -> str:
    """x.toExponential(d) of JavaScript, e.g. 1.23456789e-5"""
    x = float(v)
    if x == 0:
        x = 0.0
    s = f"{x:.{d}e}"
    mant, e = s.split("e")
    e = int(e)
    return f"{mant}e{'+' if e >= 0 else '-'}{abs(e)}"


def fixed(v: float, d: int) -> str:
    """x.toFixed(d)"""
    s = f"{float(v):.{d}f}"
    return "0" + s[2:] if s.startswith("-0") and float(s) == 0 else s


def pad_end(s, width: int) -> str:
    s = str(s)
    return s + " " * max(0, width - len(s))


def pad_start(s, width: int) -> str:
    s = str(s)
    return " " * max(0, width - len(s)) + s


def _scalar(v) -> str:
    if v is None:
        return "null"
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, (int, float)):
        if isinstance(v, float) and not math.isfinite(v):
            return "null"
        if isinstance(v, float) and v.is_integer() and abs(v) < 1e21:
            return str(int(v))
        return js_number(v)
    if isinstance(v, str):
        return json.dumps(v, ensure_ascii=False)
    raise TypeError(f"cannot serialise {type(v).__name__}")


def to_json(v, indent: int | None = 2, _level: int = 0) -> str:
    """JSON.stringify(v, null, indent) — or JSON.stringify(v) when indent is None."""
    if isinstance(v, dict):
        if not v:
            return "{}"
        if indent is None:
            return "{" + ",".join(f"{_scalar(str(k))}:{to_json(x, None)}" for k, x in v.items()) + "}"
        pad = " " * (indent * (_level + 1))
        end = " " * (indent * _level)
        items = [f"{pad}{_scalar(str(k))}: {to_json(x, indent, _level + 1)}" for k, x in v.items()]
        return "{\n" + ",\n".join(items) + "\n" + end + "}"
    if isinstance(v, (list, tuple)):
        if not v:
            return "[]"
        if indent is None:
            return "[" + ",".join(to_json(x, None) for x in v) + "]"
        pad = " " * (indent * (_level + 1))
        end = " " * (indent * _level)
        return "[\n" + ",\n".join(pad + to_json(x, indent, _level + 1) for x in v) + "\n" + end + "]"
    return _scalar(v)


def table_lines(headers, rows):
    widths = [max([len(str(h))] + [len(str(r[j])) for r in rows]) for j, h in enumerate(headers)]

    def fmt(cells):
        return ("  " + "  ".join(pad_end(c, widths[j]) for j, c in enumerate(cells))).rstrip()

    return [fmt(headers)] + [fmt(r) for r in rows]
