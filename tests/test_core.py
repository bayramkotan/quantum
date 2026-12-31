"""Python edition: checked against tests/golden.json (written by the JavaScript solver)."""

import json
import math
from pathlib import Path

import pytest

from qwell import (
    PRESETS,
    analytic_level,
    eigenstate,
    fixed_energy,
    make_problem,
    problem_from_config,
    sanitise_config,
    search_from,
    spectrum,
)
from qwell.cli import main
from qwell.solver import SearchError, count_below

GOLDEN = json.loads((Path(__file__).parent / "golden.json").read_text(encoding="utf-8"))
CASES = {c["name"]: c for c in GOLDEN["cases"]}


def close(a, b, rel=1e-8, abs_=1e-12):
    return math.isclose(a, b, rel_tol=rel, abs_tol=abs_)


def problem_of(case):
    c = case["config"]
    return make_problem(c["Lo"], c["Ls"], c["blocks"], c["massExponent"], c["periodic"])


def check_state(st, ref):
    assert st.n == ref["n"]
    assert st.nodes == ref["nodes"]
    assert close(st.E, ref["E"])
    peak = max(abs(ref["obs"]["max"]), abs(ref["obs"]["min"]))
    for k, v in st.obs.as_dict().items():
        assert close(v, ref["obs"][k], rel=1e-6, abs_=1e-9 * max(1.0, peak)), k
    for i, v in ref["psi"].items():
        i = int(i)
        tol = 1e-6 * peak if i <= 10000 else 1e-4 * max(peak, abs(v))
        assert abs(st.psi[i] - v) <= tol, (i, st.psi[i], v)
    if "residual" in ref:
        assert close(st.residual, ref["residual"], rel=1e-6, abs_=1e-9)


@pytest.mark.parametrize("name", list(CASES))
def test_levels_match_golden(name):
    case = CASES[name]
    levels = spectrum(problem_of(case), 8, GOLDEN["tol"])
    assert [n for n, _ in levels] == list(range(1, 9))
    for (_, E), ref in zip(levels, case["levels"]):
        assert close(E, ref), (E, ref)


@pytest.mark.parametrize("name", list(CASES))
def test_states_match_golden(name):
    case = CASES[name]
    p = problem_of(case)
    tol = GOLDEN["tol"]
    check_state(eigenstate(p, 3, tol), case["state3"])


@pytest.mark.parametrize("name", ["default", "doubleWell", "empty"])
def test_search_and_fixed_match_golden(name):
    case = CASES[name]
    p = problem_of(case)
    E = PRESETS[name]["E"]
    check_state(search_from(p, E, "increase", GOLDEN["tol"]), case["searchUp"])
    check_state(fixed_energy(p, E, 1e-5), case["fixed"])


def test_analytic_levels():
    p = make_problem(0, 20)
    for n in (1, 2, 5, 10):
        E = eigenstate(p, n, 1e-12).E
        assert abs(E - analytic_level(p, n)) / analytic_level(p, n) < 1e-6


def test_count_below_is_consistent():
    p = problem_from_config(PRESETS["default"])
    for n, E in spectrum(p, 6, 1e-10):
        assert count_below(p, E * (1 - 1e-6)) == n - 1
        assert count_below(p, E * (1 + 1e-6)) == n


def test_decrease_below_ground_state():
    p = make_problem(0, 20)
    r = search_from(p, analytic_level(p, 1) * 0.5, "decrease")
    assert isinstance(r, SearchError) and r.error == "noLevelBelow"


def test_sanitise_takes_absolute_values():
    c = sanitise_config({"E": -4, "blocks": [{"v": -5, "x0": 5, "xs": 8}], "massExponent": 2.5})
    assert c["E"] == 4 and c["blocks"][0]["v"] == 5 and c["massExponent"] == 3


def test_cli_levels_json(capsys):
    assert main(["levels", "--preset", "empty", "--count", "3", "--json"]) == 0
    out = json.loads(capsys.readouterr().out)
    assert [r["n"] for r in out["levels"]] == [1, 2, 3]
    assert close(out["levels"][0]["E"], CASES["empty"]["levels"][0], rel=1e-6)


def test_cli_search_text(capsys):
    assert main(["search", "-E", "4", "--block", "2:8:15", "--block", "5:5:8"]) == 0
    out = capsys.readouterr().out
    assert "level n      14" in out


def test_cli_usage_errors(capsys):
    assert main(["--block", "1:2"]) == 2
    assert main(["levels", "--lo", "5", "--ls", "1"]) == 2
    assert main(["nonsense"]) == 2


def test_cli_csv(tmp_path):
    out = tmp_path / "psi.csv"
    assert main(["state", "--level", "2", "--preset", "empty", "--csv", str(out)]) == 0
    lines = out.read_text().splitlines()
    assert lines[0] == "i,x,V,psi,psi2" and len(lines) == 10202


def test_cli_new_commands():
    from qwell.cli import execute

    code, lines, _ = execute(["bands", "--preset", "kronig", "--json"])
    out = json.loads("\n".join(lines))
    assert code == 0 and out["cells"] == 8 and out["bands"][0]["to"] == 8
    code, lines, _ = execute(["plot", "1", "--preset", "empty", "--width", "40", "--height", "9"])
    rows = [l for l in lines if l.startswith("|")]
    assert code == 0 and len(rows) == 9 and all(len(r) == 42 for r in rows)
    code, lines, _ = execute(["evolve", "1,2", "--preset", "doubleWell", "--frames", "2", "--json"])
    frames = json.loads("\n".join(lines))["frames"]
    assert frames[0]["left"] > 0.99 and frames[1]["left"] < 0.01
    assert execute(["bands"])[0] == 1
    assert execute(["-V"])[1] == execute(["version"])[1]


# ───────────── v0.0.5: ramps, delta spikes, scattering, packets ─────────────

def test_barrier_transmission_matches_formula():
    from qwell import transmission

    p = make_problem(0, 20, [{"v": 1.5, "x0": 9, "xs": 11}])
    exact = 1 / (1 + 2.25 * math.sinh(2) ** 2 / 2)
    r = transmission(p, 1)
    assert abs(r["T"] - exact) / exact < 2e-5
    assert abs(r["T"] + r["R"] - 1) < 1e-10


def test_delta_well_ground_state():
    from qwell import eigenvalue

    p = make_problem(0, 20, [], deltas=[{"s": 1, "x": 10}])
    assert abs(eigenvalue(p, 1, 1e-12) - 0.04097733443914405) / 0.0409773344 < 1e-4


def test_ramp_is_linear():
    from qwell.solver import Block, potential_at

    assert abs(potential_at(5, [Block(0, 0, 20, 2)], 0, 0) - 0.5) < 1e-12


def test_packet_coefficients_are_normalised():
    from qwell import packet_coefficients

    p = make_problem(0, 20, [])
    states, c_re, c_im, captured = packet_coefficients(p, 10, 1, 1, 30, 1e-9)
    assert abs(sum(a * a + b * b for a, b in zip(c_re, c_im)) - 1) < 1e-12
    assert captured > 0.999
