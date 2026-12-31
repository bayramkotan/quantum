"""qwell — the one-dimensional Schrödinger equation in an infinite well.

>>> from qwell import make_problem, search_from
>>> p = make_problem(0, 20, blocks=[{"v": 5, "x0": 5, "xs": 8}])
>>> s = search_from(p, 4, "increase")
>>> s.n, round(s.E, 6)  # doctest: +SKIP
"""

__version__ = "0.0.5"

from .solver import (  # noqa: E402,F401
    EXTRA_STEPS,
    GRID_STEPS,
    PRECISION,
    Block,
    Delta,
    Problem,
    State,
    analytic_level,
    count_below,
    eigenstate,
    eigenvalue,
    fixed_energy,
    is_empty_well,
    make_problem,
    max_resolvable_level,
    normalise,
    observables,
    packet_coefficients,
    scatter_sweep,
    search_from,
    shoot,
    spectrum,
    transmission,
)
from .presets import DEFAULT_CONFIG, PRESETS  # noqa: E402,F401
from .config import sanitise_config  # noqa: E402,F401


def problem_from_config(config: dict) -> Problem:
    """Solver problem from a web-app style config dict."""
    c = sanitise_config(config)
    return make_problem(c["Lo"], c["Ls"], c["blocks"], c["massExponent"], c["periodic"], c["deltas"])
