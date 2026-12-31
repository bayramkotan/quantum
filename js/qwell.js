/**
 * qwell — Node entry point. The solver is the same file the web app uses, so the
 * browser, this package and the Python / Rust ports all compute the same numbers.
 */
import {
  GRID_STEPS,
  EXTRA_STEPS,
  PRECISION,
  analyticLevel,
  cleanBlocks,
  cleanDeltas,
  countBelow,
  eigenstate,
  eigenvalue,
  fixedEnergy,
  makeProblem,
  maxResolvableLevel,
  normalise,
  observables,
  packetCoefficients,
  periodOf,
  potentialAt,
  scatterSweep,
  searchFrom,
  shoot,
  spectrum,
  transmission,
} from '../src/physics/solver.js'
import { DEFAULT_CONFIG, PRESETS } from '../src/presets.js'
import { sanitiseConfig } from '../src/lib/io.js'

export {
  GRID_STEPS,
  EXTRA_STEPS,
  PRECISION,
  analyticLevel,
  cleanBlocks,
  cleanDeltas,
  countBelow,
  eigenstate,
  eigenvalue,
  fixedEnergy,
  makeProblem,
  maxResolvableLevel,
  normalise,
  observables,
  packetCoefficients,
  periodOf,
  potentialAt,
  scatterSweep,
  searchFrom,
  shoot,
  spectrum,
  transmission,
  DEFAULT_CONFIG,
  PRESETS,
  sanitiseConfig,
}

/** Builds the solver problem from a web-app style config object. */
export function problemFromConfig(config) {
  const c = sanitiseConfig(config)
  return makeProblem({ Lo: c.Lo, Ls: c.Ls, blocks: c.blocks, deltas: c.deltas, massExponent: c.massExponent, periodic: c.periodic })
}

/** Bisection tolerance for a precision setting (1, 2 or 3). */
export function toleranceFor(precision) {
  return (PRECISION[precision] || PRECISION[2]).tol
}

/** True when nothing raises the potential anywhere: the analytic levels then apply. */
export function isEmptyWell(problem) {
  return problem.blocks.every((b) => b.v === 0 && !b.v2) && !(problem.deltas && problem.deltas.length)
}
