/**
 * Heavy computations the web app hands to a Web Worker (see worker.js). The same
 * function runs on the main thread when workers are not available.
 */
import { eigenstate, makeProblem, packetCoefficients, scatterSweep, spectrum } from './solver.js'

const slim = (st) => ({ n: st.n, E: st.E, psi: st.psi, nodes: st.nodes, obs: st.obs })

/** Runs one job and returns { result, transfer } (transfer: buffers to move, not copy). */
export function runJob(job) {
  const p = makeProblem(job.problem)
  if (job.kind === 'spectrum') {
    const levels = spectrum(p, job.count, job.tol, job.mustInclude)
    let others = null
    if (job.withStates) others = levels.filter((l) => l.n !== job.skip).map((l) => slim(eigenstate(p, l.n, job.tol)))
    return { result: { levels, others }, transfer: others ? others.map((s) => s.psi.buffer) : [] }
  }
  if (job.kind === 'scatter') {
    return { result: { points: scatterSweep(p, job.from, job.to, job.count) }, transfer: [] }
  }
  if (job.kind === 'packet') {
    const r = packetCoefficients(p, job.x0, job.sigma, job.k0, job.count, job.tol)
    const states = r.states.map(slim)
    return { result: { states, cRe: r.cRe, cIm: r.cIm, captured: r.captured }, transfer: states.map((s) => s.psi.buffer) }
  }
  throw new Error(`unknown job ${job.kind}`)
}
