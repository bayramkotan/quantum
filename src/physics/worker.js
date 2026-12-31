import { runJob } from './jobs.js'

self.onmessage = (e) => {
  const { id, job } = e.data
  try {
    const { result, transfer } = runJob(job)
    self.postMessage({ id, result }, transfer)
  } catch (err) {
    self.postMessage({ id, error: String(err && err.message ? err.message : err) })
  }
}
