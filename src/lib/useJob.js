import { useEffect, useRef, useState } from 'react'
import { runJob } from '../physics/jobs.js'

let worker = null
let workerFailed = false
let nextId = 1
const waiting = new Map()

function getWorker() {
  if (worker || workerFailed) return worker
  try {
    worker = new Worker(new URL('../physics/worker.js', import.meta.url), { type: 'module' })
    worker.onmessage = (e) => {
      const cb = waiting.get(e.data.id)
      if (cb) {
        waiting.delete(e.data.id)
        cb(e.data)
      }
    }
    worker.onerror = () => {
      workerFailed = true
      worker = null
    }
  } catch {
    workerFailed = true
  }
  return worker
}

/**
 * Runs `job` off the main thread and returns { data, pending }. A new job replaces
 * the old one; a late answer for an old job is dropped. `job = null` means idle.
 * `key` is a string that changes exactly when the job changes.
 */
export function useJob(job, key) {
  const [state, setState] = useState({ data: null, key: null })
  const latest = useRef(null)
  useEffect(() => {
    latest.current = key
    if (!job) return undefined
    const w = getWorker()
    if (!w) {
      // no worker: compute here, after the browser has painted
      const t = setTimeout(() => {
        try {
          const { result } = runJob(job)
          if (latest.current === key) setState({ data: result, key })
        } catch {
          if (latest.current === key) setState({ data: null, key })
        }
      }, 0)
      return () => clearTimeout(t)
    }
    const id = nextId++
    waiting.set(id, (msg) => {
      if (latest.current !== key) return
      setState({ data: msg.error ? null : msg.result, key })
    })
    w.postMessage({ id, job })
    return () => waiting.delete(id)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key])
  return { data: state.data, pending: !!job && state.key !== key }
}
