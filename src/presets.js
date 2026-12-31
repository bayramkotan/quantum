/** Default settings — the configuration Bayram settled on for the first screen. */
export const DEFAULT_CONFIG = {
  E: 4,
  Lo: 0,
  Ls: 20,
  massExponent: 0,
  variable: 'energy',
  direction: 'increase',
  precision: 2,
  drawMode: 'line',
  periodic: false,
  levelCount: 16,
  view: 'diagram',
  showPsi: true,
  showProb: true,
  showForbidden: true,
  showAll: false,
  blocks: [
    { v: 2, x0: 8, xs: 15 },
    { v: 5, x0: 5, xs: 8 },
  ],
  deltas: [],
}

const harmonicBlocks = () => {
  const out = []
  for (let x = 0; x < 20; x += 1) {
    const c = x + 0.5 - 10
    out.push({ v: +(0.03 * c * c).toFixed(4), x0: x, xs: x + 1 })
  }
  return out
}

export const PRESETS = {
  default: DEFAULT_CONFIG,
  empty: { ...DEFAULT_CONFIG, E: 0.1, blocks: [], levelCount: 10 },
  barrier: { ...DEFAULT_CONFIG, E: 1, blocks: [{ v: 1.5, x0: 9, xs: 11 }], levelCount: 14 },
  doubleWell: {
    ...DEFAULT_CONFIG,
    E: 0.2,
    blocks: [
      { v: 3, x0: 0, xs: 4 },
      { v: 3, x0: 9, xs: 11 },
      { v: 3, x0: 16, xs: 20 },
    ],
    levelCount: 10,
  },
  step: { ...DEFAULT_CONFIG, E: 1, blocks: [{ v: 1, x0: 10, xs: 20 }], levelCount: 14 },
  finiteWell: {
    ...DEFAULT_CONFIG,
    E: 0.3,
    blocks: [
      { v: 2, x0: 0, xs: 7 },
      { v: 2, x0: 13, xs: 20 },
    ],
    levelCount: 12,
  },
  harmonic: { ...DEFAULT_CONFIG, E: 0.5, blocks: harmonicBlocks(), levelCount: 12 },
  kronig: {
    ...DEFAULT_CONFIG,
    E: 0.3,
    periodic: true,
    blocks: [
      { v: 3, x0: 0, xs: 0.5 },
      { v: 0, x0: 0.5, xs: 2.5 },
    ],
    Ls: 20,
    levelCount: 24,
  },
  ramp: { ...DEFAULT_CONFIG, E: 0.5, blocks: [{ v: 0, x0: 0, xs: 20, v2: 2 }], levelCount: 12 },
  delta: { ...DEFAULT_CONFIG, E: 0.1, blocks: [], deltas: [{ s: 1, x: 10 }], levelCount: 12 },
}
