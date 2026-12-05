/**
 * Deterministic value-noise toolbox shared by the generative artwork: contours,
 * the noise-driven polygon grid and the isometric prism terrain all sample the
 * same field so a deck that mixes them reads as one landscape.
 *
 * Everything here is pure and seeded: the same seed and scale always produce the
 * same field, which is what lets a regenerated deck keep its artwork byte for
 * byte.
 */

export function clamp01(value: number): number {
  return value < 0 ? 0 : value > 1 ? 1 : value
}

/** Deterministic 32-bit PRNG (mulberry32). */
export function prng(seed: number): () => number {
  let state = (seed >>> 0) || 0x9e3779b9
  return () => {
    state = (state + 0x6d2b79f5) >>> 0
    let t = state
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

function hash2(x: number, y: number, seed: number): number {
  const value = Math.sin(x * 127.1 + y * 311.7 + seed * 74.7) * 43758.5453123
  return value - Math.floor(value)
}

function smoothstep(value: number): number {
  return value * value * (3 - 2 * value)
}

/** Bilinearly interpolated value noise in [0, 1). */
export function valueNoise(x: number, y: number, seed: number): number {
  const x0 = Math.floor(x)
  const y0 = Math.floor(y)
  const fx = smoothstep(x - x0)
  const fy = smoothstep(y - y0)
  const top = hash2(x0, y0, seed) * (1 - fx) + hash2(x0 + 1, y0, seed) * fx
  const bottom = hash2(x0, y0 + 1, seed) * (1 - fx) + hash2(x0 + 1, y0 + 1, seed) * fx
  return top * (1 - fy) + bottom * fy
}

export interface FbmOptions {
  octaves?: number
  seed?: number
  gain?: number
  lacunarity?: number
}

/** Fractal Brownian motion built from value noise, normalised to [0, 1]. */
export function fbm2(x: number, y: number, options: FbmOptions = {}): number {
  const octaves = Math.max(1, Math.min(8, Math.round(options.octaves ?? 3)))
  const gain = options.gain ?? 0.5
  const lacunarity = options.lacunarity ?? 2
  const seed = options.seed ?? 1
  let amplitude = 0.5
  let frequency = 1
  let sum = 0
  let norm = 0
  for (let octave = 0; octave < octaves; octave += 1) {
    sum += amplitude * valueNoise(x * frequency, y * frequency, seed + octave * 13)
    norm += amplitude
    amplitude *= gain
    frequency *= lacunarity
  }
  return sum / norm
}

/** Ridged variant: sharp crests instead of rolling hills. */
export function ridge2(x: number, y: number, options: FbmOptions = {}): number {
  return 1 - Math.abs(fbm2(x, y, options) * 2 - 1)
}

/** Sample a rectangular field into a rows x columns matrix. */
export function noiseField(rows: number, columns: number, scale: number, options: FbmOptions = {}): number[][] {
  const field: number[][] = []
  for (let row = 0; row < rows; row += 1) {
    const line: number[] = []
    for (let column = 0; column < columns; column += 1) {
      line.push(fbm2(column / Math.max(1, columns) * scale, row / Math.max(1, rows) * scale, options))
    }
    field.push(line)
  }
  return field
}

/**
 * Pick a cutoff that fills approximately "ratio" of a field: the value is the
 * matching quantile, so "fill 40% of the cells" is a parameter instead of a
 * magic threshold that depends on the noise settings.
 */
export function quantileCutoff(field: number[][], ratio: number): number {
  const values = field.flat().sort((a, b) => a - b)
  if (values.length === 0) return 0.5
  const clamped = Math.max(0, Math.min(1, ratio))
  const index = Math.min(values.length - 1, Math.max(0, Math.round((1 - clamped) * (values.length - 1))))
  return values[index]!
}
