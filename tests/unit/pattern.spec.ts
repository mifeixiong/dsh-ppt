import { describe, expect, it } from 'vitest'
import {
  findPattern, normalizePatternValues, PATTERN_GENERATORS, patternCatalogue, patternDefaults,
  type PatternRequest,
} from '../../src/pattern.ts'

function render(id: string, overrides: Record<string, number | string> = {}, seed = 3, width = 1280, height = 720): string {
  const generator = findPattern(id)
  if (generator === undefined) throw new Error('missing generator ' + id)
  const values = normalizePatternValues(generator, overrides)
  return generator.render({ width, height, color: '#123456', values, seed })
}

describe('generative pattern library', () => {
  it('exposes a unique, documented generator per pattern', () => {
    const ids = PATTERN_GENERATORS.map(generator => generator.id)
    expect(new Set(ids).size).toBe(ids.length)
    expect(ids.length).toBeGreaterThanOrEqual(20)
    for (const entry of patternCatalogue()) {
      expect(entry.name.length).toBeGreaterThan(0)
      expect(entry.description.length).toBeGreaterThan(20)
      expect(entry.params.length).toBeGreaterThan(0)
      for (const spec of entry.params) {
        expect(['number', 'choice']).toContain(spec.kind)
        if (spec.kind === 'choice') expect(spec.choices?.length).toBeGreaterThan(1)
      }
    }
  })

  it('renders well-formed SVG for every default parameter set', () => {
    for (const generator of PATTERN_GENERATORS) {
      for (const [width, height] of [[1280, 720], [720, 720], [400, 240]]) {
        const markup = render(generator.id, {}, 5, width, height)
        expect(markup.startsWith('<svg xmlns="http://www.w3.org/2000/svg"')).toBe(true)
        expect(markup.endsWith('</svg>')).toBe(true)
        expect(markup).toContain('width="' + width + '"')
        expect(markup).toContain('viewBox="0 0 ' + width + ' ' + height + '"')
        expect(markup).not.toMatch(/NaN|undefined|Infinity/u)
        expect(markup).not.toMatch(/(?:src|href)="https?:/u)
        expect(markup.length).toBeGreaterThan(60)
      }
    }
  })

  it('is deterministic per seed and varies when the seed changes', () => {
    for (const generator of PATTERN_GENERATORS) {
      expect(render(generator.id, {}, 9)).toBe(render(generator.id, {}, 9))
    }
    for (const id of ['spectrum', 'code', 'contour']) {
      expect(render(id, {}, 9)).not.toBe(render(id, {}, 10))
    }
    expect(render('ticks', { jitter: 20 }, 9)).not.toBe(render('ticks', { jitter: 20 }, 10))
  })

  it('honours explicit parameters and clamps out-of-range numbers', () => {
    const sparse = render('concentric', { count: 3 })
    const dense = render('concentric', { count: 40 })
    expect((sparse.match(/<path /gu) ?? []).length).toBe(3)
    expect((dense.match(/<path /gu) ?? []).length).toBe(40)
    const clamped = normalizePatternValues(findPattern('concentric')!, { count: 100000 })
    expect(clamped.count).toBe(120)
    const choice = normalizePatternValues(findPattern('halftone')!, { shape: 'hexagon', layout: 'nope' })
    expect(choice.shape).toBe('hexagon')
    expect(choice.layout).toBe('grid')
  })

  it('keeps the halftone ramp dense at the gradient origin and sparse at its end', () => {
    const markup = render('halftone', { max_dot: 8, min_dot: 0.5, spacing: 20 })
    const radii = [...markup.matchAll(/<circle[^>]*r="([0-9.]+)"/gu)].map(match => Number(match[1]))
    expect(radii.length).toBeGreaterThan(100)
    const largest = Math.max(...radii)
    const smallest = Math.min(...radii)
    expect(largest).toBeGreaterThan(smallest * 3)
  })

  it('fills the noise polygon grid monotonically with the requested ratio', () => {
    const count = (id: string): number => (render(id).match(/<polygon /gu) ?? []).length
    expect(count('polygonGrid')).toBeGreaterThan(50)
    expect(count('polygonGrid')).toBe(count('polygonGrid'))
    const sparse = render('polygonGrid', { fill_ratio: 0.1 })
    const dense = render('polygonGrid', { fill_ratio: 0.9 })
    expect((dense.match(/<polygon /gu) ?? []).length).toBeGreaterThan((sparse.match(/<polygon /gu) ?? []).length)
  })

  it('encodes a code39 payload into wide and narrow bars', () => {
    const markup = render('barcode', { mode: 'code39', height: 120 })
    expect((markup.match(/<rect /gu) ?? []).length).toBeGreaterThan(30)
    const ruler = render('barcode', { mode: 'ruler' })
    expect((ruler.match(/<line /gu) ?? []).length).toBeGreaterThan(10)
    expect(render('barcode', { mode: 'spectrum' })).not.toBe(ruler)
  })

  it('projects the prism terrain as a bounded isometric plate', () => {
    const markup = render('polygonMap', { cell: 40 })
    expect((markup.match(/<polygon /gu) ?? []).length).toBeGreaterThan(200)
    expect((markup.match(/<polygon /gu) ?? []).length).toBeLessThan(4000)
    expect(markup).toContain('fill-opacity')
  })

  function terrainFaces(markup: string): number[][][] {
    return [...markup.matchAll(/<polygon points="([^"]+)"/gu)].map(match =>
      match[1]!.split(' ').map(point => point.split(',').map(Number)))
  }

  it.each([['hex', 6], ['quad', 4]] as const)('tiles flat %s tops without overlaps or gaps at gap=0', (lattice, sides) => {
    const countSharedEdges = (gap: number): number => {
      const faces = terrainFaces(render('polygonMap', { lattice, elevation: 0, gap }))
      expect(faces.length).toBeGreaterThan(100)
      const edges = new Map<string, number>()
      for (const face of faces) {
        expect(face).toHaveLength(sides)
        for (const [i, from] of face.entries()) {
          const to = face[(i + 1) % sides]!
          const edge = [from.join(','), to.join(',')].sort().join('|')
          edges.set(edge, (edges.get(edge) ?? 0) + 1)
        }
      }
      expect(Math.max(...edges.values())).toBeLessThanOrEqual(2)
      return [...edges.values()].filter(count => count === 2).length
    }
    expect(countSharedEdges(0)).toBeGreaterThan(100)
    expect(countSharedEdges(0.2)).toBe(0)
  })

  it('projects quad tops with slanted isometric axes', () => {
    const [top] = terrainFaces(render('polygonMap', { lattice: 'quad', elevation: 0 }))
    const slopes = top!.map(([x, y], i) => {
      const [nx, ny] = top![(i + 1) % top!.length]!
      return (ny! - y!) / (nx! - x!)
    })
    for (const slope of slopes) expect(Math.abs(slope)).toBeCloseTo(1 / Math.sqrt(3), 2)
    expect(slopes.some(slope => slope > 0)).toBe(true)
    expect(slopes.some(slope => slope < 0)).toBe(true)
  })

  it('draws hex relief with independent quads, multiple tones and a repeatable seed', () => {
    const options = { seed: 41, side_opacity: 0.6 }
    const svg = render('polygonMap', options)
    const faces = terrainFaces(svg)
    const walls = faces.filter(face => face.length === 4)
    expect(faces.every(face => face.length === 4 || face.length === 6)).toBe(true)
    expect(walls.length).toBeGreaterThan(100)
    for (const [a, b, c, d] of walls) {
      expect(a![0]).toBe(d![0])
      expect(b![0]).toBe(c![0])
      expect(d![1]!).toBeGreaterThan(a![1]!)
      expect(c![1]!).toBeGreaterThan(b![1]!)
    }
    expect(new Set([...svg.matchAll(/ fill="([^"]+)"/gu)].map(match => match[1])).size).toBeGreaterThan(6)
    expect(svg).toContain('fill-opacity="0.6"')
    expect(render('polygonMap', options)).toBe(svg)
    expect(render('polygonMap', { ...options, seed: 47 })).not.toBe(svg)
  })

  it.each([['#268a', 'aa'], ['#226688b3', 'b3']])('preserves the alpha of %s across terrain tones', (color, alpha) => {
    const generator = findPattern('polygonMap')!
    const values = normalizePatternValues(generator, {})
    const svg = generator.render({ width: 1280, height: 720, color, values, seed: 3 })
    const fills = new Set([...svg.matchAll(/ fill="([^"]+)"/gu)].map(match => match[1]!))
    expect(fills.size).toBeGreaterThan(6)
    for (const fill of fills) expect(fill).toMatch(new RegExp('^#[0-9a-f]{6}' + alpha + '$'))
  })

  it.each([[1280, 720], [360, 640], [400, 400], [4096, 64]])('fits and centers the relief within %ix%i', (width, height) => {
    const faces = terrainFaces(render('polygonMap', { cell: 6, elevation: 600 }, 3, width, height))
    expect(faces.length).toBeGreaterThan(50)
    expect(faces.length).toBeLessThanOrEqual(3600)
    const points = faces.flat()
    for (const [axis, length] of [width, height].entries()) {
      const lo = Math.min(...points.map(point => point[axis]!))
      const hi = Math.max(...points.map(point => point[axis]!))
      expect(lo).toBeGreaterThanOrEqual(length * 0.025)
      expect(hi).toBeLessThanOrEqual(length * 0.975)
      expect(Math.abs((lo + hi) / 2 - length / 2)).toBeLessThan(0.02)
    }
  })

  it('draws a closed globe rim plus clipped parallels', () => {
    const markup = render('sphere', { meridians: 4, parallels: 4 })
    expect(markup).toContain('<ellipse')
    expect(markup).toContain('clipPath')
    expect(markup).toContain('clip-path="url(#globe-clip)"')
  })

  it('exposes a request type that keeps colours out of the parameter map', () => {
    const generator = findPattern('grid')!
    const request: PatternRequest = {
      width: 640, height: 480, color: '#abcdef', values: patternDefaults(generator), seed: 1,
    }
    expect(generator.render(request)).toContain('#abcdef')
  })
})
