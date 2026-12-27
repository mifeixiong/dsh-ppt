import { existsSync } from 'node:fs'
import { describe, expect, it, vi } from 'vitest'
import { createTextMetrics, estimateMeasurement, estimateTextWidth, loadSystemTextMetrics } from '../../src/text-metrics.ts'
import type { DiscoveredFont } from '../../src/fonts.ts'

/**
 * The SVG lane has no browser to ask how wide a string is, so measurement is a
 * correctness surface: a wrong advance width moves every anchored label. These
 * tests pin the estimate fallback exactly and the real-font path structurally
 * (a font file is machine-specific, so its numbers cannot be asserted).
 */

/**
 * Synthetic faces served through fontkit's `open` for `fake://` paths, so the
 * collection and mixed-unitsPerEm paths can be asserted with exact numbers.
 * Every real path still reaches the actual fontkit implementation.
 */
vi.mock('fontkit', async (importOriginal) => {
  const actual = await importOriginal<typeof import('fontkit')>()
  interface FaceSpec {
    familyName: string
    subfamilyName: string
    postscriptName: string
    unitsPerEm: number
    ascent: number
    descent: number
    advancePerChar: number
  }
  const collections: Record<string, FaceSpec[]> = {
    'fake://collection.ttc': [
      { familyName: 'Fake Sans', subfamilyName: 'Regular', postscriptName: 'FakeSans-Regular', unitsPerEm: 1000, ascent: 800, descent: -200, advancePerChar: 500 },
      { familyName: 'Fake Sans', subfamilyName: 'Bold', postscriptName: 'FakeSans-Bold', unitsPerEm: 2000, ascent: 1500, descent: -500, advancePerChar: 1200 },
      { familyName: 'Fake Display', subfamilyName: 'Regular', postscriptName: 'FakeDisplay-Regular', unitsPerEm: 1000, ascent: 750, descent: -250, advancePerChar: 800 },
    ],
    'fake://latin.ttf': [
      { familyName: 'Fake Latin', subfamilyName: 'Regular', postscriptName: 'FakeLatin', unitsPerEm: 1000, ascent: 800, descent: -200, advancePerChar: 600 },
    ],
    'fake://cjk.ttc': [
      { familyName: 'Fake Fallback', subfamilyName: 'Regular', postscriptName: 'FakeFallback', unitsPerEm: 256, ascent: 200, descent: -56, advancePerChar: 256 },
    ],
  }
  const openFake = (path: string): unknown => {
    const specs = collections[path]
    if (specs === undefined) throw new Error(`unknown fake font ${path}`)
    const faces = specs.map(spec => ({
      ...spec,
      layout(text: string) {
        return { advanceWidth: [...text].length * spec.advancePerChar }
      },
    }))
    return faces.length > 1 ? { fonts: faces, ...faces[0] } : faces[0]
  }
  return {
    ...actual,
    open: async (path: string, postscriptName?: string) => {
      if (typeof path === 'string' && path.startsWith('fake://')) return openFake(path)
      return actual.open(path, postscriptName)
    },
  }
})

function discovered(overrides: Partial<DiscoveredFont> & Pick<DiscoveredFont, 'name' | 'file'>): DiscoveredFont {
  const codePoints = new Set<number>()
  for (let code = 0x20; code <= 0x7e; code += 1) codePoints.add(code)
  return {
    sha256: '0'.repeat(64),
    familyName: overrides.name,
    postscriptName: null,
    weight: 'Regular',
    glyphCount: codePoints.size,
    supportsLatin: true,
    supportsCjk: false,
    codePoints,
    ...overrides,
  }
}

function latinFontFile(): string | undefined {
  const candidates = [
    'C:/Windows/Fonts/arial.ttf',
    '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
    '/System/Library/Fonts/Supplemental/Arial.ttf',
  ]
  return candidates.find(candidate => existsSync(candidate))
}

function syntheticFont(): DiscoveredFont | undefined {
  const file = latinFontFile()
  if (file === undefined) return undefined
  const codePoints = new Set<number>()
  for (let code = 0x20; code <= 0x7e; code += 1) codePoints.add(code)
  return {
    name: 'Arial',
    file,
    sha256: '0'.repeat(64),
    familyName: 'Arial',
    postscriptName: 'ArialMT',
    weight: 'Regular',
    glyphCount: codePoints.size,
    supportsLatin: true,
    supportsCjk: false,
    codePoints,
  }
}

describe('text metrics', () => {
  it('estimates CJK at a full em and Latin below it', () => {
    expect(estimateTextWidth('中', 100)).toBeCloseTo(100, 5)
    expect(estimateTextWidth('ii', 100)).toBeLessThan(estimateTextWidth('mm', 100))
    expect(estimateTextWidth('ab', 100)).toBeCloseTo(estimateTextWidth('ab', 50) * 2, 5)
  })

  it('falls back to the estimate when the family is unknown', () => {
    const metrics = createTextMetrics([])
    expect(metrics.hasFamily('Arial')).toBe(false)
    const measured = estimateMeasurement('Hello', 32)
    expect(measured.measured).toBe(false)
    expect(measured.ascent + measured.descent).toBeCloseTo(32, 5)
  })

  it('measures a real face when one is available', async () => {
    const font = syntheticFont()
    if (font === undefined) return
    const metrics = createTextMetrics([font])
    expect(metrics.hasFamily('arial')).toBe(true)
    await metrics.preload(['Arial'])
    const wide = await metrics.measure({ family: 'Arial', weight: 400, italic: false, sizePx: 100, text: 'Hello' })
    const narrow = await metrics.measure({ family: 'Arial', weight: 400, italic: false, sizePx: 100, text: 'Hi' })
    expect(wide.measured).toBe(true)
    expect(wide.width).toBeGreaterThan(narrow.width)
    // 100 px type: five Latin letters land far below one em each.
    expect(wide.width).toBeGreaterThan(150)
    expect(wide.width).toBeLessThan(400)
    expect(wide.ascent).toBeGreaterThan(50)
    expect(wide.descent).toBeGreaterThan(0)
  })

  it('scales linearly with the requested size', async () => {
    const font = syntheticFont()
    if (font === undefined) return
    const metrics = createTextMetrics([font])
    const small = await metrics.measure({ family: 'Arial', weight: 400, italic: false, sizePx: 20, text: 'Deck' })
    const large = await metrics.measure({ family: 'Arial', weight: 400, italic: false, sizePx: 40, text: 'Deck' })
    expect(large.width).toBeCloseTo(small.width * 2, 0)
  })

  it('selects the TTC face described by the discovered font instead of fonts[0]', async () => {
    const regular = discovered({ name: 'Fake Sans', file: 'fake://collection.ttc', familyName: 'Fake Sans', postscriptName: 'FakeSans-Regular', weight: 'Regular' })
    const bold = discovered({ name: 'Fake Sans', file: 'fake://collection.ttc', familyName: 'Fake Sans', postscriptName: 'FakeSans-Bold', weight: 'Bold' })
    const display = discovered({ name: 'Fake Display', file: 'fake://collection.ttc', familyName: 'Fake Display', postscriptName: 'FakeDisplay-Regular', weight: 'Regular' })
    const metrics = createTextMetrics([regular, bold, display])

    // Regular face: 500/1000 em per char. Bold face: 1200/2000 = 0.6 em per char.
    const regularMeasure = await metrics.measure({ family: 'Fake Sans', weight: 400, italic: false, sizePx: 100, text: 'abc' })
    const boldMeasure = await metrics.measure({ family: 'Fake Sans', weight: 700, italic: false, sizePx: 100, text: 'abc' })
    expect(regularMeasure.width).toBeCloseTo(150, 5)
    expect(boldMeasure.width).toBeCloseTo(180, 5)
    // The bold face's ascent/descent are converted with its own unitsPerEm (2000).
    expect(boldMeasure.ascent).toBeCloseTo(75, 5)
    expect(boldMeasure.descent).toBeCloseTo(25, 5)
    // Third face: 800/1000 em per char, reached by postscriptName.
    const displayMeasure = await metrics.measure({ family: 'Fake Display', weight: 400, italic: false, sizePx: 100, text: 'abc' })
    expect(displayMeasure.width).toBeCloseTo(240, 5)

    // Without a postscript name the family + subfamily pair still selects the face.
    const byName = discovered({ name: 'Fake Display Two', file: 'fake://collection.ttc', familyName: 'Fake Display', postscriptName: null, weight: 'Regular' })
    const byNameMetrics = createTextMetrics([byName])
    const byNameMeasure = await byNameMetrics.measure({ family: 'Fake Display Two', weight: 400, italic: false, sizePx: 100, text: 'abc' })
    expect(byNameMeasure.width).toBeCloseTo(240, 5)
  })

  it('converts every run with the unitsPerEm of the face that measured it', async () => {
    const latin = discovered({
      name: 'Fake Latin', file: 'fake://latin.ttf', familyName: 'Fake Latin', postscriptName: 'FakeLatin', weight: 'Regular',
      codePoints: new Set(Array.from({ length: 0x7f - 0x20 }, (_unused, index) => 0x20 + index)),
    })
    const fallback = discovered({
      name: 'Fake Fallback', file: 'fake://cjk.ttc', familyName: 'Fake Fallback', postscriptName: 'FakeFallback', weight: 'Regular',
      supportsCjk: true, codePoints: new Set(['中'.codePointAt(0)!]),
    })
    const metrics = createTextMetrics([latin, fallback])
    const latinOnly = await metrics.measure({ family: 'Fake Latin', weight: 400, italic: false, sizePx: 100, text: 'A' })
    const cjkOnly = await metrics.measure({ family: 'Fake Fallback', weight: 400, italic: false, sizePx: 100, text: '中' })
    const mixed = await metrics.measure({ family: 'Fake Latin', weight: 400, italic: false, sizePx: 100, text: 'A中' })

    expect(latinOnly.width).toBeCloseTo(60, 5)
    expect(cjkOnly.width).toBeCloseTo(100, 5)
    // 600/1000 em for 'A' plus 256/256 em for '中': each run uses its own face.
    expect(mixed.width).toBeCloseTo(160, 5)
    expect(mixed.width).toBeCloseTo(latinOnly.width + cjkOnly.width, 5)
    // Descent comes from the fallback face at 56/256 em, not 56/1000 em.
    expect(mixed.ascent).toBeCloseTo(80, 5)
    expect(mixed.descent).toBeCloseTo(21.875, 5)
  })

  it('exposes the process-wide system provider', async () => {
    const metrics = await loadSystemTextMetrics()
    expect(typeof metrics.measure).toBe('function')
  })
})
