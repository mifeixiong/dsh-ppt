import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import PptxGenJS from 'pptxgenjs'
import { beforeAll, describe, expect, it } from 'vitest'
import { applyElementEdits } from '../../src/element-edit.ts'
import { PptError } from '../../src/errors.ts'

const SLIDE_ONE = 'ppt/slides/slide1.xml'
const SLIDE_TWO = 'ppt/slides/slide2.xml'

let deck: Uint8Array

async function makeDeck(): Promise<Uint8Array> {
  const pptx = new PptxGenJS()
  pptx.layout = 'LAYOUT_WIDE'
  const slide = pptx.addSlide()
  slide.addText([
    { text: 'Hello ', options: { bold: true, color: '112233', fontSize: 24 } },
    { text: 'World', options: { italic: true, color: '445566', fontSize: 20, transparency: 50 } },
  ], { x: 1, y: 1, w: 4, h: 1, objectName: 'title', color: '112233', fontFace: 'Arial' })
  slide.addText('Alpha\nBeta', { x: 1, y: 3, w: 4, h: 1, objectName: 'multi' })
  slide.addShape(pptx.ShapeType.rect, {
    x: 1, y: 4.5, w: 2, h: 0.8, objectName: 'box', rotate: 15,
    fill: { color: 'AABBCC' }, line: { color: '102030', width: 1 },
  } as never)
  slide.addShape(pptx.ShapeType.rect, {
    x: 4, y: 4.5, w: 2, h: 0.8, objectName: 'plain', fill: { type: 'none' }, line: { type: 'none' },
  } as never)
  const second = pptx.addSlide()
  second.addText('Second page', { x: 1, y: 1, w: 4, h: 1, objectName: 'second' })
  const written = await pptx.write({ outputType: 'uint8array' })
  if (!(written instanceof Uint8Array)) throw new Error('pptxgenjs did not return bytes')
  return written
}

function slideOf(bytes: Uint8Array, page: number): string {
  return strFromU8(unzipSync(bytes)[`ppt/slides/slide${page}.xml`]!)
}

/** Slice the `<p:sp>` carrying `name` from a slide; test decks have flat shapes only. */
function shapeXml(slideXml: string, name: string): string {
  const marker = `name="${name}"`
  const markerIndex = slideXml.indexOf(marker)
  if (markerIndex < 0) throw new Error(`no shape named ${name}`)
  const start = slideXml.lastIndexOf('<p:sp>', markerIndex)
  const close = slideXml.indexOf('</p:sp>', markerIndex)
  if (start < 0 || close < 0) throw new Error(`shape ${name} is not a complete p:sp`)
  return slideXml.slice(start, close + '</p:sp>'.length)
}

function codeOf(run: () => unknown): string | undefined {
  try {
    run()
  } catch (error) {
    return error instanceof PptError ? error.code : undefined
  }
  return undefined
}

describe('applyElementEdits', () => {
  beforeAll(async () => {
    deck = await makeDeck()
  })

  it('replaces text with the first run format, splits paragraphs, escapes XML, and leaves other shapes alone', () => {
    const before = unzipSync(deck)
    const beforeSlide = strFromU8(before[SLIDE_ONE]!)
    const otherShape = shapeXml(beforeSlide, 'multi')
    const result = applyElementEdits(deck, [{ page: 1, id: 'title', text: 'New <title> & more\nSecond line' }])

    expect(result.updated_pages).toEqual([1])
    expect(result.edits_applied).toBe(1)
    expect(result.changes).toEqual([{ page: 1, id: 'title', fields: ['text'] }])
    expect(result.warnings).toEqual([])

    const after = unzipSync(result.bytes)
    const afterSlide = strFromU8(after[SLIDE_ONE]!)
    const title = shapeXml(afterSlide, 'title')
    expect(title).toContain('<a:t>New &lt;title&gt; &amp; more</a:t>')
    expect(title).toContain('<a:t>Second line</a:t>')
    expect(title.match(/<a:p>/gu)).toHaveLength(2)
    // The first run's bold, size and colour format both new paragraphs.
    expect(title).toContain('b="1"')
    expect(title).toContain('sz="2400"')
    expect(title).toContain('val="112233"')
    expect(title).not.toContain('i="1"')
    expect(title).not.toContain('445566')
    expect(shapeXml(afterSlide, 'multi')).toBe(otherShape)
    expect(after[SLIDE_TWO]).toEqual(before[SLIDE_TWO])
  })

  it('replaces text across runs and keeps each run format', () => {
    const result = applyElementEdits(deck, [{ page: 1, id: 'title', replace: { find: 'Hello World', with: 'Hi there' } }])
    expect(result.changes).toEqual([{ page: 1, id: 'title', fields: ['replace'] }])
    expect(result.warnings).toEqual([])
    const title = shapeXml(slideOf(result.bytes, 1), 'title')
    expect(title).toContain('<a:t>Hi there</a:t>')
    expect(title).toContain('<a:t></a:t>')
    expect(title).toContain('b="1"')
    expect(title).toContain('i="1"')
    expect(title).toContain('val="112233"')
    expect(title).toContain('val="445566"')
    expect(title).toContain('<a:alpha val="50000"/>')
  })

  it('replaces only the first match by default and every match with all', () => {
    const first = applyElementEdits(deck, [{ page: 1, id: 'title', replace: { find: 'l', with: 'L' } }])
    const firstTitle = shapeXml(slideOf(first.bytes, 1), 'title')
    expect(firstTitle).toMatch(/<a:t[^>]*>HeLlo <\/a:t>/u)
    expect(firstTitle).toContain('<a:t>World</a:t>')

    const all = applyElementEdits(deck, [{ page: 1, id: 'title', replace: { find: 'l', with: 'L', all: true } }])
    const allTitle = shapeXml(slideOf(all.bytes, 1), 'title')
    expect(allTitle).toMatch(/<a:t[^>]*>HeLLo <\/a:t>/u)
    expect(allTitle).toContain('<a:t>WorLd</a:t>')
  })

  it('warns and leaves the package untouched when replace finds nothing', () => {
    const result = applyElementEdits(deck, [{ page: 1, id: 'title', replace: { find: 'Not here', with: 'x' } }])
    expect(result.changes).toEqual([])
    expect(result.updated_pages).toEqual([])
    expect(result.edits_applied).toBe(0)
    expect(result.warnings).toHaveLength(1)
    expect(result.warnings[0]).toContain('was not found')
    expect(result.bytes).toBe(deck)
  })

  it('changes the shape fill without touching its line fill, geometry or rotation', () => {
    const result = applyElementEdits(deck, [{ page: 1, id: 'box', fill: '#ff0000' }])
    expect(result.changes).toEqual([{ page: 1, id: 'box', fields: ['fill'] }])
    const box = shapeXml(slideOf(result.bytes, 1), 'box')
    expect(box).toContain('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
    expect(box).not.toContain('AABBCC')
    expect(box).toContain('<a:ln w="12700"><a:solidFill><a:srgbClr val="102030"/></a:solidFill><a:prstDash val="solid"/></a:ln>')
    expect(box).toContain('<a:xfrm rot="900000">')
  })

  it('removes a fill with null or none and inserts a fill before a:ln', () => {
    const none = applyElementEdits(deck, [{ page: 1, id: 'box', fill: 'none' }])
    const box = shapeXml(slideOf(none.bytes, 1), 'box')
    expect(box).toContain('<a:noFill/><a:ln w="12700">')
    expect(box).not.toContain('AABBCC')
    expect(box).toContain('val="102030"')

    const nulled = applyElementEdits(deck, [{ page: 1, id: 'box', fill: null }])
    expect(shapeXml(slideOf(nulled.bytes, 1), 'box')).toBe(box)

    const plain = applyElementEdits(deck, [{ page: 1, id: 'plain', fill: '#00FF00' }])
    expect(shapeXml(slideOf(plain.bytes, 1), 'plain'))
      .toContain('<a:prstGeom prst="rect"><a:avLst></a:avLst></a:prstGeom><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill><a:ln></a:ln>')
  })

  it('recolours every run in the text body while preserving other run properties and alpha', () => {
    const result = applyElementEdits(deck, [{ page: 1, id: 'title', text_color: '#abcdef' }])
    expect(result.changes).toEqual([{ page: 1, id: 'title', fields: ['text_color'] }])
    const slide = slideOf(result.bytes, 1)
    const title = shapeXml(slide, 'title')
    expect(title).not.toContain('112233')
    expect(title).not.toContain('445566')
    expect(title).toContain('<a:srgbClr val="ABCDEF"/>')
    expect(title).toContain('<a:srgbClr val="ABCDEF"><a:alpha val="50000"/></a:srgbClr>')
    expect(title).toContain('b="1"')
    expect(title).toContain('i="1"')
    expect(title.match(/val="ABCDEF"/gu)).toHaveLength(3)
    expect(shapeXml(slide, 'multi')).toContain('val="000000"')
  })

  it('moves and resizes through a:xfrm at 9525 EMU per pixel and preserves rotation', () => {
    const result = applyElementEdits(deck, [{ page: 1, id: 'box', x: 120, y: 80, w: 640, h: 200 }])
    expect(result.changes).toEqual([{ page: 1, id: 'box', fields: ['x', 'y', 'w', 'h'] }])
    const box = shapeXml(slideOf(result.bytes, 1), 'box')
    expect(box).toContain('<a:xfrm rot="900000"><a:off x="1143000" y="762000"/><a:ext cx="6096000" cy="1905000"/></a:xfrm>')
  })

  it('reports only geometry fields whose value actually changed', () => {
    // box starts at x=96px, y=432px (914400 and 4114800 EMU).
    const result = applyElementEdits(deck, [{ page: 1, id: 'box', x: 120, y: 432 }])
    expect(result.changes).toEqual([{ page: 1, id: 'box', fields: ['x'] }])
    const unchanged = applyElementEdits(deck, [{ page: 1, id: 'box', x: 96, y: 432 }])
    expect(unchanged.changes).toEqual([])
    expect(unchanged.bytes).toBe(deck)
  })

  it('applies several fields of one edit and reports them together', () => {
    const result = applyElementEdits(deck, [{
      page: 1, id: 'title', text: 'Merged', text_color: '#123456', fill: '#654321', x: 10, y: 20,
    }])
    expect(result.changes).toEqual([{
      page: 1, id: 'title', fields: ['text', 'fill', 'text_color', 'x', 'y'],
    }])
  })

  it('rewrites only the page that changed and leaves every other zip part byte-identical', () => {
    const before = unzipSync(deck)
    const result = applyElementEdits(deck, [{ page: 2, id: 'second', text: 'Revised second page' }])
    expect(result.updated_pages).toEqual([2])
    const after = unzipSync(result.bytes)
    expect(after[SLIDE_ONE]).toEqual(before[SLIDE_ONE])
    expect(strFromU8(after[SLIDE_TWO]!)).toContain('Revised second page')
    for (const [name, bytes] of Object.entries(before)) {
      if (name === SLIDE_TWO) continue
      expect(after[name]).toEqual(bytes)
    }
  })

  it('preserves hand edits in other shapes and untouched attributes of the target', () => {
    const files = unzipSync(deck)
    let slide = strFromU8(files[SLIDE_ONE]!)
    slide = slide.replace('<a:t>Alpha</a:t>', '<a:t>Hand edited</a:t>')
    slide = slide.replace('<a:ln w="12700">', '<a:ln w="25400">')
    files[SLIDE_ONE] = strToU8(slide)
    const editedDeck = zipSync(files)

    const result = applyElementEdits(editedDeck, [
      { page: 1, id: 'title', text: 'Fresh title' },
      { page: 1, id: 'box', fill: '#00ff00' },
    ])
    expect(result.updated_pages).toEqual([1])
    expect(result.changes).toEqual([
      { page: 1, id: 'title', fields: ['text'] },
      { page: 1, id: 'box', fields: ['fill'] },
    ])
    const afterSlide = strFromU8(unzipSync(result.bytes)[SLIDE_ONE]!)
    expect(shapeXml(afterSlide, 'multi')).toContain('Hand edited')
    const box = shapeXml(afterSlide, 'box')
    expect(box).toContain('<a:ln w="25400"><a:solidFill><a:srgbClr val="102030"/></a:solidFill>')
    expect(box).toContain('<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>')
    expect(box).toContain('rot="900000"')
  })

  it('matches only top-level shapes and leaves group children unreachable', () => {
    const files = unzipSync(deck)
    let slide = strFromU8(files[SLIDE_ONE]!)
    const body = shapeXml(slide, 'multi')
    const grouped = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="99" name="group"/></p:nvGrpSpPr><p:grpSpPr/>${body}</p:grpSp>`
    slide = slide.replace(body, grouped)
    files[SLIDE_ONE] = strToU8(slide)
    const groupedDeck = zipSync(files)

    // A group child's a:xfrm is in chOff/chExt space, so it must never match.
    expect(codeOf(() => applyElementEdits(groupedDeck, [{ page: 1, id: 'multi', text: 'x' }])))
      .toBe('PPT_UPDATE_ELEMENT_NOT_FOUND')
    expect(codeOf(() => applyElementEdits(groupedDeck, [{ page: 1, id: 'multi', x: 10 }])))
      .toBe('PPT_UPDATE_ELEMENT_NOT_FOUND')

    const result = applyElementEdits(groupedDeck, [{ page: 1, id: 'title', text: 'Top-level only' }])
    expect(result.changes).toEqual([{ page: 1, id: 'title', fields: ['text'] }])
    const afterSlide = slideOf(result.bytes, 1)
    expect(shapeXml(afterSlide, 'title')).toContain('<a:t>Top-level only</a:t>')
    expect(shapeXml(afterSlide, 'multi')).toBe(body)
  })

  it('keeps existing alpha when text_color replaces a scheme colour', () => {
    const files = unzipSync(deck)
    let slide = strFromU8(files[SLIDE_ONE]!)
    slide = slide.replace(
      '<a:solidFill><a:srgbClr val="112233"/></a:solidFill>',
      '<a:solidFill><a:schemeClr val="accent1"><a:alpha val="40000"/></a:schemeClr></a:solidFill>',
    )
    files[SLIDE_ONE] = strToU8(slide)

    const result = applyElementEdits(zipSync(files), [{ page: 1, id: 'title', text_color: '#abcdef' }])
    expect(result.changes).toEqual([{ page: 1, id: 'title', fields: ['text_color'] }])
    const title = shapeXml(slideOf(result.bytes, 1), 'title')
    expect(title).not.toContain('schemeClr')
    expect(title).toContain('<a:srgbClr val="ABCDEF"><a:alpha val="40000"/></a:srgbClr>')
    // The other run's own srgb alpha is still preserved.
    expect(title).toContain('<a:srgbClr val="ABCDEF"><a:alpha val="50000"/></a:srgbClr>')
  })

  it('throws PPT_UPDATE_ELEMENT_NOT_FOUND when the named shape is missing', () => {
    expect(codeOf(() => applyElementEdits(deck, [{ page: 1, id: 'missing', text: 'x' }])))
      .toBe('PPT_UPDATE_ELEMENT_NOT_FOUND')
    expect(codeOf(() => applyElementEdits(deck, [{ page: 2, id: 'title', text: 'x' }])))
      .toBe('PPT_UPDATE_ELEMENT_NOT_FOUND')
  })

  it('rejects invalid input before touching anything', () => {
    expect(codeOf(() => applyElementEdits(deck, [{ page: 0, id: 'title', text: 'x' }])))
      .toBe('PPT_UPDATE_INPUT_INVALID')
    expect(codeOf(() => applyElementEdits(deck, [{ page: 9, id: 'title', text: 'x' }])))
      .toBe('PPT_UPDATE_INPUT_INVALID')
    expect(codeOf(() => applyElementEdits(deck, [{ page: 1, id: 'box', fill: 'red' }])))
      .toBe('PPT_UPDATE_INPUT_INVALID')
    expect(codeOf(() => applyElementEdits(deck, [{ page: 1, id: 'box', text_color: '#12345' }])))
      .toBe('PPT_UPDATE_INPUT_INVALID')
    expect(codeOf(() => applyElementEdits(deck, [{ page: 1, id: 'box', w: -1 }])))
      .toBe('PPT_UPDATE_INPUT_INVALID')
    expect(codeOf(() => applyElementEdits(deck, [{ page: 1, id: 'box', replace: { find: '', with: 'x' } }])))
      .toBe('PPT_UPDATE_INPUT_INVALID')
  })
})
