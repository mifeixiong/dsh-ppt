/**
 * In-place element edits for an existing PPTX package.
 *
 * Why this exists: a design review often ends with a handful of literal
 * corrections ("change this headline", "make that box blue"). Rebuilding the
 * deck for those would throw away every hand edit made in PowerPoint and
 * rewrite pages nobody touched. This module locates named top-level `<p:sp>`
 * shapes (direct children of `p:spTree`) by `p:cNvPr/@name` (the authored
 * `data-ppt-id`) and edits only the relevant attributes inside that shape's
 * XML. Shapes nested in `p:grpSp` are not targeted: their `a:xfrm` lives in the
 * group's `chOff`/`chExt` space, not the 1280x720 slide canvas. Every other
 * byte in the package — every
 * other shape, every other slide, every media part — stays exactly as it was;
 * only slide parts whose XML actually changed are re-encoded.
 *
 * The text helpers work on the OOXML structure rather than a flat string:
 * `text` keeps the first paragraph's `a:pPr` and first run's `a:rPr` while
 * splitting on `\n`; `replace` walks runs as a single logical string so a
 * phrase split across runs can still be matched without flattening the runs'
 * individual formatting.
 */
import { strFromU8, strToU8 } from 'fflate'
import { PptError } from './errors.ts'
import { readEntryBytes, readZipDirectory, rewriteZip } from './zip.ts'

export interface ElementEditReplace {
  /** Literal text to find, matched across run boundaries inside one paragraph. */
  find: string
  /** Literal replacement; it inherits the formatting of the run where the match starts. */
  with: string
  /** Replace every occurrence when true; only the first occurrence otherwise. */
  all?: boolean
}

export interface ElementEdit {
  /** 1-based slide number. */
  page: number
  /** Shape name (`p:cNvPr/@name`), which is the authored `data-ppt-id`. */
  id: string
  /** Replace the whole text, keeping the first paragraph/run formatting; `\n` splits paragraphs. */
  text?: string
  /** Literal text replacement across runs, preserving each run's formatting. */
  replace?: ElementEditReplace
  /** `#RRGGBB` sets a solid fill; `null` or `'none'` removes the fill. */
  fill?: string | null
  /** `#RRGGBB` recolours every run (and paragraph-end run properties) in the text body. */
  text_color?: string
  /** Position/size in px on the 1280x720 canvas; converted at 9525 EMU per px. */
  x?: number
  y?: number
  w?: number
  h?: number
}

export interface ElementEditChange {
  page: number
  id: string
  /** Edit fields that actually changed the slide XML. */
  fields: string[]
}

export interface ElementEditResult {
  bytes: Uint8Array
  updated_pages: number[]
  edits_applied: number
  changes: ElementEditChange[]
  warnings: string[]
}

const SLIDE_PART = /^ppt\/slides\/slide(\d+)\.xml$/u
const SP_CLOSE = '</p:sp>'
const EMU_PER_PX = 9525
const HEX_COLOR = /^#[0-9a-f]{6}$/iu
const FILL_NAMES = new Set(['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'])
const FILL_ANCHORS = new Set(['a:ln', 'a:effectLst', 'a:effectDag', 'a:scene3d', 'a:sp3d', 'a:extLst'])
const RUN_FILL_ANCHORS = new Set([
  'a:effectLst', 'a:highlight', 'a:uLnTx', 'a:uLn', 'a:uFillTx', 'a:uFill',
  'a:latin', 'a:ea', 'a:cs', 'a:sym', 'a:hlinkClick', 'a:hlinkMouseOver', 'a:rtl', 'a:extLst',
])
const ALPHA_ELEMENT = /<a:alpha\b[^>]*?(?:\/>|>[\s\S]*?<\/a:alpha>)/u
const NAMED_ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }

interface XmlChild {
  name: string
  start: number
  end: number
  openTag: string
  content: string
  raw: string
  selfClosing: boolean
}

interface FieldOutcome {
  xml: string
  changed: boolean
  warning?: string
  fields?: string[]
}

function escapeXmlText(value: string): string {
  return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
}

function decodeXmlText(value: string): string {
  return value.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/gu, (match, body: string) => {
    if (body.startsWith('#x') || body.startsWith('#X')) {
      const code = Number.parseInt(body.slice(2), 16)
      return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : match
    }
    if (body.startsWith('#')) {
      const code = Number.parseInt(body.slice(1), 10)
      return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : match
    }
    return NAMED_ENTITIES[body] ?? match
  })
}

function needsXmlSpace(text: string): boolean {
  return /^\s|\s$/u.test(text) || text.includes('\t')
}

/** Index of the `>` that closes a start tag, ignoring `>` inside quoted values. */
function findTagEnd(xml: string, from: number): number {
  let quote: string | undefined
  for (let index = from; index < xml.length; index += 1) {
    const character = xml[index]!
    if (quote !== undefined) {
      if (character === quote) quote = undefined
      continue
    }
    if (character === '"' || character === "'") {
      quote = character
      continue
    }
    if (character === '>') return index
  }
  return -1
}

function tagBoundary(character: string | undefined): boolean {
  return character === '>' || character === '/' || character === ' ' || character === '\t' || character === '\n' || character === '\r'
}

function findOpeningTag(xml: string, name: string, from: number): number {
  const needle = `<${name}`
  let cursor = xml.indexOf(needle, from)
  while (cursor >= 0) {
    if (tagBoundary(xml[cursor + needle.length])) return cursor
    cursor = xml.indexOf(needle, cursor + needle.length)
  }
  return -1
}

/**
 * Splits the direct children of an XML fragment into elements. Attribute values
 * may contain `>`, and elements such as `a:ln` contain their own fill child, so
 * a flat regex over `spPr` would confuse a line's fill with the shape's fill.
 */
function directChildElements(xml: string): XmlChild[] {
  const children: XmlChild[] = []
  let cursor = 0
  while (cursor < xml.length) {
    const start = xml.indexOf('<', cursor)
    if (start < 0) break
    if (xml.startsWith('<!--', start)) {
      const end = xml.indexOf('-->', start + 4)
      cursor = end < 0 ? xml.length : end + 3
      continue
    }
    if (xml.startsWith('<![CDATA[', start)) {
      const end = xml.indexOf(']]>', start + 9)
      cursor = end < 0 ? xml.length : end + 3
      continue
    }
    if (xml.startsWith('<?', start)) {
      const end = xml.indexOf('?>', start + 2)
      cursor = end < 0 ? xml.length : end + 2
      continue
    }
    if (xml.startsWith('</', start)) {
      const end = findTagEnd(xml, start + 2)
      cursor = end < 0 ? xml.length : end + 1
      continue
    }
    const nameMatch = /^[A-Za-z_][\w:.-]*/u.exec(xml.slice(start + 1, start + 64))
    if (nameMatch === null) {
      cursor = start + 1
      continue
    }
    const name = nameMatch[0]!
    const tagEnd = findTagEnd(xml, start + 1)
    if (tagEnd < 0) throw new PptError('PPT_CREATE_INVALID_PACKAGE', `slide XML has an unterminated ${name} start tag`)
    const openTag = xml.slice(start, tagEnd + 1)
    if (xml[tagEnd - 1] === '/') {
      const end = tagEnd + 1
      children.push({ name, start, end, openTag, content: '', raw: xml.slice(start, end), selfClosing: true })
      cursor = end
      continue
    }
    let depth = 1
    let scan = tagEnd + 1
    let closeStart = -1
    let closeEnd = -1
    while (scan < xml.length) {
      const nextOpen = findOpeningTag(xml, name, scan)
      const nextClose = xml.indexOf(`</${name}`, scan)
      if (nextClose < 0) break
      const closeBoundary = xml[nextClose + 2 + name.length]
      if (!tagBoundary(closeBoundary)) {
        scan = nextClose + 2 + name.length
        continue
      }
      if (nextOpen >= 0 && nextOpen < nextClose) {
        const openEnd = findTagEnd(xml, nextOpen + 1)
        if (openEnd < 0) break
        if (xml[openEnd - 1] !== '/') depth += 1
        scan = openEnd + 1
      } else {
        const closeTagEnd = findTagEnd(xml, nextClose + 2)
        if (closeTagEnd < 0) break
        depth -= 1
        if (depth === 0) {
          closeStart = nextClose
          closeEnd = closeTagEnd + 1
          break
        }
        scan = closeTagEnd + 1
      }
    }
    if (closeStart < 0) throw new PptError('PPT_CREATE_INVALID_PACKAGE', `slide XML has an unterminated ${name} element`)
    const end = closeEnd
    children.push({
      name, start, end, openTag,
      content: xml.slice(tagEnd + 1, closeStart),
      raw: xml.slice(start, end),
      selfClosing: false,
    })
    cursor = end
  }
  return children
}

interface SpTreeFragment {
  /** Offset of the first direct child inside the full slide XML. */
  start: number
  content: string
}

/** Inner XML of `p:spTree`, with its absolute offset in the slide part. */
function spTreeContent(xml: string): SpTreeFragment | undefined {
  const slide = directChildElements(xml).find(child => child.name === 'p:sld')
  if (slide === undefined) return undefined
  const cSld = directChildElements(slide.content).find(child => child.name === 'p:cSld')
  if (cSld === undefined) return undefined
  const spTree = directChildElements(cSld.content).find(child => child.name === 'p:spTree')
  if (spTree === undefined) return undefined
  const start = slide.start + slide.openTag.length
    + cSld.start + cSld.openTag.length
    + spTree.start + spTree.openTag.length
  return { start, content: spTree.content }
}

/**
 * Finds a top-level `<p:sp>` directly under `p:spTree` whose `p:cNvPr/@name`
 * matches `id`. Shapes nested in `p:grpSp` are deliberately skipped: their
 * `a:xfrm` is expressed in the group's `chOff`/`chExt` coordinate space, so
 * writing slide-canvas px into it would move them to the wrong place.
 */
function locateNamedShape(xml: string, id: string): { start: number; end: number; text: string } | undefined {
  const tree = spTreeContent(xml)
  if (tree === undefined) return undefined
  for (const shape of directChildElements(tree.content)) {
    if (shape.name !== 'p:sp') continue
    const identity = /<p:cNvPr\b[^>]*>/u.exec(shape.raw)
    if (identity === null) continue
    const name = /\bname\s*=\s*("([^"]*)"|'([^']*)')/u.exec(identity[0])
    const rawName = name === null ? undefined : (name[2] ?? name[3])
    if (rawName === undefined || decodeXmlText(rawName) !== id) continue
    return { start: tree.start + shape.start, end: tree.start + shape.end, text: shape.raw }
  }
  return undefined
}

function shapeContent(shapeXml: string): { openTag: string; inner: string } {
  const tagEnd = findTagEnd(shapeXml, 0)
  if (tagEnd < 0) throw new PptError('PPT_CREATE_INVALID_PACKAGE', 'slide XML has an unterminated p:sp start tag')
  return { openTag: shapeXml.slice(0, tagEnd + 1), inner: shapeXml.slice(tagEnd + 1, shapeXml.length - SP_CLOSE.length) }
}

function childNamed(inner: string, name: string): XmlChild | undefined {
  return directChildElements(inner).find(child => child.name === name)
}

function expandedChild(child: XmlChild, content: string): string {
  const openTag = child.selfClosing ? child.openTag.replace(/\/\s*>$/u, '>') : child.openTag
  return `${openTag}${content}</${child.name}>`
}

function paragraphText(paragraph: XmlChild): string {
  let text = ''
  for (const child of directChildElements(paragraph.content)) {
    if (child.name === 'a:r' || child.name === 'a:fld') {
      for (const item of directChildElements(child.content)) {
        if (item.name === 'a:t') text += decodeXmlText(item.content)
      }
    } else if (child.name === 'a:br') {
      text += '\n'
    }
  }
  return text
}

interface ParagraphTemplate {
  openTag: string
  pPr: string
  rPr: string
  endParaRPr: string
}

function paragraphTemplate(paragraph: XmlChild): ParagraphTemplate {
  const children = directChildElements(paragraph.content)
  const pPr = children.find(child => child.name === 'a:pPr')?.raw ?? ''
  const firstRun = children.find(child => child.name === 'a:r')
  const runChildren = firstRun === undefined ? [] : directChildElements(firstRun.content)
  const rPr = runChildren.find(child => child.name === 'a:rPr')?.raw ?? ''
  const endParaRPr = children.find(child => child.name === 'a:endParaRPr')?.raw ?? ''
  // A paragraph mark can carry the only formatting when the first paragraph is
  // empty; reuse it as the run properties rather than dropping the size/colour.
  const effectiveRPr = rPr !== ''
    ? rPr
    : endParaRPr.replace(/^<a:endParaRPr\b/u, '<a:rPr').replace(/<\/a:endParaRPr>$/u, '</a:rPr>')
  return { openTag: paragraph.openTag, pPr, rPr: effectiveRPr, endParaRPr }
}

function buildParagraph(template: ParagraphTemplate, line: string): string {
  if (line === '') return `${template.openTag}${template.pPr}${template.endParaRPr}</a:p>`
  const space = needsXmlSpace(line) ? ' xml:space="preserve"' : ''
  const run = `<a:r>${template.rPr}<a:t${space}>${escapeXmlText(line)}</a:t></a:r>`
  return `${template.openTag}${template.pPr}${run}${template.endParaRPr}</a:p>`
}

function setShapeText(shapeXml: string, rawText: string): FieldOutcome {
  const { openTag, inner } = shapeContent(shapeXml)
  const txBody = childNamed(inner, 'p:txBody')
  if (txBody === undefined) return { xml: shapeXml, changed: false, warning: 'has no text body' }
  const bodyContent = txBody.selfClosing ? '' : txBody.content
  const paragraphs = directChildElements(bodyContent).filter(child => child.name === 'a:p')
  const text = rawText.replace(/\r\n?/gu, '\n')
  const current = paragraphs.map(paragraph => paragraphText(paragraph)).join('\n')
  if (current === text) return { xml: shapeXml, changed: false }
  const template: ParagraphTemplate = paragraphs[0] === undefined
    ? { openTag: '<a:p>', pPr: '', rPr: '', endParaRPr: '' }
    : paragraphTemplate(paragraphs[0])
  const nextParagraphs = text.split('\n').map(line => buildParagraph(template, line)).join('')
  const first = paragraphs[0]
  const last = paragraphs[paragraphs.length - 1]
  const nextBodyContent = first !== undefined && last !== undefined
    ? bodyContent.slice(0, first.start) + nextParagraphs + bodyContent.slice(last.end)
    : bodyContent + nextParagraphs
  const nextTxBody = expandedChild(txBody, nextBodyContent)
  const nextInner = inner.slice(0, txBody.start) + nextTxBody + inner.slice(txBody.end)
  return { xml: `${openTag}${nextInner}${SP_CLOSE}`, changed: true }
}

interface TextRun {
  run: XmlChild
  textElement: XmlChild
  text: string
  edits: Array<{ from: number; to: number; insert: string }>
}

function withTextElement(openTag: string, text: string): string {
  let tag = openTag.replace(/\/\s*>$/u, '>')
  if (needsXmlSpace(text) && !/\bxml:space\s*=/u.test(tag)) tag = tag.replace(/\s*>$/u, ' xml:space="preserve">')
  return `${tag}${escapeXmlText(text)}</a:t>`
}

function replaceInParagraph(paragraph: XmlChild, find: string, replacement: string, limit: number): { raw: string; count: number } {
  if (limit <= 0) return { raw: paragraph.raw, count: 0 }
  const runs: TextRun[] = []
  for (const child of directChildElements(paragraph.content)) {
    if (child.name !== 'a:r') continue
    const textElement = directChildElements(child.content).find(item => item.name === 'a:t')
    if (textElement === undefined) continue
    runs.push({ run: child, textElement, text: decodeXmlText(textElement.content), edits: [] })
  }
  if (runs.length === 0) return { raw: paragraph.raw, count: 0 }
  const concatenated = runs.map(run => run.text).join('')
  const matches: Array<{ start: number; end: number }> = []
  let searchFrom = 0
  while (matches.length < limit) {
    const index = concatenated.indexOf(find, searchFrom)
    if (index < 0) break
    matches.push({ start: index, end: index + find.length })
    searchFrom = index + find.length
  }
  if (matches.length === 0) return { raw: paragraph.raw, count: 0 }
  const starts: number[] = []
  let offset = 0
  for (const run of runs) {
    starts.push(offset)
    offset += run.text.length
  }
  for (const match of matches) {
    for (let index = 0; index < runs.length; index += 1) {
      const run = runs[index]!
      const runStart = starts[index]!
      const runEnd = runStart + run.text.length
      if (runEnd <= match.start) continue
      if (runStart >= match.end) break
      const from = Math.max(match.start, runStart) - runStart
      const to = Math.min(match.end, runEnd) - runStart
      if (from >= to) continue
      const insert = match.start >= runStart && match.start < runEnd ? replacement : ''
      run.edits.push({ from, to, insert })
    }
  }
  let nextContent = ''
  let cursor = 0
  let changed = false
  for (const run of runs) {
    if (run.edits.length === 0) continue
    run.edits.sort((left, right) => right.from - left.from || right.to - left.to)
    let next = run.text
    for (const edit of run.edits) next = next.slice(0, edit.from) + edit.insert + next.slice(edit.to)
    if (next === run.text) continue
    changed = true
    const nextTextElement = withTextElement(run.textElement.openTag, next)
    const nextRunContent = run.run.content.slice(0, run.textElement.start)
      + nextTextElement + run.run.content.slice(run.textElement.end)
    const nextRun = `${run.run.openTag}${nextRunContent}</a:r>`
    nextContent += paragraph.content.slice(cursor, run.run.start) + nextRun
    cursor = run.run.end
  }
  if (!changed) return { raw: paragraph.raw, count: matches.length }
  nextContent += paragraph.content.slice(cursor)
  return { raw: `${paragraph.openTag}${nextContent}</a:p>`, count: matches.length }
}

function replaceInShapeText(shapeXml: string, find: string, replacement: string, all: boolean): FieldOutcome & { count: number } {
  const { openTag, inner } = shapeContent(shapeXml)
  const txBody = childNamed(inner, 'p:txBody')
  if (txBody === undefined) return { xml: shapeXml, changed: false, count: 0, warning: 'has no text body' }
  const bodyContent = txBody.selfClosing ? '' : txBody.content
  const paragraphs = directChildElements(bodyContent).filter(child => child.name === 'a:p')
  let limit = all ? Number.MAX_SAFE_INTEGER : 1
  let total = 0
  let nextBodyContent = ''
  let cursor = 0
  for (const paragraph of paragraphs) {
    nextBodyContent += bodyContent.slice(cursor, paragraph.start)
    const result = replaceInParagraph(paragraph, find, replacement, limit)
    nextBodyContent += result.raw
    total += result.count
    limit -= result.count
    cursor = paragraph.end
  }
  nextBodyContent += bodyContent.slice(cursor)
  if (total === 0) return { xml: shapeXml, changed: false, count: 0, warning: `replace text "${find}" was not found` }
  if (nextBodyContent === bodyContent) return { xml: shapeXml, changed: false, count: total }
  const nextTxBody = expandedChild(txBody, nextBodyContent)
  const nextInner = inner.slice(0, txBody.start) + nextTxBody + inner.slice(txBody.end)
  return { xml: `${openTag}${nextInner}${SP_CLOSE}`, changed: true, count: total }
}

function setShapeFill(shapeXml: string, value: string | null): FieldOutcome {
  const { openTag, inner } = shapeContent(shapeXml)
  const spPr = childNamed(inner, 'p:spPr')
  if (spPr === undefined) return { xml: shapeXml, changed: false, warning: 'has no shape properties (p:spPr)' }
  const spContent = spPr.selfClosing ? '' : spPr.content
  const children = directChildElements(spContent)
  const desired = value === null ? '<a:noFill/>' : `<a:solidFill><a:srgbClr val="${value}"/></a:solidFill>`
  let nextSpContent: string
  if (children.some(child => FILL_NAMES.has(child.name))) {
    let cursor = 0
    let inserted = false
    nextSpContent = ''
    for (const child of children) {
      if (!FILL_NAMES.has(child.name)) continue
      nextSpContent += spContent.slice(cursor, child.start)
      if (!inserted) {
        nextSpContent += desired
        inserted = true
      }
      cursor = child.end
    }
    nextSpContent += spContent.slice(cursor)
  } else {
    const anchor = children.find(child => FILL_ANCHORS.has(child.name))
    nextSpContent = anchor === undefined
      ? `${spContent}${desired}`
      : `${spContent.slice(0, anchor.start)}${desired}${spContent.slice(anchor.start)}`
  }
  const nextSpPr = expandedChild(spPr, nextSpContent)
  const nextInner = inner.slice(0, spPr.start) + nextSpPr + inner.slice(spPr.end)
  const nextXml = `${openTag}${nextInner}${SP_CLOSE}`
  return { xml: nextXml, changed: nextXml !== shapeXml }
}

function setRunPropertiesColor(element: string, hex: string): string {
  const parsed = directChildElements(element)[0]
  if (parsed === undefined || (parsed.name !== 'a:rPr' && parsed.name !== 'a:endParaRPr')) return element
  const content = parsed.selfClosing ? '' : parsed.content
  const children = directChildElements(content)
  const solidFill = children.find(child => child.name === 'a:solidFill')
  let nextContent: string
  if (solidFill !== undefined) {
    const fillContent = solidFill.content
    const srgb = directChildElements(fillContent).find(child => child.name === 'a:srgbClr')
    let nextFill: string
    if (srgb !== undefined) {
      const srgbXml = srgb.content === ''
        ? `<a:srgbClr val="${hex}"/>`
        : `<a:srgbClr val="${hex}">${srgb.content}</a:srgbClr>`
      nextFill = fillContent.slice(0, srgb.start) + srgbXml + fillContent.slice(srgb.end)
    } else {
      // A scheme/sys colour may carry an alpha transform; the solid RGB
      // replacement has to keep it or recolouring silently makes text opaque.
      const alpha = ALPHA_ELEMENT.exec(fillContent)?.[0] ?? ''
      nextFill = alpha === '' ? `<a:srgbClr val="${hex}"/>` : `<a:srgbClr val="${hex}">${alpha}</a:srgbClr>`
    }
    const nextSolidFill = expandedChild(solidFill, nextFill)
    nextContent = content.slice(0, solidFill.start) + nextSolidFill + content.slice(solidFill.end)
  } else {
    const fillXml = `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`
    const anchor = children.find(child => RUN_FILL_ANCHORS.has(child.name))
    nextContent = anchor === undefined
      ? `${content}${fillXml}`
      : `${content.slice(0, anchor.start)}${fillXml}${content.slice(anchor.start)}`
  }
  return expandedChild(parsed, nextContent)
}

function setShapeTextColor(shapeXml: string, hex: string): FieldOutcome {
  const { openTag, inner } = shapeContent(shapeXml)
  const txBody = childNamed(inner, 'p:txBody')
  if (txBody === undefined) return { xml: shapeXml, changed: false, warning: 'has no text body' }
  const bodyContent = txBody.selfClosing ? '' : txBody.content
  let matched = 0
  const nextBodyContent = bodyContent.replace(/<a:(rPr|endParaRPr)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/gu, element => {
    matched += 1
    return setRunPropertiesColor(element, hex)
  })
  if (matched === 0) return { xml: shapeXml, changed: false, warning: 'has no text runs to color' }
  if (nextBodyContent === bodyContent) return { xml: shapeXml, changed: false }
  const nextTxBody = expandedChild(txBody, nextBodyContent)
  const nextInner = inner.slice(0, txBody.start) + nextTxBody + inner.slice(txBody.end)
  return { xml: `${openTag}${nextInner}${SP_CLOSE}`, changed: true }
}

function pxToEmu(px: number): number {
  return Math.round(px * EMU_PER_PX)
}

function setNumericAttribute(tag: string, name: string, value: number): { tag: string; changed: boolean } {
  const pattern = new RegExp(`(\\b${name}\\s*=\\s*)(["'])(.*?)\\2`, 'u')
  const match = pattern.exec(tag)
  if (match !== null) {
    const current = Number(match[3])
    if (Number.isFinite(current) && current === value) return { tag, changed: false }
    return { tag: tag.replace(pattern, (_whole, prefix: string) => `${prefix}"${value}"`), changed: true }
  }
  const closeIndex = tag.lastIndexOf('/>') >= 0 ? tag.lastIndexOf('/>') : tag.lastIndexOf('>')
  if (closeIndex < 0) return { tag, changed: false }
  return { tag: `${tag.slice(0, closeIndex).trimEnd()} ${name}="${value}"${tag.slice(closeIndex)}`, changed: true }
}

function updateXfrm(xfrm: XmlChild | undefined, edit: ElementEdit): { xml: string; fields: string[] } {
  const fields: string[] = []
  const content = xfrm === undefined || xfrm.selfClosing ? '' : xfrm.content
  const children = directChildElements(content)
  const existingOff = children.find(child => child.name === 'a:off')
  const existingExt = children.find(child => child.name === 'a:ext')
  let offTag = existingOff?.raw
  let extTag = existingExt?.raw
  if (offTag === undefined && (edit.x !== undefined || edit.y !== undefined)) offTag = '<a:off x="0" y="0"/>'
  if (extTag === undefined && (edit.w !== undefined || edit.h !== undefined)) extTag = '<a:ext cx="0" cy="0"/>'
  if (offTag !== undefined) {
    if (edit.x !== undefined) {
      const result = setNumericAttribute(offTag, 'x', pxToEmu(edit.x))
      offTag = result.tag
      if (result.changed) fields.push('x')
    }
    if (edit.y !== undefined) {
      const result = setNumericAttribute(offTag, 'y', pxToEmu(edit.y))
      offTag = result.tag
      if (result.changed) fields.push('y')
    }
  }
  if (extTag !== undefined) {
    if (edit.w !== undefined) {
      const result = setNumericAttribute(extTag, 'cx', pxToEmu(edit.w))
      extTag = result.tag
      if (result.changed) fields.push('w')
    }
    if (edit.h !== undefined) {
      const result = setNumericAttribute(extTag, 'cy', pxToEmu(edit.h))
      extTag = result.tag
      if (result.changed) fields.push('h')
    }
  }
  let nextContent = ''
  let cursor = 0
  let insertedOff = false
  let insertedExt = false
  for (const child of children) {
    if (child.name !== 'a:off' && offTag !== undefined && !insertedOff) {
      nextContent += content.slice(cursor, child.start) + offTag
      cursor = child.start
      insertedOff = true
    }
    if (child.name !== 'a:ext' && extTag !== undefined && !insertedExt && (insertedOff || offTag === undefined)) {
      nextContent += content.slice(cursor, child.start) + extTag
      cursor = child.start
      insertedExt = true
    }
    if (child.name === 'a:off' && offTag !== undefined) {
      nextContent += content.slice(cursor, child.start) + offTag
      cursor = child.end
      insertedOff = true
    } else if (child.name === 'a:ext' && extTag !== undefined) {
      nextContent += content.slice(cursor, child.start) + extTag
      cursor = child.end
      insertedExt = true
    }
  }
  nextContent += content.slice(cursor)
  if (!insertedOff && offTag !== undefined) {
    nextContent += offTag
    insertedOff = true
  }
  if (!insertedExt && extTag !== undefined) nextContent += extTag
  const openTag = xfrm === undefined
    ? '<a:xfrm>'
    : (xfrm.selfClosing ? xfrm.openTag.replace(/\/\s*>$/u, '>') : xfrm.openTag)
  return { xml: `${openTag}${nextContent}</a:xfrm>`, fields }
}

function setShapeGeometry(shapeXml: string, edit: ElementEdit): FieldOutcome {
  const { openTag, inner } = shapeContent(shapeXml)
  const spPr = childNamed(inner, 'p:spPr')
  if (spPr === undefined) return { xml: shapeXml, changed: false, fields: [], warning: 'has no shape properties (p:spPr)' }
  const spContent = spPr.selfClosing ? '' : spPr.content
  const children = directChildElements(spContent)
  const xfrm = children.find(child => child.name === 'a:xfrm')
  const updated = updateXfrm(xfrm, edit)
  if (updated.fields.length === 0) return { xml: shapeXml, changed: false, fields: [] }
  const nextSpContent = xfrm === undefined
    ? updated.xml + spContent
    : spContent.slice(0, xfrm.start) + updated.xml + spContent.slice(xfrm.end)
  const nextSpPr = expandedChild(spPr, nextSpContent)
  const nextInner = inner.slice(0, spPr.start) + nextSpPr + inner.slice(spPr.end)
  return { xml: `${openTag}${nextInner}${SP_CLOSE}`, changed: true, fields: updated.fields }
}

function parseHexColor(value: string, field: string): string {
  const trimmed = value.trim()
  if (!HEX_COLOR.test(trimmed)) throw new PptError('PPT_UPDATE_INPUT_INVALID', `${field} must be #RRGGBB: ${value}`)
  return trimmed.slice(1).toUpperCase()
}

function validateEdit(edit: ElementEdit, index: number): void {
  const where = `edits[${index}]`
  if (!Number.isInteger(edit.page) || edit.page < 1) {
    throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.page must be a positive integer: ${String(edit.page)}`)
  }
  if (typeof edit.id !== 'string' || edit.id.length === 0) {
    throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.id must be a non-empty string`)
  }
  if (edit.text !== undefined && typeof edit.text !== 'string') {
    throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.text must be a string`)
  }
  if (edit.replace !== undefined) {
    const { find, with: replacement, all } = edit.replace
    if (typeof find !== 'string' || find.length === 0) {
      throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.replace.find must be a non-empty string`)
    }
    if (typeof replacement !== 'string') {
      throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.replace.with must be a string`)
    }
    if (all !== undefined && typeof all !== 'boolean') {
      throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.replace.all must be a boolean`)
    }
  }
  if (edit.fill !== undefined && edit.fill !== null) {
    if (typeof edit.fill !== 'string' || (edit.fill.trim().toLowerCase() !== 'none' && !HEX_COLOR.test(edit.fill.trim()))) {
      throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.fill must be #RRGGBB, null, or 'none': ${String(edit.fill)}`)
    }
  }
  if (edit.text_color !== undefined && (typeof edit.text_color !== 'string' || !HEX_COLOR.test(edit.text_color.trim()))) {
    throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.text_color must be #RRGGBB: ${String(edit.text_color)}`)
  }
  for (const key of ['x', 'y', 'w', 'h'] as const) {
    const value = edit[key]
    if (value === undefined) continue
    if (typeof value !== 'number' || !Number.isFinite(value)) {
      throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.${key} must be a finite number: ${String(value)}`)
    }
    if ((key === 'w' || key === 'h') && value < 0) {
      throw new PptError('PPT_UPDATE_INPUT_INVALID', `${where}.${key} must not be negative: ${String(value)}`)
    }
  }
}

function applyEditToShape(shapeXml: string, edit: ElementEdit, page: number): { xml: string; fields: string[]; warnings: string[] } {
  let xml = shapeXml
  const fields: string[] = []
  const warnings: string[] = []
  const warn = (message: string): void => {
    warnings.push(`page ${page} element "${edit.id}": ${message}`)
  }
  if (edit.text !== undefined) {
    const outcome = setShapeText(xml, edit.text)
    if (outcome.warning !== undefined) warn(outcome.warning)
    if (outcome.changed) {
      xml = outcome.xml
      fields.push('text')
    }
  }
  if (edit.replace !== undefined) {
    const outcome = replaceInShapeText(xml, edit.replace.find, edit.replace.with, edit.replace.all === true)
    if (outcome.warning !== undefined) warn(outcome.warning)
    if (outcome.changed) {
      xml = outcome.xml
      fields.push('replace')
    }
  }
  if (edit.fill !== undefined) {
    const normalized = edit.fill === null || edit.fill.trim().toLowerCase() === 'none'
      ? null
      : parseHexColor(edit.fill, 'fill')
    const outcome = setShapeFill(xml, normalized)
    if (outcome.warning !== undefined) warn(outcome.warning)
    if (outcome.changed) {
      xml = outcome.xml
      fields.push('fill')
    }
  }
  if (edit.text_color !== undefined) {
    const outcome = setShapeTextColor(xml, parseHexColor(edit.text_color, 'text_color'))
    if (outcome.warning !== undefined) warn(outcome.warning)
    if (outcome.changed) {
      xml = outcome.xml
      fields.push('text_color')
    }
  }
  if (edit.x !== undefined || edit.y !== undefined || edit.w !== undefined || edit.h !== undefined) {
    const outcome = setShapeGeometry(xml, edit)
    if (outcome.warning !== undefined) warn(outcome.warning)
    if (outcome.fields !== undefined && outcome.fields.length > 0) {
      xml = outcome.xml
      fields.push(...outcome.fields)
    }
  }
  return { xml, fields, warnings }
}

/**
 * Apply literal edits to named shapes in an existing deck. The input bytes are
 * never modified; the returned package reuses every untouched zip entry as-is
 * and only re-encodes slide parts whose XML changed.
 */
export function applyElementEdits(pptx: Uint8Array, edits: readonly ElementEdit[]): ElementEditResult {
  for (let index = 0; index < edits.length; index += 1) validateEdit(edits[index]!, index)
  if (edits.length === 0) {
    return { bytes: pptx, updated_pages: [], edits_applied: 0, changes: [], warnings: [] }
  }
  const directory = readZipDirectory(pptx)
  const entryByName = new Map(directory.entries.map(entry => [entry.name, entry]))
  const slidePages = new Set<number>()
  for (const entry of directory.entries) {
    const match = SLIDE_PART.exec(entry.name)
    if (match !== null) slidePages.add(Number(match[1]))
  }
  for (const edit of edits) {
    if (!slidePages.has(edit.page)) {
      throw new PptError('PPT_UPDATE_INPUT_INVALID', `page ${edit.page} has no slide part in the package`)
    }
  }
  const editsByPage = new Map<number, Array<{ edit: ElementEdit; index: number }>>()
  for (let index = 0; index < edits.length; index += 1) {
    const edit = edits[index]!
    const list = editsByPage.get(edit.page) ?? []
    list.push({ edit, index })
    editsByPage.set(edit.page, list)
  }
  const warnings: string[] = []
  const changesByIndex = new Map<number, ElementEditChange>()
  const replacements = new Map<string, Uint8Array>()
  const updatedPages = new Set<number>()
  for (const page of [...editsByPage.keys()].sort((left, right) => left - right)) {
    const slideName = `ppt/slides/slide${page}.xml`
    const entry = entryByName.get(slideName)
    if (entry === undefined) throw new PptError('PPT_UPDATE_INPUT_INVALID', `page ${page} has no slide part in the package`)
    const originalXml = strFromU8(readEntryBytes(entry, pptx))
    let xml = originalXml
    for (const { edit, index } of editsByPage.get(page)!) {
      const shape = locateNamedShape(xml, edit.id)
      if (shape === undefined) {
        throw new PptError('PPT_UPDATE_ELEMENT_NOT_FOUND', `page ${page} has no top-level shape named ${edit.id}`)
      }
      const applied = applyEditToShape(shape.text, edit, page)
      warnings.push(...applied.warnings)
      if (applied.fields.length > 0) {
        xml = xml.slice(0, shape.start) + applied.xml + xml.slice(shape.end)
        changesByIndex.set(index, { page, id: edit.id, fields: applied.fields })
      }
    }
    if (xml !== originalXml) {
      updatedPages.add(page)
      replacements.set(slideName, strToU8(xml))
    }
  }
  const changes: ElementEditChange[] = []
  for (let index = 0; index < edits.length; index += 1) {
    const change = changesByIndex.get(index)
    if (change !== undefined) changes.push(change)
  }
  if (replacements.size === 0) {
    return { bytes: pptx, updated_pages: [], edits_applied: 0, changes: [], warnings }
  }
  const bytes = rewriteZip(pptx, { transform: name => replacements.get(name) })
  return {
    bytes,
    updated_pages: [...updatedPages].sort((left, right) => left - right),
    edits_applied: changes.length,
    changes,
    warnings,
  }
}
