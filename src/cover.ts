/**
 * Cover page templates derived from the rahoo.online cover studio.
 *
 * The studio's covers all share one vocabulary: a full-bleed field, an oversized
 * "ghost" word sitting behind the composition, one heavy display line, a bracketed
 * subtitle, a technical meta row, and corner registration marks plus a generated
 * texture that keeps the empty areas alive. Each template below rebuilds that
 * vocabulary with the constraints of the PPT deck format:
 *
 * - 1280x720 canvas, 72px horizontal and 64px vertical margins;
 * - every visible string lives in its own data-ppt-kind="text" leaf, so the PPTX
 *   keeps native, editable text instead of a flat picture;
 * - all artwork is one inline SVG leaf composed from the pattern generators, so
 *   decorations stay vector and resolve to a single named shape in PowerPoint;
 * - only the CSS properties the deck validator accepts are used: no transform,
 *   filter, mask, clip-path or box-shadow, so depth comes from borders, colour
 *   steps and type scale.
 *
 * Templates are a starting point, not a straitjacket: the returned markup is a
 * normal section the author edits (art-direction attributes, fonts, copy).
 */

import { findPattern, patternDefaults, type PatternValue } from './pattern.ts'

export interface CoverSpec {
  title: string
  kicker?: string
  subtitle?: string
  meta?: string[]
  index?: string
  ghost?: string
  accent?: string
  ink?: string
  paper?: string
  font_display?: string
  font_body?: string
  seed?: number
  texture?: string
}

export interface CoverTemplate {
  readonly id: string
  readonly name: string
  readonly name_en: string
  readonly tags: readonly string[]
  readonly description: string
  readonly defaults: Readonly<CoverSpec>
  readonly render: (spec: CoverSpec) => string
}

const WIDTH = 1280
const HEIGHT = 720

function escapeText(value: string): string {
  return value.replace(/&/gu, '&amp;').replace(/</gu, '&lt;').replace(/>/gu, '&gt;').replace(/"/gu, '&quot;')
}

function escapeAttribute(value: string): string {
  return escapeText(value).replace(/'/gu, '&#39;')
}

/** Estimate a display size that keeps a single-line ghost word inside the slide box. */
function fitFontSize(value: string, maxWidth: number, cap: number): number {
  if (value.length === 0) return cap
  const wide = /[\u2e80-\u9fff\uff00-\uffef]/u.test(value)
  const advance = wide ? 1 : 0.62
  return Math.max(48, Math.min(cap, Math.floor(maxWidth / (value.length * advance))))
}

function text(
  id: string,
  value: string,
  style: string,
  extra = '',
): string {
  return '<div data-ppt-id="' + id + '" data-ppt-kind="text" style="position:absolute;padding:0 0 0.2em;' + style + '"' + extra + '>'
    + escapeText(value).replace(/\n/gu, '<br/>') + '</div>'
}

function leafSvg(id: string, body: string, style: string): string {
  return '<svg data-ppt-id="' + id + '" data-ppt-kind="svg" xmlns="http://www.w3.org/2000/svg" width="'
    + WIDTH + '" height="' + HEIGHT + '" viewBox="0 0 ' + WIDTH + ' ' + HEIGHT
    + '" style="position:absolute;left:0;top:0;' + style + '">' + body + '</svg>'
}

/** Inner markup of a pattern, so a cover can fuse texture and marks into one SVG leaf. */
function textureBody(patternId: string, width: number, height: number, color: string, seed: number, overrides: Record<string, PatternValue> = {}): string {
  const generator = findPattern(patternId)
  if (generator === undefined) return ''
  const values = { ...patternDefaults(generator), ...(generator.params.seed === undefined ? {} : { seed }), ...overrides }
  const markup = generator.render({ width, height, color, values, seed })
  return markup.replace(/^<svg[^>]*>/u, '').replace(/<\/svg>$/u, '')
}

function cornerMarks(color: string, size = 22, thickness = 2, inset = 40): string {
  const far = { x: WIDTH - inset, y: HEIGHT - inset }
  const near = { x: inset, y: inset }
  return '<path d="M ' + (near.x + size) + ' ' + near.y + ' L ' + near.x + ' ' + near.y + ' L ' + near.x + ' ' + (near.y + size) + '" fill="none" stroke="' + color + '" stroke-width="' + thickness + '"/>'
    + '<path d="M ' + (far.x - size) + ' ' + near.y + ' L ' + far.x + ' ' + near.y + ' L ' + far.x + ' ' + (near.y + size) + '" fill="none" stroke="' + color + '" stroke-width="' + thickness + '"/>'
    + '<path d="M ' + near.x + ' ' + (far.y - size) + ' L ' + near.x + ' ' + far.y + ' L ' + (near.x + size) + ' ' + far.y + '" fill="none" stroke="' + color + '" stroke-width="' + thickness + '"/>'
    + '<path d="M ' + (far.x - size) + ' ' + far.y + ' L ' + far.x + ' ' + far.y + ' L ' + far.x + ' ' + (far.y - size) + '" fill="none" stroke="' + color + '" stroke-width="' + thickness + '"/>'
}

function metaRow(items: readonly string[], color: string, font: string): string {
  if (items.length === 0) return ''
  const cells = items.map(item => '<span style="margin-right:28px;letter-spacing:2px">' + escapeText(item) + '</span>').join('')
  return '<div data-ppt-id="cover-meta" data-ppt-kind="text" style="position:absolute;left:72px;bottom:40px;'
    + 'width:1136px;font-family:' + escapeAttribute(font) + ';font-size:16px;line-height:1.5;color:' + color + '">'
    + cells + '</div>'
}

const ghostType: CoverTemplate = {
  id: 'ghost-type',
  name: '幽灵大字封面',
  name_en: 'Ghost type cover',
  tags: ['dark', 'editorial', 'game', 'loud'],
  description: 'Near-black field, an oversized ghost word behind the composition, one heavy display line over a bracketed subtitle, registration marks and a dot-matrix texture on one flank.',
  defaults: {
    title: '把复杂讲清楚',
    kicker: 'DESIGN SYSTEM / 2026',
    subtitle: '一句话说明这场演讲要解决什么',
    meta: ['1280 x 720', '16:9', 'DECK 01'],
    index: '01',
    ghost: 'CONTING',
    accent: '#ffd83d',
    ink: '#f4f4f2',
    paper: '#0b0d10',
    font_display: 'MiSans',
    font_body: 'Noto Sans SC',
    seed: 17,
    texture: 'dots',
  },
  render(spec) {
    const accent = spec.accent ?? '#ffd83d'
    const ink = spec.ink ?? '#f4f4f2'
    const paper = spec.paper ?? '#0b0d10'
    const display = spec.font_display ?? 'MiSans'
    const body = spec.font_body ?? 'Noto Sans SC'
    const seed = spec.seed ?? 17
    const ghost = spec.ghost ?? (spec.title.length > 0 ? spec.title.slice(0, 8) : 'DECK')
    const ghostSize = fitFontSize(ghost, 1240, 260)
    const decor = textureBody(spec.texture ?? 'dots', WIDTH, HEIGHT, accent, seed, { spacing: 18, size_min: 0.6, size_max: 3.4, mode: 'radial', reverse: 'yes' })
      + '<rect x="0" y="0" width="' + WIDTH + '" height="' + HEIGHT + '" fill="none" stroke="' + ink + '" stroke-opacity="0.12" stroke-width="2"/>'
      + cornerMarks(ink, 26, 2, 40)
      + '<rect x="72" y="556" width="120" height="8" fill="' + accent + '"/>'
    return '<section class="ppt-slide" data-page="1" style="position:relative;width:' + WIDTH + 'px;height:' + HEIGHT
      + 'px;overflow:hidden;background-color:' + escapeAttribute(paper) + ';box-sizing:border-box">'
      + leafSvg('cover-decor', decor, 'z-index:0')
      + text('cover-ghost', ghost,
        'left:0;top:0;width:1240px;font-family:' + escapeAttribute(display) + ';font-size:' + ghostSize + 'px;line-height:1;font-weight:700;'
        + 'letter-spacing:-6px;color:' + ink + ';opacity:0.07;white-space:nowrap;z-index:1')
      + text('cover-index', spec.index ?? '01',
        'right:72px;top:96px;font-family:' + escapeAttribute(display) + ';font-size:132px;line-height:1;font-weight:700;'
        + 'letter-spacing:-4px;color:' + accent + ';opacity:0.9;z-index:2')
      + text('cover-kicker', spec.kicker ?? '',
        'left:72px;top:64px;font-family:' + escapeAttribute(body) + ';font-size:16px;line-height:1.5;letter-spacing:6px;'
        + 'color:' + ink + ';opacity:0.7;z-index:2')
      + text('cover-title', spec.title,
        'left:72px;bottom:196px;width:900px;font-family:' + escapeAttribute(display) + ';font-size:88px;line-height:1.08;'
        + 'font-weight:700;letter-spacing:-1px;color:' + ink + ';z-index:2')
      + text('cover-subtitle', spec.subtitle ?? '',
        'left:72px;bottom:120px;width:820px;font-family:' + escapeAttribute(body) + ';font-size:28px;line-height:1.4;'
        + 'color:' + accent + ';z-index:2')
      + text('cover-subtitle-mark', '[[', 'left:34px;bottom:132px;font-family:' + escapeAttribute(display) + ';font-size:28px;'
        + 'line-height:1;color:' + accent + ';opacity:0.5;z-index:2')
      + metaRow(spec.meta ?? [], ink, body)
      + '</section>'
  },
}

const scanSheet: CoverTemplate = {
  id: 'scan-sheet',
  name: '扫描纸封面',
  name_en: 'Scan sheet cover',
  tags: ['light', 'print', 'brutalist', 'technical'],
  description: 'Paper-white field, black display type, a half tick ring bleeding off one corner, a barcode strip and diagonal slashes; the high-contrast sheet of a technical report.',
  defaults: {
    title: '扫描式排版',
    kicker: 'TECHNICAL REPORT / NO.04',
    subtitle: '用一张纸讲完一个判断',
    meta: ['SHEET 01 / 04', 'REV 2026.03', 'SCALE 1:1'],
    index: '04',
    ghost: 'SPEC',
    accent: '#1c46ff',
    ink: '#101010',
    paper: '#f2f0ea',
    font_display: 'MiSans',
    font_body: 'Noto Sans SC',
    seed: 29,
    texture: 'ticks',
  },
  render(spec) {
    const accent = spec.accent ?? '#1c46ff'
    const ink = spec.ink ?? '#101010'
    const paper = spec.paper ?? '#f2f0ea'
    const display = spec.font_display ?? 'MiSans'
    const body = spec.font_body ?? 'Noto Sans SC'
    const seed = spec.seed ?? 29
    const ring = textureBody(spec.texture ?? 'ticks', 760, 760, ink, seed, {
      count: 240, radius: 330, length: 46, align: 'outer', arc: 270, rotation: 20, stroke: 1.6, major_interval: 12, major_scale: 2.2,
    })
    const bars = textureBody('spectrum', 300, 88, ink, seed + 3, { count: 42, bar_width: 3, gap: 4, min_height: 0.3, max_height: 1 })
    const decor = '<g transform="translate(940 -60)">' + ring + '</g>'
      + '<g transform="translate(908 556)">' + bars + '</g>'
      + '<path d="M 0 720 L 0 624 L 96 720 Z" fill="' + accent + '"/>'
      + '<rect x="0" y="0" width="10" height="720" fill="' + ink + '"/>'
      + '<path d="M 72 152 L 1180 152" stroke="' + ink + '" stroke-width="2"/>'
    return '<section class="ppt-slide" data-page="1" style="position:relative;width:' + WIDTH + 'px;height:' + HEIGHT
      + 'px;overflow:hidden;background-color:' + escapeAttribute(paper) + ';box-sizing:border-box">'
      + leafSvg('cover-decor', decor, 'z-index:0')
      + text('cover-kicker', spec.kicker ?? '',
        'left:120px;top:96px;font-family:' + escapeAttribute(body) + ';font-size:16px;line-height:1.5;letter-spacing:5px;'
        + 'color:' + ink + ';z-index:2')
      + text('cover-index', spec.index ?? '04',
        'right:72px;top:56px;font-family:' + escapeAttribute(display) + ';font-size:80px;line-height:1;font-weight:700;'
        + 'color:' + ink + ';z-index:2')
      + text('cover-title', spec.title,
        'left:120px;top:236px;width:760px;font-family:' + escapeAttribute(display) + ';font-size:104px;line-height:1.04;'
        + 'font-weight:700;letter-spacing:-2px;color:' + ink + ';z-index:2')
      + text('cover-subtitle', spec.subtitle ?? '',
        'left:120px;top:404px;width:600px;font-family:' + escapeAttribute(body) + ';font-size:26px;line-height:1.5;'
        + 'color:' + ink + ';opacity:0.72;z-index:2')
      + text('cover-mark', '//', 'left:120px;top:500px;font-family:' + escapeAttribute(display) + ';font-size:34px;'
        + 'line-height:1;color:' + accent + ';z-index:2')
      + metaRow(spec.meta ?? [], ink, body)
      + '</section>'
  },
}

const hudField: CoverTemplate = {
  id: 'hud-field',
  name: '仪表场封面',
  name_en: 'Instrument field cover',
  tags: ['dark', 'hud', 'data', 'tech'],
  description: 'Ink-blue field with a square grid, concentric rings anchored to the right edge, a spectrum strip along the baseline and a cyan accent; built for data and engineering decks.',
  defaults: {
    title: '数据在这里变成判断',
    kicker: 'SYSTEM BRIEFING / V2.1',
    subtitle: '从指标到行动的三步',
    meta: ['LIVE', '24 H', 'SOURCE: INTERNAL'],
    index: 'V2',
    ghost: 'OPS',
    accent: '#35e0ff',
    ink: '#e9f4ff',
    paper: '#061019',
    font_display: 'MiSans',
    font_body: 'Noto Sans SC',
    seed: 41,
    texture: 'grid',
  },
  render(spec) {
    const accent = spec.accent ?? '#35e0ff'
    const ink = spec.ink ?? '#e9f4ff'
    const paper = spec.paper ?? '#061019'
    const display = spec.font_display ?? 'MiSans'
    const body = spec.font_body ?? 'Noto Sans SC'
    const seed = spec.seed ?? 41
    const ghost = spec.ghost ?? 'OPS'
    const ghostSize = fitFontSize(ghost, 460, 180)
    const field = textureBody(spec.texture ?? 'grid', WIDTH, HEIGHT, accent, seed, { spacing: 64, major: 4, stroke: 0.6, major_stroke: 1.2 })
    const rings = textureBody('concentric', 660, 660, accent, seed, { count: 22, min_radius: 120, max_radius: 520, min_stroke: 9, max_stroke: 0.8, arc: 360 })
    const strip = textureBody('spectrum', 560, 120, accent, seed + 5, { count: 56, bar_width: 4, gap: 6, min_height: 0.1, max_height: 0.85 })
    const decor = field
      + '<g transform="translate(760 40)">' + rings + '</g>'
      + '<g transform="translate(72 566)">' + strip + '</g>'
      + cornerMarks(accent, 20, 2, 40)
    return '<section class="ppt-slide" data-page="1" style="position:relative;width:' + WIDTH + 'px;height:' + HEIGHT
      + 'px;overflow:hidden;background-color:' + escapeAttribute(paper) + ';box-sizing:border-box">'
      + leafSvg('cover-decor', decor, 'z-index:0;opacity:0.85')
      + text('cover-ghost', ghost,
        'left:790px;top:476px;width:450px;text-align:right;font-family:' + escapeAttribute(display) + ';font-size:' + ghostSize + 'px;line-height:1;font-weight:700;'
        + 'letter-spacing:-4px;color:' + ink + ';opacity:0.06;white-space:nowrap;z-index:1')
      + text('cover-kicker', spec.kicker ?? '',
        'left:72px;top:64px;font-family:' + escapeAttribute(body) + ';font-size:16px;line-height:1.5;letter-spacing:6px;'
        + 'color:' + accent + ';z-index:2')
      + text('cover-index', spec.index ?? 'V2',
        'right:72px;top:64px;font-family:' + escapeAttribute(body) + ';font-size:18px;line-height:1.4;letter-spacing:4px;'
        + 'color:' + ink + ';opacity:0.7;z-index:2')
      + text('cover-title', spec.title,
        'left:72px;top:214px;width:720px;font-family:' + escapeAttribute(display) + ';font-size:76px;line-height:1.12;'
        + 'font-weight:700;color:' + ink + ';z-index:2')
      + text('cover-subtitle', spec.subtitle ?? '',
        'left:72px;top:412px;width:640px;font-family:' + escapeAttribute(body) + ';font-size:26px;line-height:1.5;'
        + 'color:' + accent + ';z-index:2')
      + metaRow(spec.meta ?? [], ink, body)
      + '</section>'
  },
}

const catalogSerif: CoverTemplate = {
  id: 'catalog-serif',
  name: '图录衬线封面',
  name_en: 'Catalogue serif cover',
  tags: ['light', 'editorial', 'serif', 'calm'],
  description: 'Warm paper, a serif display line set against thin rules, a contour topography plate on the right half and a small-caps meta block; the quiet cover of a research or brand document.',
  defaults: {
    title: '一份可以读完的报告',
    kicker: 'FIELD NOTES / 2026',
    subtitle: '长文本的阅读节奏来自留白',
    meta: ['Catalogue 01', 'Edition 2026', '72 pp.'],
    index: '01',
    ghost: 'NOTES',
    accent: '#a63a28',
    ink: '#191714',
    paper: '#efe9dd',
    font_display: 'SortsMillGoudy',
    font_body: 'Noto Serif CJK SC',
    seed: 53,
    texture: 'contour',
  },
  render(spec) {
    const accent = spec.accent ?? '#a63a28'
    const ink = spec.ink ?? '#191714'
    const paper = spec.paper ?? '#efe9dd'
    const display = spec.font_display ?? 'SortsMillGoudy'
    const body = spec.font_body ?? 'Noto Serif CJK SC'
    const seed = spec.seed ?? 53
    const plate = textureBody(spec.texture ?? 'contour', 560, 720, ink, seed, { cells: 26, levels: 16, stroke: 0.9, octaves: 3, scale: 1.5 })
    const decor = '<g transform="translate(720 0)" opacity="0.55">' + plate + '</g>'
      + '<rect x="700" y="0" width="1" height="720" fill="' + ink + '" fill-opacity="0.25"/>'
      + '<rect x="72" y="150" width="140" height="3" fill="' + accent + '"/>'
      + '<rect x="72" y="640" width="1136" height="1" fill="' + ink + '" fill-opacity="0.3"/>'
    return '<section class="ppt-slide" data-page="1" style="position:relative;width:' + WIDTH + 'px;height:' + HEIGHT
      + 'px;overflow:hidden;background-color:' + escapeAttribute(paper) + ';box-sizing:border-box">'
      + leafSvg('cover-decor', decor, 'z-index:0')
      + text('cover-kicker', spec.kicker ?? '',
        'left:72px;top:96px;font-family:' + escapeAttribute(body) + ';font-size:15px;line-height:1.5;letter-spacing:5px;'
        + 'color:' + ink + ';opacity:0.7;z-index:2')
      + text('cover-title', spec.title,
        'left:72px;top:196px;width:560px;font-family:' + escapeAttribute(display) + ';font-size:84px;line-height:1.12;'
        + 'font-weight:400;color:' + ink + ';z-index:2')
      + text('cover-subtitle', spec.subtitle ?? '',
        'left:72px;top:432px;width:480px;font-family:' + escapeAttribute(body) + ';font-size:24px;line-height:1.6;'
        + 'color:' + ink + ';opacity:0.8;z-index:2')
      + text('cover-index', spec.index ?? '01',
        'left:72px;top:540px;font-family:' + escapeAttribute(display) + ';font-size:56px;line-height:1;color:' + accent + ';z-index:2')
      + metaRow(spec.meta ?? [], ink, body)
      + '</section>'
  },
}

export const COVER_TEMPLATES: readonly CoverTemplate[] = Object.freeze([ghostType, scanSheet, hudField, catalogSerif])

export function findCoverTemplate(id: string): CoverTemplate | undefined {
  const needle = id.trim().toLowerCase()
  return COVER_TEMPLATES.find(template => template.id.toLowerCase() === needle)
}

export function coverSpecWithDefaults(template: CoverTemplate, provided: Partial<CoverSpec> | undefined): CoverSpec {
  const merged: CoverSpec = { ...template.defaults, ...(provided ?? {}) }
  if (provided?.meta !== undefined) merged.meta = provided.meta
  return merged
}

/** Flatten a spec into plain JSON values so a catalogue entry can be handed to the model verbatim. */
function jsonSpec(spec: CoverSpec): Record<string, string | number | string[]> {
  const result: Record<string, string | number | string[]> = {}
  for (const [key, value] of Object.entries(spec)) {
    if (value === undefined) continue
    result[key] = Array.isArray(value) ? [...value] : value
  }
  return result
}

export function coverCatalogue(): Array<{
  id: string
  name: string
  name_en: string
  tags: string[]
  description: string
  defaults: Record<string, string | number | string[]>
}> {
  return COVER_TEMPLATES.map(template => ({
    id: template.id,
    name: template.name,
    name_en: template.name_en,
    tags: [...template.tags],
    description: template.description,
    defaults: jsonSpec(template.defaults),
  }))
}
