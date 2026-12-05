/**
 * Guide-based layout system.
 *
 * The deck contract used to treat geometry as a hard gate: a leaf outside the
 * 1280x720 frame failed the build, text that overflowed failed the build. That
 * turns the plugin into the designer. This module supplies the missing half of
 * the deal instead: an explicit reference frame (margins, columns, baseline,
 * bleed, optical zones, type ramp) plus an audit that reports drift without
 * blocking anything. The model decides whether to obey.
 */

export interface GuideZone {
  id: 'title' | 'visual' | 'body' | 'footer' | 'corner-tl' | 'corner-tr' | 'corner-bl' | 'corner-br'
  label: string
  x: number
  y: number
  width: number
  height: number
}

export interface GuideTypeRole {
  role: 'cover' | 'page-title' | 'section' | 'lead' | 'body' | 'caption' | 'metric' | 'code'
  size: number
  line_height: number
  weight: number
  letter_spacing: number
}

export interface GuideSpec {
  canvas: { width: number; height: number }
  margins: { x: number; y: number }
  safe: { x: number; y: number; width: number; height: number }
  bleed: number
  columns: { count: number; gutter: number; width: number }
  baseline: number
  zones: GuideZone[]
  type_ramp: GuideTypeRole[]
  z_bands: Array<{ name: string; z: number }>
  rules: string[]
}

export interface GuideOptions {
  columns?: number
  gutter?: number
  marginX?: number
  marginY?: number
  baseline?: number
  bleed?: number
  width?: number
  height?: number
}

export interface GuideBox {
  id: string
  x: number
  y: number
  width: number
  height: number
  kind?: string
}

export interface GuideFinding {
  id: string
  code: 'COLUMN_MISALIGNED' | 'BASELINE_DRIFT' | 'MARGIN_DRIFT' | 'USES_BLEED' | 'OUTSIDE_SAFE' | 'OUTSIDE_CANVAS'
  message: string
  delta: number
}

export interface GuideAudit {
  elements: number
  in_safe_area: number
  using_bleed: number
  outside_canvas: number
  findings: GuideFinding[]
  summary: string
}

const TYPE_RAMP: readonly GuideTypeRole[] = Object.freeze([
  { role: 'cover', size: 72, line_height: 1.1, weight: 700, letter_spacing: -0.5 },
  { role: 'page-title', size: 44, line_height: 1.2, weight: 700, letter_spacing: 0 },
  { role: 'section', size: 32, line_height: 1.25, weight: 600, letter_spacing: 0 },
  { role: 'lead', size: 26, line_height: 1.5, weight: 400, letter_spacing: 0 },
  { role: 'body', size: 24, line_height: 1.6, weight: 400, letter_spacing: 0 },
  { role: 'caption', size: 16, line_height: 1.5, weight: 400, letter_spacing: 0.5 },
  { role: 'metric', size: 88, line_height: 1, weight: 700, letter_spacing: -1 },
  { role: 'code', size: 17, line_height: 1.55, weight: 400, letter_spacing: 0 },
])

const Z_BANDS = Object.freeze([
  { name: 'background', z: 0 },
  { name: 'decoration', z: 1 },
  { name: 'content', z: 2 },
  { name: 'foreground', z: 3 },
])

function finiteOr(value: number | undefined, fallback: number): number {
  return value !== undefined && Number.isFinite(value) ? value : fallback
}

function clamp(value: number, min: number, max: number): number {
  return Math.min(Math.max(value, min), max)
}

export function buildGuideSpec(options: GuideOptions = {}): GuideSpec {
  const width = options.width !== undefined && options.width > 0 ? finiteOr(options.width, 1280) : 1280
  const height = options.height !== undefined && options.height > 0 ? finiteOr(options.height, 720) : 720
  const marginX = clamp(finiteOr(options.marginX, 72), 0, Math.max(0, (width - 1) / 2))
  const marginY = clamp(finiteOr(options.marginY, 64), 0, Math.max(0, (height - 1) / 2))
  const columns = clamp(Math.round(finiteOr(options.columns, 12)), 1, 24)
  const baseline = clamp(finiteOr(options.baseline, 8), 2, 32)
  const bleed = clamp(finiteOr(options.bleed, 24), 0, 120)
  const safeWidth = width - marginX * 2
  const safeHeight = height - marginY * 2
  // Fit the gutters to the frame without squeezing the columns to zero width.
  const maxGutter = columns === 1 ? 96 : Math.min(96, Math.max(0, (safeWidth - columns) / (columns - 1)))
  const gutter = clamp(finiteOr(options.gutter, 24), 0, maxGutter)
  const columnWidth = (safeWidth - gutter * (columns - 1)) / columns
  const zone = (id: GuideZone['id'], label: string, offset: number, size: number): GuideZone => {
    const y = clamp(offset, 0, safeHeight)
    return { id, label, x: marginX, y: marginY + y, width: safeWidth, height: clamp(size, 0, safeHeight - y) }
  }
  const cornerWidth = Math.min(40, width)
  const cornerHeight = Math.min(40, height)
  const zones: GuideZone[] = [
    zone('title', '标题区', 0, 120),
    zone('visual', '视觉锚区', 140, 300),
    zone('body', '正文区', 140, safeHeight - 200),
    zone('footer', '页脚元信息区', safeHeight - 24, 24),
    { id: 'corner-tl', label: '左上标记区', x: 0, y: 0, width: cornerWidth, height: cornerHeight },
    { id: 'corner-tr', label: '右上标记区', x: width - cornerWidth, y: 0, width: cornerWidth, height: cornerHeight },
    { id: 'corner-bl', label: '左下标记区', x: 0, y: height - cornerHeight, width: cornerWidth, height: cornerHeight },
    { id: 'corner-br', label: '右下标记区', x: width - cornerWidth, y: height - cornerHeight, width: cornerWidth, height: cornerHeight },
  ]
  return {
    canvas: { width, height },
    margins: { x: marginX, y: marginY },
    safe: { x: marginX, y: marginY, width: safeWidth, height: safeHeight },
    bleed,
    columns: { count: columns, gutter, width: columnWidth },
    baseline,
    zones,
    type_ramp: [...TYPE_RAMP],
    z_bands: [...Z_BANDS],
    rules: [
      '安全区之内的对齐由你决定；出血区（0..' + bleed + 'px 与外缘之外的 ' + bleed + 'px）专门留给越界装饰。',
      '文字叶子默认留在安全区内；标题、页码、角标可以压到出血，但不要压出画布外缘超过 ' + bleed + 'px。',
      '栏是参考不是轨道：跨栏、错栏、单栏满宽都合法，只要你能说出为什么。',
      '基线是 ' + baseline + 'px：正文与小字号落在基线上，大标题可以脱离基线做光学对齐。',
      'z 分层固定为 background(0) / decoration(1) / content(2) / foreground(3)，层级由 data-ppt-z 声明。',
    ],
  }
}

/** Convertible utilities use literal lengths; the guide values remain available in the plan. */
export function guideCss(spec: GuideSpec, selector = ':root'): string {
  const { canvas, safe, columns, baseline, bleed } = spec
  const scope = selector === ':root' ? '' : `:where(${selector}, :is(${selector}) *)`
  return [
    `/* Guide: canvas ${canvas.width} × ${canvas.height}px; margins ${safe.x} × ${safe.y}px; baseline ${baseline}px; gutter ${columns.gutter}px. */`,
    `${scope}.g-safe { position: absolute; left: ${safe.x}px; top: ${safe.y}px; width: ${safe.width}px; height: ${safe.height}px; }`,
    `${scope}.g-bleed { position: absolute; left: ${-bleed}px; top: ${-bleed}px; width: ${canvas.width + bleed * 2}px; height: ${canvas.height + bleed * 2}px; }`,
    ...[1, 2, 3, 4, 6, 8, 12].map(span => {
      const width = round(columns.width * span + columns.gutter * (span - 1))
      return `${scope}.g-col-${span} { width: ${width}px; }`
    }),
  ].join('\n')
}
function round(value: number): number {
  return Math.round(value * 100) / 100
}

/** Overlay markup drawn on top of a slide: safe area, columns, baseline, bleed frame. */
export function guideOverlaySvg(spec: GuideSpec, color = '#ff2d55'): string {
  const { canvas, safe, columns, baseline, bleed } = spec
  const lines: string[] = []
  lines.push('<rect x="' + safe.x + '" y="' + safe.y + '" width="' + round(safe.width) + '" height="' + round(safe.height)
    + '" fill="none" stroke="' + color + '" stroke-opacity="0.55" stroke-width="1" stroke-dasharray="6 6"/>')
  lines.push('<rect x="' + (-bleed) + '" y="' + (-bleed) + '" width="' + (canvas.width + bleed * 2) + '" height="' + (canvas.height + bleed * 2)
    + '" fill="none" stroke="' + color + '" stroke-opacity="0.35" stroke-width="1"/>')
  for (let index = 0; index <= columns.count; index += 1) {
    const x = index === columns.count ? safe.x + safe.width
      : safe.x + index * (columns.width + columns.gutter) - (index === 0 ? 0 : columns.gutter / 2)
    lines.push('<line x1="' + round(x) + '" y1="' + safe.y + '" x2="' + round(x) + '" y2="' + round(safe.y + safe.height)
      + '" stroke="' + color + '" stroke-opacity="0.18" stroke-width="1"/>')
  }
  const baselineStep = baseline * 4
  if (Number.isFinite(baselineStep) && baselineStep > 0) {
    // Thin exceptionally tall overlays instead of generating an unbounded SVG.
    const step = Math.max(1, Math.ceil(safe.height / baselineStep / 2048)) * baselineStep
    const count = Math.floor(safe.height / step)
    for (let index = 0; index <= count; index += 1) {
      const y = round(safe.y + index * step)
      lines.push('<line x1="' + safe.x + '" y1="' + y + '" x2="' + round(safe.x + safe.width) + '" y2="' + y
        + '" stroke="' + color + '" stroke-opacity="0.12" stroke-width="1"/>')
    }
  }
  return lines.join('')
}

function nearestColumnEdge(spec: GuideSpec, x: number, trailing: boolean): { column: number; drift: number } {
  const start = spec.safe.x + (trailing ? spec.columns.width : 0)
  const step = spec.columns.width + spec.columns.gutter
  const index = clamp(Math.round((x - start) / step), 0, spec.columns.count - 1)
  return { column: index + 1, drift: Math.abs(x - (start + step * index)) }
}

/**
 * Measure how a set of leaf boxes sits against the guide frame. This is an
 * observation, not a gate: every finding carries a delta so the author can
 * decide whether the drift is intentional.
 */
export function auditLayout(spec: GuideSpec, boxes: readonly GuideBox[], tolerance = 2): GuideAudit {
  const findings: GuideFinding[] = []
  let inSafe = 0
  let bleedUse = 0
  let outsideCanvas = 0
  for (const box of boxes) {
    const right = box.x + box.width
    const bottom = box.y + box.height
    const insideSafe = box.x >= spec.safe.x - tolerance && box.y >= spec.safe.y - tolerance
      && right <= spec.safe.x + spec.safe.width + tolerance && bottom <= spec.safe.y + spec.safe.height + tolerance
    if (insideSafe) inSafe += 1
    if (box.x < 0 || box.y < 0 || right > spec.canvas.width || bottom > spec.canvas.height) {
      bleedUse += 1
      if (box.x < -spec.bleed || box.y < -spec.bleed || right > spec.canvas.width + spec.bleed || bottom > spec.canvas.height + spec.bleed) {
        outsideCanvas += 1
        findings.push({ id: box.id, code: 'OUTSIDE_CANVAS', message: '超出出血边界 ' + spec.bleed + 'px', delta: Math.max(-box.x, -box.y, right - spec.canvas.width, bottom - spec.canvas.height) })
      } else {
        findings.push({ id: box.id, code: 'USES_BLEED', message: '使用出血区（合法，用于满幅与越界装饰）', delta: 0 })
      }
    }
    // A horizontally contained box may be off-grid regardless of its vertical position.
    // Layouts that deliberately extend beyond the safe width have separate bleed observations.
    if (box.x >= spec.safe.x - tolerance && right <= spec.safe.x + spec.safe.width + tolerance) {
      const leftEdge = nearestColumnEdge(spec, box.x, false)
      const rightEdge = nearestColumnEdge(spec, right, true)
      const trailing = rightEdge.drift > leftEdge.drift
      const { column, drift } = trailing ? rightEdge : leftEdge
      if (drift > tolerance) {
        findings.push({ id: box.id, code: 'COLUMN_MISALIGNED', message: (trailing ? '右边未落在第 ' : '左边未落在第 ') + column + ' 栏（偏差 ' + round(drift) + 'px）', delta: round(drift) })
      }
    }
    if (box.kind === 'text' && Number.isFinite(spec.baseline) && spec.baseline > 0) {
      const remainder = Math.abs((box.y - spec.safe.y) % spec.baseline)
      const drift = Math.min(remainder, spec.baseline - remainder)
      if (drift > 1) {
        findings.push({ id: box.id, code: 'BASELINE_DRIFT', message: '上缘偏离最近基线 ' + round(drift) + 'px', delta: round(drift) })
      }
    }
    if (box.kind === 'text' && insideSafe) {
      const leftDrift = Math.abs(box.x - spec.safe.x)
      const rightDrift = Math.abs(right - (spec.safe.x + spec.safe.width))
      const drift = Math.min(leftDrift, rightDrift)
      if (drift > tolerance && drift < 200) {
        findings.push({ id: box.id, code: 'MARGIN_DRIFT', message: '文本未贴齐页边距（偏差 ' + round(drift) + 'px）', delta: round(drift) })
      }
    }
  }
  const summary = boxes.length + ' 个元素：' + inSafe + ' 个在安全区内，' + bleedUse + ' 个使用出血，'
    + outsideCanvas + ' 个超出出血边界，' + findings.length + ' 条观察（不阻断生成）'
  return { elements: boxes.length, in_safe_area: inSafe, using_bleed: bleedUse, outside_canvas: outsideCanvas, findings, summary }
}
