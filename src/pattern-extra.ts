/**
 * The second wave of rahoo.online asset generators: sunburst rays, nested
 * polygons, symbol fields, ring arrays, Y2K rings, HUD arcs, the noise-driven
 * polygon grid and the full barcode tool.
 *
 * They live in their own module because each one carries a specific geometry
 * vocabulary; the registry in pattern.ts merges them into one catalogue so the
 * PPT visual tool keeps a single surface.
 */

import type { PatternGenerator, PatternRequest, PatternValue } from './pattern.ts'
import { fbm2 } from './noise.ts'

// Local copies of the tiny formatting helpers: importing them from pattern.ts
// would create a runtime cycle (pattern.ts imports this module's registry).
function fmt(value: number): string {
  if (!Number.isFinite(value)) return '0'
  const rounded = Math.round(value * 100) / 100
  return Object.is(rounded, -0) ? '0' : String(rounded)
}

function scaleOf(request: PatternRequest): number {
  return Math.max(1, Math.min(request.width, request.height)) / 1000
}

function clamp(value: number, min: number, max: number): number {
  return value < min ? min : value > max ? max : value
}

function readNumber(request: PatternRequest, key: string, fallback: number): number {
  const value = request.values[key]
  if (typeof value === 'number' && Number.isFinite(value)) return value
  if (typeof value === 'string' && value.trim() !== '') {
    const parsed = Number(value)
    if (Number.isFinite(parsed)) return parsed
  }
  return fallback
}

function readChoice<T extends string>(request: PatternRequest, key: string, fallback: T, choices: readonly T[]): T {
  const value = request.values[key]
  return typeof value === 'string' && (choices as readonly string[]).includes(value) ? value as T : fallback
}

function random(seed: number): () => number {
  let state = (seed >>> 0) || 0x9e3779b9
  return () => {
    state = (state + 0x6d2b79f5) >>> 0
    let t = state
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

function strokeAttributes(color: string, width: number, extra = ''): string {
  return 'fill="none" stroke="' + color + '" stroke-width="' + fmt(width) + '"' + extra
}

function wrapSvg(width: number, height: number, body: string): string {
  return '<svg xmlns="http://www.w3.org/2000/svg" width="' + fmt(width) + '" height="' + fmt(height)
    + '" viewBox="0 0 ' + fmt(width) + ' ' + fmt(height) + '">' + body + '</svg>'
}

function center(request: PatternRequest): { cx: number; cy: number } {
  return { cx: request.width / 2, cy: request.height / 2 }
}

function polygonPoints(cx: number, cy: number, radius: number, sides: number, rotation: number): string {
  const points: string[] = []
  for (let corner = 0; corner < sides; corner += 1) {
    const angle = rotation + corner * Math.PI * 2 / sides
    points.push(fmt(cx + radius * Math.cos(angle)) + ',' + fmt(cy + radius * Math.sin(angle)))
  }
  return points.join(' ')
}

const rays: PatternGenerator = {
  id: 'rays',
  name: '射线',
  name_en: 'Sunburst rays',
  tags: ['rays', 'speed', 'focus', 'loud'],
  description: 'Rays leaving a centre: even widths, a fixed angular step, seeded random angles, or clustered speed lines; tips can be butted, rounded or sharp, with an optional radial fade.',
  params: {
    mode: { kind: 'choice', label: '射线模式', default: 'equal', choices: ['equal', 'fixed', 'random', 'speed'] },
    count: { kind: 'number', label: '射线数量', default: 60, min: 4, max: 400, step: 1 },
    inner_radius: { kind: 'number', label: '内半径', default: 40, min: 0, max: 900, step: 1 },
    outer_radius: { kind: 'number', label: '外半径', default: 380, min: 20, max: 1200, step: 1 },
    angle_step: { kind: 'number', label: '固定角度', default: 6, min: 0.5, max: 60, step: 0.5 },
    jitter: { kind: 'number', label: '随机长度', default: 0.2, min: 0, max: 1, step: 0.01 },
    stroke: { kind: 'number', label: '射线粗细', default: 5, min: 0.5, max: 40, step: 0.5 },
    tip: { kind: 'choice', label: '射线末端', default: 'butt', choices: ['butt', 'round', 'sharp'] },
    fade: { kind: 'choice', label: '环形渐变', default: 'no', choices: ['no', 'yes'] },
    seed: { kind: 'number', label: '随机种子', default: 13, min: 1, max: 9999, step: 1 },
  },
  render(request) {
    const unit = scaleOf(request)
    const { cx, cy } = center(request)
    const mode = readChoice(request, 'mode', 'equal', ['equal', 'fixed', 'random', 'speed'] as const)
    const count = clamp(Math.round(readNumber(request, 'count', 60)), 4, 400)
    const inner = readNumber(request, 'inner_radius', 40) * unit
    const outer = readNumber(request, 'outer_radius', 380) * unit
    const step = readNumber(request, 'angle_step', 6) * Math.PI / 180
    const jitter = readNumber(request, 'jitter', 0.2)
    const stroke = clamp(readNumber(request, 'stroke', 5) * unit, 0.4, 80)
    const tip = readChoice(request, 'tip', 'butt', ['butt', 'round', 'sharp'] as const)
    const fade = readChoice(request, 'fade', 'no', ['no', 'yes'] as const) === 'yes'
    const next = random(Math.round(readNumber(request, 'seed', 13)))
    const angles: number[] = []
    for (let index = 0; index < count; index += 1) {
      if (mode === 'equal') angles.push(index * Math.PI * 2 / count)
      else if (mode === 'fixed') angles.push(index * step)
      else if (mode === 'random') angles.push(next() * Math.PI * 2)
      else angles.push(index * Math.PI * 2 / count + (next() - 0.5) * 0.25)
    }
    if (mode === 'random' || mode === 'speed') angles.sort((a, b) => a - b)
    const gradientId = 'ray-fade'
    const paint = fade ? 'url(#' + gradientId + ')' : request.color
    const parts: string[] = []
    if (fade) {
      parts.push('<defs><radialGradient id="' + gradientId + '" gradientUnits="userSpaceOnUse" cx="' + fmt(cx) + '" cy="' + fmt(cy)
        + '" r="' + fmt(Math.max(1, outer)) + '"><stop offset="0" stop-color="' + request.color + '" stop-opacity="0.15"/>'
        + '<stop offset="1" stop-color="' + request.color + '" stop-opacity="1"/></radialGradient></defs>')
    }
    for (const angleBase of angles) {
      const angle = angleBase + (mode === 'speed' ? (next() - 0.5) * 0.04 : 0)
      const reach = mode === 'speed'
        ? inner + (outer - inner) * (0.45 + next() * 0.55)
        : outer * (1 - jitter * next())
      const x0 = cx + inner * Math.cos(angle)
      const y0 = cy + inner * Math.sin(angle)
      const x1 = cx + reach * Math.cos(angle)
      const y1 = cy + reach * Math.sin(angle)
      if (tip === 'sharp') {
        const half = stroke / 2
        const nx = -Math.sin(angle) * half
        const ny = Math.cos(angle) * half
        parts.push('<polygon points="' + fmt(x0 + nx) + ',' + fmt(y0 + ny) + ' ' + fmt(x0 - nx) + ',' + fmt(y0 - ny)
          + ' ' + fmt(x1) + ',' + fmt(y1) + '" fill="' + paint + '"/>')
      } else {
        parts.push('<line x1="' + fmt(x0) + '" y1="' + fmt(y0) + '" x2="' + fmt(x1) + '" y2="' + fmt(y1) + '" '
          + strokeAttributes(paint, stroke, tip === 'round' ? ' stroke-linecap="round"' : '') + '/>')
      }
    }
    return wrapSvg(request.width, request.height, parts.join(''))
  },
}

const nestedPolygons: PatternGenerator = {
  id: 'nestedPolygons',
  name: '嵌套图形',
  name_en: 'Nested polygons',
  tags: ['geometry', 'radial', 'gradient', 'focus'],
  description: 'Polygons nested ring by ring with a radius step and a per-ring rotation step, stroked in one colour or in a gradient from the outer to the inner ring.',
  params: {
    sides: { kind: 'number', label: '边数', default: 6, min: 3, max: 16, step: 1 },
    max_radius: { kind: 'number', label: '最大外接圆半径', default: 420, min: 40, max: 1200, step: 5 },
    radius_step: { kind: 'number', label: '半径步差', default: 34, min: 1, max: 300, step: 1 },
    rings: { kind: 'number', label: '嵌套圈数', default: 9, min: 1, max: 80, step: 1 },
    rotation_step: { kind: 'number', label: '旋转角度步差', default: 9, min: 0, max: 90, step: 0.5 },
    stroke: { kind: 'number', label: '描边宽度', default: 2, min: 0.2, max: 20, step: 0.1 },
    mode: { kind: 'choice', label: '描边颜色模式', default: 'gradient', choices: ['solid', 'gradient'] },
    color2: { kind: 'choice', label: '渐变终点色（内置调色）', default: 'lighter', choices: ['lighter', 'contrast'] },
  },
  render(request) {
    const unit = scaleOf(request)
    const { cx, cy } = center(request)
    const sides = clamp(Math.round(readNumber(request, 'sides', 6)), 3, 16)
    const maxRadius = readNumber(request, 'max_radius', 420) * unit
    const radiusStep = readNumber(request, 'radius_step', 34) * unit
    const rings = clamp(Math.round(readNumber(request, 'rings', 9)), 1, 80)
    const rotationStep = readNumber(request, 'rotation_step', 9) * Math.PI / 180
    const stroke = clamp(readNumber(request, 'stroke', 2) * unit, 0.2, 40)
    const mode = readChoice(request, 'mode', 'gradient', ['solid', 'gradient'] as const)
    const parts: string[] = []
    let paint = request.color
    if (mode === 'gradient') {
      const second = request.values.color2 === 'contrast' ? '#ffffff' : request.color
      const opacity = request.values.color2 === 'contrast' ? 1 : 0.25
      paint = 'url(#nested-stroke)'
      parts.push('<defs><linearGradient id="nested-stroke" gradientUnits="userSpaceOnUse" x1="' + fmt(cx - maxRadius) + '" y1="' + fmt(cy - maxRadius)
        + '" x2="' + fmt(cx + maxRadius) + '" y2="' + fmt(cy + maxRadius) + '">'
        + '<stop offset="0" stop-color="' + request.color + '"/>'
        + '<stop offset="1" stop-color="' + second + '" stop-opacity="' + opacity + '"/></linearGradient></defs>')
    }
    for (let ring = 0; ring < rings; ring += 1) {
      const radius = maxRadius - ring * radiusStep
      if (radius <= 1) break
      parts.push('<polygon points="' + polygonPoints(cx, cy, radius, sides, ring * rotationStep) + '" '
        + strokeAttributes(paint, stroke, ' stroke-linejoin="round"') + '/>')
    }
    return wrapSvg(request.width, request.height, parts.join(''))
  },
}

const GLYPHS: Record<string, string> = {
  arrow: 'M 12 50 L 74 50 M 54 26 L 78 50 L 54 74',
  slash: 'M 22 80 L 78 20',
  dblslash: 'M 14 80 L 50 20 M 42 80 L 78 20',
  chevron: 'M 20 22 L 58 50 L 20 78',
  bracket: 'M 70 16 L 26 16 L 26 84 L 70 84',
  cross: 'M 50 16 L 50 84 M 16 50 L 84 50',
  star: 'M 50 12 L 61 39 L 90 40 L 67 58 L 75 86 L 50 69 L 25 86 L 33 58 L 10 40 L 39 39 Z',
}

const normalShape: PatternGenerator = {
  id: 'normalShape',
  name: '常见图形',
  name_en: 'Symbol field',
  tags: ['symbol', 'arrow', 'marker', 'wayfinding'],
  description: 'A row or field of stock symbols (arrow, slashes, chevron, bracket, cross, star) laid out flat, burst from the centre, converging, or cycling along a wave.',
  params: {
    glyph: { kind: 'choice', label: '图形', default: 'arrow', choices: ['arrow', 'slash', 'dblslash', 'chevron', 'bracket', 'cross', 'star'] },
    count: { kind: 'number', label: '数量', default: 7, min: 1, max: 60, step: 1 },
    size: { kind: 'number', label: '图形尺寸', default: 90, min: 10, max: 400, step: 1 },
    gap: { kind: 'number', label: '间距', default: 46, min: 0, max: 300, step: 1 },
    mode: { kind: 'choice', label: '排列模式', default: 'default', choices: ['default', 'burst', 'focus', 'cycle'] },
    stroke: { kind: 'number', label: '线宽', default: 6, min: 0.5, max: 30, step: 0.5 },
    color2: { kind: 'choice', label: '描边', default: 'solid', choices: ['solid', 'fade'] },
  },
  render(request) {
    const unit = scaleOf(request)
    const { cx, cy } = center(request)
    const glyph = readChoice(request, 'glyph', 'arrow', ['arrow', 'slash', 'dblslash', 'chevron', 'bracket', 'cross', 'star'] as const)
    const count = clamp(Math.round(readNumber(request, 'count', 7)), 1, 60)
    const size = clamp(readNumber(request, 'size', 90) * unit, 8, 500)
    const gap = readNumber(request, 'gap', 46) * unit
    const mode = readChoice(request, 'mode', 'default', ['default', 'burst', 'focus', 'cycle'] as const)
    const stroke = clamp(readNumber(request, 'stroke', 6) * unit, 0.4, 40)
    const fadeMode = readChoice(request, 'color2', 'solid', ['solid', 'fade'] as const) === 'fade'
    const path = GLYPHS[glyph]!
    const parts: string[] = []
    for (let index = 0; index < count; index += 1) {
      let x = 0
      let y = 0
      let angle = 0
      let scale = size / 100
      const t = count === 1 ? 0 : index / (count - 1)
      if (mode === 'default') {
        x = cx + (index - (count - 1) / 2) * (size + gap)
        y = cy
      } else if (mode === 'burst') {
        const theta = t * Math.PI * 2
        const radius = size * 1.6 + gap
        x = cx + radius * Math.cos(theta) - size / 2
        y = cy + radius * Math.sin(theta) - size / 2
        angle = theta * 180 / Math.PI + 90
      } else if (mode === 'focus') {
        const theta = t * Math.PI * 2
        const radius = size * 1.6 + gap
        x = cx + radius * Math.cos(theta) - size / 2
        y = cy + radius * Math.sin(theta) - size / 2
        angle = theta * 180 / Math.PI - 90
        scale = (size / 100) * (0.55 + 0.45 * t)
      } else {
        x = (index + 0.5) * (request.width / count) - size / 2
        y = cy + Math.sin(t * Math.PI * 2) * Math.min(140, request.height * 0.2) - size / 2
      }
      const opacity = fadeMode ? 1 - 0.75 * t : 1
      parts.push('<g transform="translate(' + fmt(x) + ' ' + fmt(y) + ') rotate(' + fmt(angle) + ' ' + fmt(size / 2) + ' ' + fmt(size / 2)
        + ') scale(' + fmt(scale) + ')" opacity="' + fmt(Math.max(0.08, opacity)) + '">'
        + '<path d="' + path + '" fill="none" stroke="' + request.color + '" stroke-width="' + fmt(stroke / Math.max(0.2, scale))
        + '" stroke-linecap="round" stroke-linejoin="round"/></g>')
    }
    return wrapSvg(request.width, request.height, parts.join(''))
  },
}

const SHAPES: Record<string, (x: number, y: number, r: number) => string> = {
  circle: (x, y, r) => '<circle cx="' + fmt(x) + '" cy="' + fmt(y) + '" r="' + fmt(r) + '" fill="' + '@"/>',
  square: (x, y, r) => '<rect x="' + fmt(x - r) + '" y="' + fmt(y - r) + '" width="' + fmt(r * 2) + '" height="' + fmt(r * 2) + '" fill="@"/>',
  hexagon: (x, y, r) => '<polygon points="' + polygonPoints(x, y, r, 6, -Math.PI / 2) + '" fill="@"/>',
}

const ringArray: PatternGenerator = {
  id: 'ringArray',
  name: '环形排列',
  name_en: 'Ring array',
  tags: ['radial', 'array', 'ornament', 'system'],
  description: 'Shapes placed on a circle or a spiral: size ramp, angular pitch, per-item rotation toward the outside or the tangent, and a fade from first to last.',
  params: {
    shape: { kind: 'choice', label: '图形形状', default: 'circle', choices: ['circle', 'square', 'triangle', 'diamond', 'star', 'hexagon'] },
    count: { kind: 'number', label: '数量', default: 24, min: 1, max: 200, step: 1 },
    radius: { kind: 'number', label: '环形半径', default: 300, min: 10, max: 900, step: 1 },
    size: { kind: 'number', label: '图形大小', default: 18, min: 1, max: 120, step: 1 },
    size_step: { kind: 'number', label: '大小步差', default: 0, min: -20, max: 20, step: 0.5 },
    start_angle: { kind: 'number', label: '起始角度', default: 0, min: 0, max: 360, step: 1 },
    arc: { kind: 'number', label: '夹角', default: 360, min: 1, max: 360, step: 1 },
    radius_step: { kind: 'number', label: '半径步差', default: 0, min: -20, max: 20, step: 0.5 },
    rotation: { kind: 'choice', label: '图形旋转', default: 'outward', choices: ['outward', 'tangent', 'fixed'] },
    rotate_step: { kind: 'number', label: '固定旋转角', default: 0, min: 0, max: 360, step: 1 },
    fade: { kind: 'choice', label: '首尾渐变', default: 'no', choices: ['no', 'yes'] },
  },
  render(request) {
    const unit = scaleOf(request)
    const { cx, cy } = center(request)
    const shape = readChoice(request, 'shape', 'circle', ['circle', 'square', 'triangle', 'diamond', 'star', 'hexagon'] as const)
    const count = clamp(Math.round(readNumber(request, 'count', 24)), 1, 200)
    const radius = readNumber(request, 'radius', 300) * unit
    const size = readNumber(request, 'size', 18) * unit
    const sizeStep = readNumber(request, 'size_step', 0) * unit
    const start = readNumber(request, 'start_angle', 0) * Math.PI / 180
    const arc = readNumber(request, 'arc', 360) * Math.PI / 180
    const radiusStep = readNumber(request, 'radius_step', 0) * unit
    const rotationMode = readChoice(request, 'rotation', 'outward', ['outward', 'tangent', 'fixed'] as const)
    const rotateStep = readNumber(request, 'rotate_step', 0) * Math.PI / 180
    const fade = readChoice(request, 'fade', 'no', ['no', 'yes'] as const) === 'yes'
    const parts: string[] = []
    for (let index = 0; index < count; index += 1) {
      const t = arc >= Math.PI * 2 ? index / count : (count === 1 ? 0 : index / (count - 1))
      const angle = start + t * arc
      const ringRadius = radius + index * radiusStep
      const x = cx + ringRadius * Math.cos(angle)
      const y = cy + ringRadius * Math.sin(angle)
      const itemSize = Math.max(0.5, size + index * sizeStep)
      const rotation = rotationMode === 'outward' ? angle : rotationMode === 'tangent' ? angle + Math.PI / 2 : index * rotateStep
      const opacity = fade ? Math.max(0.08, 1 - 0.8 * t) : 1
      let body: string
      if (shape === 'circle' || shape === 'square' || shape === 'hexagon') {
        body = SHAPES[shape]!(x, y, itemSize).replace('@', request.color)
      } else {
        const sides = shape === 'triangle' ? 3 : shape === 'diamond' ? 4 : 10
        const points = shape === 'star'
          ? (() => {
            const result: string[] = []
            for (let spike = 0; spike < 10; spike += 1) {
              const r = spike % 2 === 0 ? itemSize : itemSize * 0.45
              const theta = -Math.PI / 2 + spike * Math.PI / 5
              result.push(fmt(x + r * Math.cos(theta)) + ',' + fmt(y + r * Math.sin(theta)))
            }
            return result.join(' ')
          })()
          : polygonPoints(x, y, itemSize, sides, -Math.PI / 2)
        body = '<polygon points="' + points + '" fill="' + request.color + '"'
          + (shape === 'diamond' ? ' transform="rotate(' + fmt(rotation * 180 / Math.PI) + ' ' + fmt(x) + ' ' + fmt(y) + ')"' : '') + '/>'
      }
      parts.push('<g opacity="' + fmt(opacity) + '">' + body + '</g>')
    }
    return wrapSvg(request.width, request.height, parts.join(''))
  },
}

function starPath(cx: number, cy: number, size: number, rotation: number): string {
  const points: string[] = []
  for (let spike = 0; spike < 8; spike += 1) {
    const r = spike % 2 === 0 ? size : size * 0.18
    const theta = rotation - Math.PI / 2 + spike * Math.PI / 4
    points.push(fmt(cx + r * Math.cos(theta)) + ',' + fmt(cy + r * Math.sin(theta)))
  }
  return points.join(' ')
}

const y2kRing: PatternGenerator = {
  id: 'y2kRing',
  name: '星环',
  name_en: 'Y2K star ring',
  tags: ['y2k', 'ring', 'ornament', 'playful'],
  description: 'A tilted elliptical orbit carrying four-point stars and optional satellite dots: the chrome-era ring used as a frame or a section marker.',
  params: {
    rx: { kind: 'number', label: '长半轴', default: 380, min: 40, max: 900, step: 2 },
    ry: { kind: 'number', label: '短半轴', default: 190, min: 20, max: 700, step: 2 },
    tilt: { kind: 'number', label: '倾斜角度', default: -16, min: -90, max: 90, step: 1 },
    stroke: { kind: 'number', label: '描边宽度', default: 2, min: 0.2, max: 16, step: 0.2 },
    dash: { kind: 'number', label: '虚线间隔', default: 0, min: 0, max: 40, step: 1 },
    stars: { kind: 'number', label: '星点数量', default: 4, min: 0, max: 24, step: 1 },
    star_size: { kind: 'number', label: '四芒星尺寸', default: 46, min: 4, max: 200, step: 1 },
    star_rotation: { kind: 'number', label: '星旋转角度', default: 0, min: 0, max: 90, step: 1 },
    satellites: { kind: 'number', label: '卫星数量', default: 0, min: 0, max: 12, step: 1 },
    satellite_distance: { kind: 'number', label: '卫星距离', default: 54, min: 0, max: 300, step: 1 },
    satellite_scale: { kind: 'number', label: '卫星缩放', default: 0.3, min: 0.05, max: 1, step: 0.05 },
  },
  render(request) {
    const unit = scaleOf(request)
    const { cx, cy } = center(request)
    const rx = readNumber(request, 'rx', 380) * unit
    const ry = readNumber(request, 'ry', 190) * unit
    const tilt = readNumber(request, 'tilt', -16)
    const stroke = clamp(readNumber(request, 'stroke', 2) * unit, 0.2, 40)
    const dash = readNumber(request, 'dash', 0) * unit
    const stars = clamp(Math.round(readNumber(request, 'stars', 4)), 0, 24)
    const starSize = readNumber(request, 'star_size', 46) * unit
    const starRotation = readNumber(request, 'star_rotation', 0) * Math.PI / 180
    const satellites = clamp(Math.round(readNumber(request, 'satellites', 0)), 0, 12)
    const satelliteDistance = readNumber(request, 'satellite_distance', 54) * unit
    const satelliteScale = clamp(readNumber(request, 'satellite_scale', 0.3), 0.05, 1)
    const parts: string[] = []
    const dashAttribute = dash > 0 ? ' stroke-dasharray="' + fmt(dash) + ' ' + fmt(dash) + '"' : ''
    parts.push('<g transform="rotate(' + fmt(tilt) + ' ' + fmt(cx) + ' ' + fmt(cy) + ')">')
    parts.push('<ellipse cx="' + fmt(cx) + '" cy="' + fmt(cy) + '" rx="' + fmt(rx) + '" ry="' + fmt(ry) + '" '
      + strokeAttributes(request.color, stroke, dashAttribute) + '/>')
    for (let index = 0; index < stars; index += 1) {
      const angle = index * Math.PI * 2 / Math.max(1, stars)
      const x = cx + rx * Math.cos(angle)
      const y = cy + ry * Math.sin(angle)
      parts.push('<polygon points="' + starPath(x, y, starSize, starRotation) + '" fill="' + request.color + '"/>')
      for (let satellite = 0; satellite < satellites; satellite += 1) {
        const spread = (satellite - (satellites - 1) / 2) * 0.06
        const offsetX = Math.cos(angle) * satelliteDistance + Math.cos(angle + Math.PI / 2) * spread * 200
        const offsetY = Math.sin(angle) * satelliteDistance * 0.5 + Math.sin(angle + Math.PI / 2) * spread * 120
        parts.push('<circle cx="' + fmt(x + offsetX) + '" cy="' + fmt(y + offsetY) + '" r="'
          + fmt(starSize * satelliteScale) + '" fill="' + request.color + '" fill-opacity="0.75"/>')
      }
    }
    parts.push('</g>')
    return wrapSvg(request.width, request.height, parts.join(''))
  },
}

const hudLines: PatternGenerator = {
  id: 'hudLines',
  name: 'HUD 线',
  name_en: 'HUD arc',
  tags: ['hud', 'arc', 'instrument', 'frame'],
  description: 'A technical arc broken by evenly spaced notches, with angled end ticks and an optional inner track: the frame language of a targeting readout.',
  params: {
    radius: { kind: 'number', label: '基础半径', default: 330, min: 20, max: 900, step: 2 },
    sweep: { kind: 'number', label: '弧度跨度', default: 250, min: 10, max: 360, step: 1 },
    rotation: { kind: 'number', label: '旋转角度', default: 145, min: 0, max: 360, step: 1 },
    notches: { kind: 'number', label: '缺口数量', default: 4, min: 0, max: 24, step: 1 },
    notch_angle: { kind: 'number', label: '缺口弧度', default: 7, min: 0.5, max: 40, step: 0.5 },
    stroke: { kind: 'number', label: '线宽', default: 3, min: 0.2, max: 20, step: 0.2 },
    cap: { kind: 'choice', label: '端点样式', default: 'tick', choices: ['round', 'butt', 'tick'] },
    cap_length: { kind: 'number', label: '端点出角长度', default: 26, min: 0, max: 160, step: 1 },
    inner: { kind: 'choice', label: '内圈轨道', default: 'yes', choices: ['no', 'yes'] },
    inner_offset: { kind: 'number', label: '内圈偏移', default: 22, min: 2, max: 200, step: 1 },
  },
  render(request) {
    const unit = scaleOf(request)
    const { cx, cy } = center(request)
    const radius = readNumber(request, 'radius', 330) * unit
    const sweep = readNumber(request, 'sweep', 250) * Math.PI / 180
    const rotation = readNumber(request, 'rotation', 145) * Math.PI / 180
    const notches = clamp(Math.round(readNumber(request, 'notches', 4)), 0, 24)
    const notchAngle = readNumber(request, 'notch_angle', 7) * Math.PI / 180
    const stroke = clamp(readNumber(request, 'stroke', 3) * unit, 0.2, 30)
    const cap = readChoice(request, 'cap', 'tick', ['round', 'butt', 'tick'] as const)
    const capLength = readNumber(request, 'cap_length', 26) * unit
    const inner = readChoice(request, 'inner', 'yes', ['no', 'yes'] as const) === 'yes'
    const innerOffset = readNumber(request, 'inner_offset', 22) * unit
    const arcLength = radius * sweep
    const gapLength = radius * notchAngle
    const segments = notches + 1
    const dash = Math.max(1, (arcLength - notches * gapLength) / segments)
    const dashAttribute = notches > 0 ? ' stroke-dasharray="' + fmt(dash) + ' ' + fmt(gapLength) + '"' : ''
    const from = { x: cx + radius * Math.cos(rotation), y: cy + radius * Math.sin(rotation) }
    const to = { x: cx + radius * Math.cos(rotation + sweep), y: cy + radius * Math.sin(rotation + sweep) }
    const arc = 'M ' + fmt(from.x) + ' ' + fmt(from.y) + ' A ' + fmt(radius) + ' ' + fmt(radius) + ' 0 '
      + (sweep > Math.PI ? 1 : 0) + ' 1 ' + fmt(to.x) + ' ' + fmt(to.y)
    const parts: string[] = []
    parts.push('<path d="' + arc + '" ' + strokeAttributes(request.color, stroke, dashAttribute) + '/>')
    if (inner) {
      const innerRadius = radius - innerOffset
      if (innerRadius > 4) {
        const start = { x: cx + innerRadius * Math.cos(rotation), y: cy + innerRadius * Math.sin(rotation) }
        const end = { x: cx + innerRadius * Math.cos(rotation + sweep), y: cy + innerRadius * Math.sin(rotation + sweep) }
        parts.push('<path d="M ' + fmt(start.x) + ' ' + fmt(start.y) + ' A ' + fmt(innerRadius) + ' ' + fmt(innerRadius) + ' 0 '
          + (sweep > Math.PI ? 1 : 0) + ' 1 ' + fmt(end.x) + ' ' + fmt(end.y) + '" '
          + strokeAttributes(request.color, Math.max(0.4, stroke * 0.4), ' stroke-dasharray="2 8"') + '/>')
      }
    }
    if (cap === 'tick' && capLength > 0) {
      const tick = Math.PI / 3
      for (const [point, direction] of [[from, -1], [to, 1]] as const) {
        const angle = Math.atan2(point.y - cy, point.x - cx)
        const tickAngle = angle + tick * direction
        parts.push('<line x1="' + fmt(point.x) + '" y1="' + fmt(point.y) + '" x2="' + fmt(point.x + Math.cos(tickAngle) * capLength)
          + '" y2="' + fmt(point.y + Math.sin(tickAngle) * capLength) + '" '
          + strokeAttributes(request.color, stroke, ' stroke-linecap="round"') + '/>')
      }
    } else if (cap === 'round') {
      parts.push('<circle cx="' + fmt(from.x) + '" cy="' + fmt(from.y) + '" r="' + fmt(stroke / 2) + '" fill="' + request.color + '"/>')
      parts.push('<circle cx="' + fmt(to.x) + '" cy="' + fmt(to.y) + '" r="' + fmt(stroke / 2) + '" fill="' + request.color + '"/>')
    }
    return wrapSvg(request.width, request.height, parts.join(''))
  },
}

const polygonGrid: PatternGenerator = {
  id: 'polygonGrid',
  name: '多边形网格',
  name_en: 'Noise polygon grid',
  tags: ['grid', 'hex', 'terrain', 'noise', 'system'],
  description: 'A lattice of hexagons, triangles or squares where a fbm field decides which cells fill, so the emptied cells read as a texture rather than a checkerboard.',
  params: {
    lattice: { kind: 'choice', label: '单元形状', default: 'hex', choices: ['hex', 'tri', 'square'] },
    cell: { kind: 'number', label: '边长', default: 46, min: 8, max: 200, step: 1 },
    fill_ratio: { kind: 'number', label: '填充比例', default: 0.45, min: 0.02, max: 1, step: 0.01 },
    noise_scale: { kind: 'number', label: '噪声尺度', default: 3.2, min: 0.4, max: 12, step: 0.1 },
    octaves: { kind: 'number', label: '噪声层数', default: 3, min: 1, max: 6, step: 1 },
    inset: { kind: 'number', label: '单元内缩', default: 0.86, min: 0.2, max: 1, step: 0.01 },
    steps: { kind: 'number', label: '色阶档数', default: 3, min: 1, max: 8, step: 1 },
    empty: { kind: 'choice', label: '空白单元描边', default: 'no', choices: ['no', 'yes'] },
    seed: { kind: 'number', label: '随机种子', default: 31, min: 1, max: 9999, step: 1 },
  },
  render(request) {
    const unit = scaleOf(request)
    const lattice = readChoice(request, 'lattice', 'hex', ['hex', 'tri', 'square'] as const)
    const cell = Math.max(6, readNumber(request, 'cell', 46) * unit)
    const fillRatio = clamp(readNumber(request, 'fill_ratio', 0.45), 0.02, 1)
    const noiseScale = clamp(readNumber(request, 'noise_scale', 3.2), 0.2, 20)
    const octaves = clamp(Math.round(readNumber(request, 'octaves', 3)), 1, 6)
    const inset = clamp(readNumber(request, 'inset', 0.86), 0.2, 1)
    const steps = clamp(Math.round(readNumber(request, 'steps', 3)), 1, 8)
    const emptyOutline = readChoice(request, 'empty', 'no', ['no', 'yes'] as const) === 'yes'
    const seed = Math.round(readNumber(request, 'seed', 31))
    const cells: Array<{ points: string; value: number }> = []
    const valueAt = (x: number, y: number): number => fbm2(x / request.width * noiseScale, y / request.height * noiseScale, { seed, octaves })
    if (lattice === 'hex') {
      const dx = cell * 1.5
      const dy = cell * Math.sqrt(3)
      for (let row = -1; row * dy < request.height + dy; row += 1) {
        for (let column = -1; column * dx < request.width + dx; column += 1) {
          const x = column * dx
          const y = row * dy + (column % 2 === 0 ? 0 : dy / 2)
          const points = polygonPoints(x, y, cell * inset, 6, 0)
          cells.push({ points, value: valueAt(x, y) })
        }
      }
    } else if (lattice === 'tri') {
      const size = cell * inset * 1.15
      for (let row = 0; row * cell * 0.9 < request.height + cell; row += 1) {
        for (let column = 0; column * cell < request.width + cell; column += 1) {
          const x = column * cell
          const y = row * cell * 0.9
          const up = (row + column) % 2 === 0
          const a = up ? [x, y + size] : [x, y]
          const b = up ? [x + size, y + size] : [x + size, y]
          const c = up ? [x + size / 2, y] : [x + size / 2, y + size]
          cells.push({
            points: fmt(a[0]!) + ',' + fmt(a[1]!) + ' ' + fmt(b[0]!) + ',' + fmt(b[1]!) + ' ' + fmt(c[0]!) + ',' + fmt(c[1]!),
            value: valueAt(x + size / 2, y + size / 2),
          })
        }
      }
    } else {
      for (let row = 0; row * cell < request.height + cell; row += 1) {
        for (let column = 0; column * cell < request.width + cell; column += 1) {
          const x = column * cell
          const y = row * cell
          const size = cell * inset
          cells.push({
            points: fmt(x) + ',' + fmt(y) + ' ' + fmt(x + size) + ',' + fmt(y) + ' ' + fmt(x + size) + ',' + fmt(y + size) + ' ' + fmt(x) + ',' + fmt(y + size),
            value: valueAt(x, y),
          })
        }
      }
    }
    const values = cells.map(entry => entry.value)
    const sorted = [...values].sort((a, b) => a - b)
    const cutoff = sorted[Math.min(sorted.length - 1, Math.max(0, Math.round((1 - fillRatio) * (sorted.length - 1))))] ?? 0.5
    const span = Math.max(1e-6, 1 - cutoff)
    const parts: string[] = []
    for (const entry of cells) {
      if (entry.value < cutoff) {
        if (emptyOutline) parts.push('<polygon points="' + entry.points + '" fill="none" stroke="' + request.color + '" stroke-opacity="0.18" stroke-width="1"/>')
        continue
      }
      const band = Math.min(steps - 1, Math.floor((entry.value - cutoff) / span * steps))
      const opacity = 1 - band * (0.55 / Math.max(1, steps - 1))
      parts.push('<polygon points="' + entry.points + '" fill="' + request.color + '" fill-opacity="' + fmt(opacity) + '"/>')
    }
    return wrapSvg(request.width, request.height, parts.join(''))
  },
}

const CODE39: Record<string, string> = {
  '0': '000110100', '1': '100100001', '2': '001100001', '3': '101100000', '4': '000110001',
  '5': '100110000', '6': '001110000', '7': '000100101', '8': '100100100', '9': '001100100',
  A: '100001001', B: '001001001', C: '101001000', D: '000011001', E: '100011000',
  F: '001011000', G: '000001101', H: '100001100', I: '001001100', J: '000011100',
  K: '100000011', L: '001000011', M: '101000010', N: '000010011', O: '100010010',
  P: '001010010', Q: '000000111', R: '100000110', S: '001000110', T: '000010110',
  U: '110000001', V: '011000001', W: '111000000', X: '010010001', Y: '110010000',
  Z: '011010000', '-': '010000101', '.': '110000100', ' ': '011000100', $: '010101000',
  '/': '010100010', '+': '010001010', '%': '000101010', '*': '010010100',
}

const barcode: PatternGenerator = {
  id: 'barcode',
  name: '条形码',
  name_en: 'Barcode and ruler',
  tags: ['barcode', 'code39', 'ruler', 'data'],
  description: 'Code 39 bars from a text payload, a ruler of minor/medium/major ticks, or a seeded spectrum; all three read as the same technical strip.',
  params: {
    mode: { kind: 'choice', label: '模式', default: 'code39', choices: ['code39', 'ruler', 'spectrum'] },
    text: { kind: 'choice', label: '内容（Code39）', default: 'DECK-01', choices: ['DECK-01', '2026', 'SYS.OK', 'A-01/02'] },
    height: { kind: 'number', label: '高度', default: 120, min: 10, max: 400, step: 1 },
    bar_width: { kind: 'number', label: '条宽', default: 3, min: 0.5, max: 20, step: 0.5 },
    ratio: { kind: 'number', label: '宽条比例', default: 2.6, min: 1.5, max: 4, step: 0.1 },
    spacing: { kind: 'number', label: '刻度间隔', default: 14, min: 2, max: 80, step: 1 },
    seed: { kind: 'number', label: '随机种子', default: 5, min: 1, max: 9999, step: 1 },
  },
  render(request) {
    const unit = scaleOf(request)
    const mode = readChoice(request, 'mode', 'code39', ['code39', 'ruler', 'spectrum'] as const)
    const height = readNumber(request, 'height', 120) * unit
    const barWidth = clamp(readNumber(request, 'bar_width', 3) * unit, 0.3, 40)
    const ratio = clamp(readNumber(request, 'ratio', 2.6), 1.2, 4)
    const baseline = request.height / 2 + height / 2
    if (mode === 'ruler') {
      const spacing = Math.max(3, readNumber(request, 'spacing', 14) * unit)
      const parts: string[] = []
      let index = 0
      for (let x = 0; x <= request.width; x += spacing, index += 1) {
        const major = index % 5 === 0
        const medium = index % 5 === 2
        const tickHeight = major ? height : medium ? height * 0.62 : height * 0.36
        parts.push('<line x1="' + fmt(x) + '" y1="' + fmt(baseline) + '" x2="' + fmt(x) + '" y2="' + fmt(baseline - tickHeight) + '" '
          + strokeAttributes(request.color, major ? Math.max(1.2, barWidth * 0.5) : Math.max(0.5, barWidth * 0.25)) + '/>')
      }
      parts.push('<line x1="0" y1="' + fmt(baseline) + '" x2="' + fmt(request.width) + '" y2="' + fmt(baseline) + '" '
        + strokeAttributes(request.color, Math.max(0.6, barWidth * 0.3)) + '/>')
      return wrapSvg(request.width, request.height, parts.join(''))
    }
    if (mode === 'spectrum') {
      const next = random(Math.round(readNumber(request, 'seed', 5)))
      const count = Math.max(8, Math.floor(request.width / (barWidth * 3)))
      const parts: string[] = []
      for (let index = 0; index < count; index += 1) {
        const factor = 0.15 + next() * 0.85
        const h = height * factor
        parts.push('<rect x="' + fmt(index * barWidth * 3) + '" y="' + fmt(baseline - h) + '" width="' + fmt(barWidth)
          + '" height="' + fmt(h) + '" fill="' + request.color + '"/>')
      }
      return wrapSvg(request.width, request.height, parts.join(''))
    }
    const payload = '(' + String(request.values.text ?? 'DECK-01') + ')'
    const modules: Array<{ width: number; bar: boolean }> = []
    for (const character of payload.toUpperCase()) {
      const pattern = CODE39[character]
      if (pattern === undefined) continue
      for (let element = 0; element < 9; element += 1) {
        modules.push({ width: pattern[element] === '1' ? barWidth * ratio : barWidth, bar: element % 2 === 0 })
      }
      modules.push({ width: barWidth, bar: false })
    }
    const total = modules.reduce((sum, module) => sum + module.width, 0)
    let cursor = (request.width - total) / 2
    const parts: string[] = []
    for (const module of modules) {
      if (module.bar) {
        parts.push('<rect x="' + fmt(cursor) + '" y="' + fmt(baseline - height) + '" width="' + fmt(module.width)
          + '" height="' + fmt(height) + '" fill="' + request.color + '"/>')
      }
      cursor += module.width
    }
    return wrapSvg(request.width, request.height, parts.join(''))
  },
}


type TerrainPoint = readonly [number, number]

// Project the cell centres and their footprints through the same camera.
// A world-space Z step goes straight up; +X and +Y run down at ±30°.
function terrainProject(x: number, y: number): TerrainPoint {
  return [(x - y) * (Math.sqrt(3) / 2), (x + y) / 2]
}

function terrainPaint(color: string): (shade: number) => string {
  // Public requests use hex, but direct callers can pass other SVG paints.
  const hex = /^#([\da-f]{3}|[\da-f]{4}|[\da-f]{6}|[\da-f]{8})$/iu.exec(color)?.[1]
  if (hex === undefined) return () => color
  const expanded = hex.length <= 4 ? Array.from(hex, digit => digit + digit).join('') : hex
  const rgb = [0, 2, 4].map(offset => Number.parseInt(expanded.slice(offset, offset + 2), 16))
  const alpha = expanded.slice(6).toLowerCase()
  return shade => '#' + rgb.map(component => {
    const target = shade < 0 ? 0 : 255
    return Math.round(component + (target - component) * Math.abs(shade)).toString(16).padStart(2, '0')
  }).join('') + alpha
}

const polygonMap: PatternGenerator = {
  id: 'polygonMap',
  name: '棱柱地形',
  name_en: 'Isometric prism terrain',
  tags: ['3d', 'terrain', 'isometric', 'hex', 'map'],
  description: 'A fitted isometric terrain plate with seeded relief and directional lighting on the tops and visible sides of hexagonal or square prisms.',
  params: {
    lattice: { kind: 'choice', label: '晶格', default: 'hex', choices: ['hex', 'quad'] },
    cell: { kind: 'number', label: '单元大小', default: 54, min: 6, max: 90, step: 1 },
    elevation: { kind: 'number', label: '起伏高度', default: 320, min: 0, max: 600, step: 5 },
    noise_scale: { kind: 'number', label: '地形尺度', default: 2.4, min: 0.4, max: 12, step: 0.1 },
    octaves: { kind: 'number', label: '噪声层数', default: 3, min: 1, max: 6, step: 1 },
    gap: { kind: 'number', label: '棱柱间隙', default: 0.02, min: 0, max: 0.5, step: 0.01 },
    side_opacity: { kind: 'number', label: '侧面明度', default: 0.95, min: 0.1, max: 1, step: 0.05 },
    seed: { kind: 'number', label: '随机种子', default: 41, min: 1, max: 9999, step: 1 },
  },
  render(request) {
    const unit = scaleOf(request)
    const lattice = readChoice(request, 'lattice', 'hex', ['hex', 'quad'] as const)
    const elevation = clamp(readNumber(request, 'elevation', 320), 0, 600) * unit
    const noiseScale = clamp(readNumber(request, 'noise_scale', 2.4), 0.2, 12)
    const octaves = clamp(Math.round(readNumber(request, 'octaves', 3)), 1, 6)
    const gap = clamp(readNumber(request, 'gap', 0.02), 0, 0.5)
    const sideOpacity = clamp(readNumber(request, 'side_opacity', 0.95), 0.1, 1)
    const seed = Math.round(readNumber(request, 'seed', request.seed))
    // Limit the ground aspect separately from the output aspect. Wide or tall
    // canvases get whitespace rather than a kilometre-long diagonal ribbon.
    const groundWidth = Math.min(request.width, request.height * 1.35)
    const groundHeight = Math.min(request.height, request.width * 1.35)
    const maxCells = 900
    const cellUnit = clamp(readNumber(request, 'cell', 54), 6, 90) * unit
    const pitchX = lattice === 'hex' ? Math.sqrt(3) : 1.7
    const pitchY = lattice === 'hex' ? 1.5 : 1.7
    const cell = Math.max(cellUnit, Math.sqrt(groundWidth * groundHeight / (maxCells * pitchX * pitchY)))
    const columns = Math.max(1, Math.floor(groundWidth / (cell * pitchX)))
    const rows = Math.max(1, Math.min(Math.floor(maxCells / columns), Math.floor(groundHeight / (cell * pitchY))))
    const dx = cell * pitchX
    const dy = cell * pitchY
    const radius = cell * (1 - gap)
    const ring: TerrainPoint[] = lattice === 'hex'
      ? [[Math.sqrt(3) / 2, 0.5], [0, 1], [-Math.sqrt(3) / 2, 0.5],
        [-Math.sqrt(3) / 2, -0.5], [0, -1], [Math.sqrt(3) / 2, -0.5]].map(([x, y]) => terrainProject(x! * radius, y! * radius))
      : [[-0.85, -0.85], [0.85, -0.85], [0.85, 0.85], [-0.85, 0.85]].map(([x, y]) => terrainProject(x! * radius, y! * radius))
    // At zero gap, these neighbor offsets let each visible wall end at the
    // adjacent top rather than drawing a hidden face through another prism.
    const edgeNeighbors: readonly TerrainPoint[] = lattice === 'hex'
      ? [[0, 1], [-1, 1], [-1, 0], [-1, -1], [0, -1], [1, 0]]
      : [[0, -1], [1, 0], [0, 1], [-1, 0]]
    const cells = Array.from({ length: rows * columns }, (_, index) => {
      const row = Math.floor(index / columns)
      const column = index % columns
      const x = (column + (lattice === 'hex' && row % 2 === 1 ? 0.5 : 0)) * dx
      const y = row * dy
      const u = x / groundWidth
      const v = y / groundHeight
      const noise = fbm2(u * noiseScale, v * noiseScale, { seed, octaves })
      const rim = clamp(4 * Math.min(column, columns - column - 1) / columns, 0, 1)
        * clamp(4 * Math.min(row, rows - row - 1) / rows, 0, 1)
      const value = Math.pow(clamp((noise - 0.18) / 0.65, 0, 1), 1.45) * (0.46 + rim * 0.54)
      return { column, row, height: elevation * (0.055 + 0.945 * value), value, base: terrainProject(x, y) }
    })
    let minX = Infinity
    let maxX = -Infinity
    let minY = Infinity
    let maxY = -Infinity
    for (const { base: [x, y], height } of cells) {
      for (const [ox, oy] of ring) {
        minX = Math.min(minX, x + ox)
        maxX = Math.max(maxX, x + ox)
        minY = Math.min(minY, y + oy - height)
        maxY = Math.max(maxY, y + oy - height)
      }
    }
    // Only camera-facing edges can contribute base points to the envelope.
    const visibleEdges = ring.flatMap(([x], index) => ring[(index + 1) % ring.length]![0] < x ? [index] : [])
    for (const { base: [, y] } of cells) {
      for (const edge of visibleEdges) {
        maxY = Math.max(maxY, y + ring[edge]![1], y + ring[(edge + 1) % ring.length]![1])
      }
    }
    const fit = Math.min(request.width * 0.91 / (maxX - minX), request.height * 0.88 / (maxY - minY))
    const offsetX = (request.width - (minX + maxX) * fit) / 2
    const offsetY = (request.height - (minY + maxY) * fit) / 2
    const paint = terrainPaint(request.color)
    const polygon = (points: TerrainPoint[], shade: number, opacity?: number): string =>
      '<polygon points="' + points.map(([x, y]) => fmt(x * fit + offsetX) + ',' + fmt(y * fit + offsetY)).join(' ')
      + '" fill="' + paint(shade) + '"' + (opacity === undefined ? '' : ' fill-opacity="' + fmt(opacity) + '"') + '/>'
    const parts: string[] = []
    const ordered = [...cells].sort((a, b) => a.base[1] - b.base[1] || a.base[0] - b.base[0])
    for (const { base: [x, y], height, value, column, row } of ordered) {
      const top = ring.map(([ox, oy]): TerrainPoint => [x + ox, y + oy - height])
      for (const edge of visibleEdges) {
        const [dc, dr] = edgeNeighbors[edge]!
        const nr = row + dr
        const nc = column + dc + (lattice === 'hex' && dr !== 0 ? row % 2 : 0)
        const neighbor = gap === 0 && nr >= 0 && nr < rows && nc >= 0 && nc < columns ? cells[nr * columns + nc] : undefined
        const drop = height - (neighbor?.height ?? 0)
        if (drop * fit < 0.01) continue
        const a = top[edge]!
        const b = top[(edge + 1) % ring.length]!
        const normalX = (b[1] - a[1]) / Math.hypot(b[0] - a[0], b[1] - a[1])
        const shade = -0.32 + 0.3 * normalX + 0.26 * value
        parts.push(polygon([a, b, [b[0], b[1] + drop], [a[0], a[1] + drop]], shade, sideOpacity))
      }
      parts.push(polygon(top, 0.16 + 0.58 * value))
    }
    return wrapSvg(request.width, request.height, parts.join(''))
  },
}

export const EXTRA_PATTERNS: readonly PatternGenerator[] = Object.freeze([
  rays, nestedPolygons, normalShape, ringArray, y2kRing, hudLines, polygonGrid, barcode, polygonMap,
])
