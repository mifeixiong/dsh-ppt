import { describe, expect, it } from 'vitest'
import { spawnSync } from 'node:child_process'
import { readFileSync } from 'node:fs'
import ts from 'typescript'
import { auditLayout, buildGuideSpec, guideCss, guideOverlaySvg } from '../../src/guides.ts'
import { validateDeckHtmlSource } from '../../src/html.ts'

describe('guide based layout system', () => {
  it('derives a consistent frame from the canvas and margins', () => {
    const spec = buildGuideSpec()
    expect(spec.canvas).toEqual({ width: 1280, height: 720 })
    expect(spec.margins).toEqual({ x: 72, y: 64 })
    expect(spec.safe).toEqual({ x: 72, y: 64, width: 1136, height: 592 })
    expect(spec.columns.count).toBe(12)
    expect(spec.columns.gutter).toBe(24)
    expect(spec.baseline).toBe(8)
    expect(spec.bleed).toBe(24)
    const columnTotal = spec.columns.width * 12 + spec.columns.gutter * 11
    expect(columnTotal).toBeCloseTo(1136, 6)
    expect(spec.zones.map(zone => zone.id)).toContain('title')
    expect(spec.type_ramp.find(role => role.role === 'page-title')?.size).toBe(44)
  })

  it('honours custom columns, baseline and bleed', () => {
    const spec = buildGuideSpec({ columns: 6, gutter: 32, baseline: 4, bleed: 48, marginX: 64, marginY: 48 })
    expect(spec.columns.width).toBeCloseTo((1280 - 128 - 32 * 5) / 6, 6)
    expect(spec.baseline).toBe(4)
    expect(spec.bleed).toBe(48)
    expect(spec.safe.width).toBe(1152)
  })

  it('normalizes invalid settings to the advertised ranges and keeps geometry usable', () => {
    const low = buildGuideSpec({ width: -100, height: Infinity, columns: -2, gutter: -1, baseline: 0, bleed: -1, marginX: -10 })
    expect(low.canvas).toEqual({ width: 1280, height: 720 })
    expect(low.columns).toEqual({ count: 1, gutter: 0, width: 1280 })
    expect(low.baseline).toBe(2)
    expect(low.bleed).toBe(0)
    const high = buildGuideSpec({ columns: 99, gutter: 999, baseline: 100, bleed: 999 })
    expect(high.columns.count).toBe(24)
    expect(high.columns.gutter).toBeLessThanOrEqual(96)
    expect(high.columns.width).toBeGreaterThan(0)
    expect(high.columns.width * 24 + high.columns.gutter * 23).toBeCloseTo(high.safe.width, 6)
    expect(high.baseline).toBe(32)
    expect(high.bleed).toBe(120)
    const malformed = buildGuideSpec({ columns: 5.8, gutter: NaN, baseline: NaN, bleed: -Infinity })
    expect(malformed.columns.count).toBe(6)
    expect(malformed.columns.gutter).toBe(24)
    expect(malformed.baseline).toBe(8)
    expect(malformed.bleed).toBe(24)
  })

  it('keeps guide zones within a small custom canvas and its safe area', () => {
    const spec = buildGuideSpec({ width: 60, height: 32, marginX: 100, marginY: 50 })
    expect(spec.safe.width).toBeGreaterThan(0)
    expect(spec.safe.height).toBeGreaterThan(0)
    expect(spec.columns.width).toBeGreaterThan(0)
    for (const zone of spec.zones) {
      const frame = zone.id.startsWith('corner') ? { x: 0, y: 0, ...spec.canvas } : spec.safe
      expect(zone.x).toBeGreaterThanOrEqual(frame.x)
      expect(zone.y).toBeGreaterThanOrEqual(frame.y)
      expect(zone.width).toBeGreaterThanOrEqual(0)
      expect(zone.height).toBeGreaterThanOrEqual(0)
      expect(zone.x + zone.width).toBeLessThanOrEqual(frame.x + frame.width)
      expect(zone.y + zone.height).toBeLessThanOrEqual(frame.y + frame.height)
    }
  })

  it('emits direct numeric utilities that pass the strict CSS validator', async () => {
    const css = guideCss(buildGuideSpec())
    expect(css).toContain('.g-safe { position: absolute; left: 72px; top: 64px; width: 1136px; height: 592px; }')
    expect(css).toContain('.g-bleed { position: absolute; left: -24px; top: -24px; width: 1328px; height: 768px; }')
    expect(css).toContain('.g-col-12 { width: 1136px; }')
    expect(guideCss(buildGuideSpec(), '.custom-deck')).toContain(':where(.custom-deck, :is(.custom-deck) *).g-safe {')
    expect(css).not.toMatch(/var[(]|calc[(]|--g-[a-z-]+:/u)
    const html = '<!doctype html><style>' + css + '</style><section class="ppt-slide" data-page="1">'
      + '<div class="g-safe" data-ppt-id="safe" data-ppt-kind="shape"></div></section>'
    await expect(validateDeckHtmlSource(process.cwd(), process.cwd(), html, 1, undefined, false, { geometryPolicy: 'strict' }))
      .resolves.toMatchObject({ unsupported: [] })
  })

  it('renders an overlay promptly for a zero baseline option or a manual zero baseline', () => {
    // Run out of process: a synchronous infinite loop cannot be interrupted by Vitest's test timeout.
    const source = readFileSync(new URL('../../src/guides.ts', import.meta.url), 'utf8')
    const js = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.ESNext, target: ts.ScriptTarget.ES2022 } }).outputText
    const script = js + [
      'const spec = buildGuideSpec({ baseline: 0 })',
      `if (!guideOverlaySvg(spec).includes('stroke-opacity="0.12"')) process.exit(2)`,
      `if (guideOverlaySvg({ ...spec, baseline: 0 }).includes('stroke-opacity="0.12"')) process.exit(3)`,
    ].join('\n')
    const result = spawnSync(process.execPath, ['--input-type=module'], { input: script, timeout: 1200, encoding: 'utf8' })
    expect(result.error, result.stderr).toBeUndefined()
    expect(result.status, result.stderr).toBe(0)
  }, 5000)

  it('overlay draws safe area, bleed frame, columns and baselines', () => {
    const svg = guideOverlaySvg(buildGuideSpec(), '#ff0000')
    expect(svg).toContain('stroke-dasharray="6 6"')
    expect(svg).toContain('x1="1208" y1="64" x2="1208" y2="656"')
    expect(svg).not.toContain('x1="1220"')
    expect((svg.match(/<line /gu) ?? []).length).toBeGreaterThan(20)
    expect(svg).toContain('#ff0000')
  })

  it('samples exceptionally tall overlays without growing the SVG unboundedly', () => {
    const svg = guideOverlaySvg(buildGuideSpec({ height: 100_000, baseline: 2 }))
    const baselines = svg.match(/stroke-opacity="0.12"/gu) ?? []
    expect(baselines.length).toBeGreaterThan(1000)
    expect(baselines.length).toBeLessThanOrEqual(2049)
  })

  it('audits column drift inside the safe area, including a misplaced trailing edge', () => {
    const spec = buildGuideSpec({ columns: 4 })
    const step = spec.columns.width + spec.columns.gutter
    const x = spec.safe.x + step
    const twoColumns = spec.columns.width * 2 + spec.columns.gutter
    const box = { y: spec.safe.y, height: 24 }
    const report = auditLayout(spec, [
      { ...box, id: 'aligned', x, width: twoColumns },
      { ...box, id: 'left', x: x + 10, width: twoColumns - 10 },
      { ...box, id: 'right', x, width: twoColumns - 12 },
      { ...box, id: 'tolerated', x: x + 2, width: twoColumns - 4 },
      { ...box, id: 'full-bleed', x: -20, width: spec.canvas.width + 40 },
    ])
    expect(report.in_safe_area).toBe(4)
    expect(report.findings.filter(finding => finding.code === 'COLUMN_MISALIGNED')).toEqual([
      expect.objectContaining({ id: 'left', delta: 10 }),
      expect.objectContaining({ id: 'right', delta: 12 }),
    ])
  })

  it('uses the safe-area origin for baseline drift above or below that origin', () => {
    const spec = buildGuideSpec({ marginY: 50, baseline: 8 })
    const boxes = [50, 58, 54, 46, 45].map(y => ({ id: String(y), kind: 'text', x: 72, y, width: 1136, height: 24 }))
    const findings = auditLayout(spec, boxes).findings.filter(finding => finding.code === 'BASELINE_DRIFT')
    expect(findings.map(({ id, delta }) => [id, delta])).toEqual([['54', 4], ['46', 4], ['45', 3]])
    expect(spec.rules.some(rule => rule.includes('基线是 8px'))).toBe(true)
    expect(buildGuideSpec({ baseline: 6 }).rules.some(rule => rule.includes('基线是 6px'))).toBe(true)
  })

  it('audits drift without blocking: bleed is reported, text margin drift is measured', () => {
    const spec = buildGuideSpec()
    const audit = auditLayout(spec, [
      { id: 'title', kind: 'text', x: 72, y: 64, width: 600, height: 44 },
      { id: 'bleed-plate', kind: 'shape', x: -20, y: 600, width: 200, height: 140 },
      { id: 'offset-copy', kind: 'text', x: 100, y: 300, width: 400, height: 24 },
      { id: 'lost-plate', kind: 'shape', x: 1200, y: 700, width: 200, height: 200 },
    ])
    expect(audit.elements).toBe(4)
    expect(audit.using_bleed).toBe(2)
    expect(audit.outside_canvas).toBe(1)
    const codes = audit.findings.map(finding => finding.code)
    expect(codes).toContain('USES_BLEED')
    expect(codes).toContain('OUTSIDE_CANVAS')
    expect(codes).toContain('MARGIN_DRIFT')
    expect(audit.summary).toContain('不阻断')
  })
})
