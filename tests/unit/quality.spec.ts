import { describe, expect, it } from 'vitest'
import type { ArtDirection } from '../../src/art-direction.ts'
import { pptxBaseName } from '../../src/ppt-image.ts'
import {
  buildReviewChecklist, computeOverallStatus, fontconfigDocument, VISUAL_REVIEW_CHECKLIST_LIMIT,
  visualReviewSchema, type QualityLayerStatus,
} from '../../src/quality.ts'
import { MINIMAL_ART_DIRECTION } from '../fixtures/minimal-art-direction.ts'

function report(statuses: [QualityLayerStatus, QualityLayerStatus, QualityLayerStatus, QualityLayerStatus]) {
  const [structural_status, render_status, automatic_visual_status, model_visual_status] = statuses
  return { structural_status, render_status, automatic_visual_status, model_visual_status }
}

function planWithSlides(count: number): ArtDirection {
  const base = MINIMAL_ART_DIRECTION.slides[0]
  return {
    ...MINIMAL_ART_DIRECTION,
    slides: Array.from({ length: count }, (_, index) => ({ ...base, page: index + 1 })),
  } as unknown as ArtDirection
}

describe('quality overall status', () => {
  it('marks only four passed gates verified', () => {
    expect(computeOverallStatus(report(['passed', 'passed', 'passed', 'passed']))).toBe('verified')
  })

  it('keeps unavailable or unperformed work unverified and propagates failures', () => {
    expect(computeOverallStatus(report(['passed', 'not_available', 'not_available', 'not_performed']))).toBe('unverified')
    expect(computeOverallStatus(report(['passed', 'passed', 'failed', 'passed']))).toBe('failed')
  })

  it('builds an isolated cross-platform fontconfig file with a writable cache', () => {
    const document = fontconfigDocument(['/System/Library/Fonts', 'C:\\Windows\\Fonts', '/fonts/a&b'], '/tmp/font-cache')
    expect(document).toContain('<dir>/System/Library/Fonts</dir>')
    expect(document).toContain('<dir>C:/Windows/Fonts</dir>')
    expect(document).toContain('<dir>/fonts/a&amp;b</dir>')
    expect(document).toContain('<cachedir>/tmp/font-cache</cachedir>')
  })

  it('keeps a full review checklist instead of clipping it to the old 30-item cap', () => {
    const checklist = buildReviewChecklist(planWithSlides(40))
    // 4 base checks + 3 design probes + 30 art-direction items + 1 truncation note.
    expect(checklist).toHaveLength(38)
    expect(checklist).toEqual(expect.arrayContaining([expect.stringContaining('Page 1'), expect.stringContaining('Page 28')]))
    expect(checklist.join('\n')).toContain('truncated: 12')
    expect(VISUAL_REVIEW_CHECKLIST_LIMIT).toBeGreaterThanOrEqual(38)
    const parsed = visualReviewSchema.safeParse({
      version: 1, status: 'not_performed', checklist, reviewed_assets: [], findings: [],
    })
    expect(parsed.success).toBe(true)
  })

  it('accepts a checklist above the legacy 30-item limit and still rejects oversized documents', () => {
    const items = Array.from({ length: 40 }, (_, index) => `check ${index + 1}`)
    expect(visualReviewSchema.safeParse({ version: 1, status: 'not_performed', checklist: items, reviewed_assets: [], findings: [] }).success).toBe(true)
    const oversized = Array.from({ length: VISUAL_REVIEW_CHECKLIST_LIMIT + 1 }, (_, index) => `check ${index + 1}`)
    expect(visualReviewSchema.safeParse({ version: 1, status: 'not_performed', checklist: oversized, reviewed_assets: [], findings: [] }).success).toBe(false)
  })

  it('notes a missing design plan and accepts any PPTX extension casing', () => {
    const checklist = buildReviewChecklist(undefined)
    expect(checklist).toHaveLength(8)
    expect(checklist.at(-1)).toContain('no design-plan.json')
    expect(pptxBaseName('artifact/DECK.PPTX')).toBe('DECK')
    expect(pptxBaseName('artifact/deck.Pptx')).toBe('deck')
    expect(pptxBaseName('artifact/deck.pptx')).toBe('deck')
  })
})
