import { describe, expect, it } from 'vitest'
import { access, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { zipSync } from 'fflate'
import type { ArtDirection } from '../../src/art-direction.ts'
import { pptxBaseName } from '../../src/ppt-image.ts'
import { PPTX_UNZIP_LIMITS, unzipPptxPackage } from '../../src/pptx.ts'
import {
  archiveVisualReview, buildReviewChecklist, computeOverallStatus, fontconfigDocument, isTemplateVisualReview,
  PAGE_ANALYSIS_CONCURRENCY,
  VISUAL_REVIEW_CHECKLIST_LIMIT, VISUAL_REVIEW_SCHEMA_DESCRIPTION, visualReviewSchema, visualReviewTemplate,
  type QualityLayerStatus,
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

  it('exports a schema-valid visual review template and a discoverable schema description', () => {
    const template = visualReviewTemplate()
    expect(template).toMatchObject({ version: 1, status: 'not_performed', reviewed_assets: [], findings: [] })
    expect(template.checklist.length).toBeGreaterThan(0)
    expect(visualReviewSchema.safeParse(template).success).toBe(true)
    const custom = visualReviewTemplate(['check one', 'check two'])
    expect(custom.checklist).toEqual(['check one', 'check two'])
    expect(VISUAL_REVIEW_SCHEMA_DESCRIPTION).toContain('visual-review.template.json')
    for (const status of ['passed', 'failed', 'not_performed', 'not_available']) {
      expect(VISUAL_REVIEW_SCHEMA_DESCRIPTION).toContain(status)
    }
    expect(VISUAL_REVIEW_SCHEMA_DESCRIPTION).toContain('"severity":"warning"|"error"')
    expect(VISUAL_REVIEW_SCHEMA_DESCRIPTION).toContain('"message":string')
    expect(VISUAL_REVIEW_SCHEMA_DESCRIPTION).toContain('render_status')
    expect(VISUAL_REVIEW_SCHEMA_DESCRIPTION).toContain('non-empty reviewed_assets')
  })

  it('archives a prior authored review but ignores template placeholders', async () => {
    const directory = await mkdtemp(join(tmpdir(), 'dsh-ppt-review-'))
    try {
      const reviewPath = join(directory, 'visual-review.json')
      const previousPath = join(directory, 'visual-review.previous.json')
      expect(isTemplateVisualReview(visualReviewTemplate())).toBe(true)
      expect(isTemplateVisualReview({ status: 'passed', reviewed_assets: [], findings: [] })).toBe(false)
      expect(await archiveVisualReview(reviewPath)).toBe(false)

      await writeFile(reviewPath, JSON.stringify(visualReviewTemplate(['check one'])))
      expect(await archiveVisualReview(reviewPath)).toBe(false)
      await expect(access(previousPath)).rejects.toBeTruthy()

      const authored = JSON.stringify({
        version: 1, status: 'failed', checklist: [], reviewed_assets: [],
        findings: [{ page: 1, severity: 'error', message: 'title clipped' }],
      })
      await writeFile(reviewPath, authored)
      expect(await archiveVisualReview(reviewPath)).toBe(true)
      expect(await readFile(previousPath, 'utf8')).toBe(authored)

      // A malformed document is archived verbatim rather than silently lost.
      await writeFile(reviewPath, '{broken')
      expect(await archiveVisualReview(reviewPath)).toBe(true)
      expect(await readFile(previousPath, 'utf8')).toBe('{broken')
    } finally {
      await rm(directory, { recursive: true, force: true })
    }
  })

  it('caps PPTX extraction by entry and total size before decompressing', () => {
    expect(PPTX_UNZIP_LIMITS.maxEntryBytes).toBe(64 * 1024 * 1024)
    expect(PPTX_UNZIP_LIMITS.maxTotalBytes).toBe(256 * 1024 * 1024)
    const oversizedEntry = zipSync({ 'a.bin': new Uint8Array(200) })
    expect(() => unzipPptxPackage(oversizedEntry, { maxEntryBytes: 100 }))
      .toThrowError(/exceeds extraction limits/u)
    const oversizedTotal = zipSync({ 'a.bin': new Uint8Array(80), 'b.bin': new Uint8Array(80) })
    expect(() => unzipPptxPackage(oversizedTotal, { maxEntryBytes: 100, maxTotalBytes: 100 }))
      .toThrowError(/uncompressed total/u)
    expect(Object.keys(unzipPptxPackage(oversizedEntry, { maxEntryBytes: 200 }))).toEqual(['a.bin'])
  })

  it('bounds per-page image analysis concurrency', () => {
    expect(PAGE_ANALYSIS_CONCURRENCY).toBe(4)
  })
})
