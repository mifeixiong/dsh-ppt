import { readFile, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { strFromU8, unzipSync } from 'fflate'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import type { DeckIR, ElementIR, ElementStyleIR } from '../../src/ir.ts'
import { validatePptOutline, writePptOutline } from '../../src/outline.ts'
import { PptImageRuntime } from '../../src/ppt-image.ts'
import { writeDeckPptx } from '../../src/pptx.ts'
import { applyVisualReview, QualityRuntime, visualReviewTemplate } from '../../src/quality.ts'
import { SessionResourceRegistry } from '../../src/session-resources.ts'
import { apply as applyTools } from '../../src/tools.ts'
import { createTestWorkspace, type TestWorkspace } from '../helpers/workspace.ts'

const owner = { agentId: 'edit-agent', sessionId: 'edit-session' }

const BASE_STYLE: ElementStyleIR = {
  fontFamily: 'Liter', fontSizePx: 32, fontWeight: 400, fontStyle: 'normal', color: 'rgb(17, 17, 17)',
  backgroundColor: 'rgb(37, 99, 235)', backgroundImage: 'none', borderColor: 'rgb(0, 0, 0)', borderWidthPx: 0,
  borderStyle: 'none', borderRadius: '0px', textAlign: 'left', verticalAlign: 'top', lineHeightPx: 38,
  letterSpacingPx: 0, textTransform: 'none', rotationDeg: 0, opacity: 1, objectFit: 'cover', objectPosition: 'center',
}

function textLeaf(id: string, text: string, z: number): ElementIR {
  return {
    id, kind: 'text', z, domOrder: z, box: { x: 60, y: 40, w: 900, h: 80 }, style: { ...BASE_STYLE }, text,
    runs: [{ text, fontFamily: 'Liter', fontSizePx: 32, fontWeight: 400, fontStyle: 'normal', color: 'rgb(17, 17, 17)', textDecoration: '' }],
  }
}

function shapeLeaf(id: string, z: number): ElementIR {
  return { id, kind: 'shape', z, domOrder: z, box: { x: 60, y: 160, w: 180, h: 90 }, style: { ...BASE_STYLE } }
}

function captureTools(resources: SessionResourceRegistry) {
  const definitions = new Map<string, {
    name: string
    parameters?: { properties?: Record<string, Record<string, unknown>> }
    execute: (args: Record<string, unknown>, exec: unknown) => Promise<unknown>
  }>()
  const context = {
    tools: {
      register(definition: {
        name: string
        parameters?: { properties?: Record<string, Record<string, unknown>> }
        execute: (args: Record<string, unknown>, exec: unknown) => Promise<unknown>
      }) {
        definitions.set(definition.name, definition)
        return () => definitions.delete(definition.name)
      },
      schemas: () => [],
      restrict() { throw new Error('the fixture registered no inherited tools, so no restriction is expected') },
    },
    on: () => () => undefined,
    effect(factory: () => Generator<() => void>) {
      const iterator = factory()
      const first = iterator.next()
      return () => (first.done ? undefined : first.value())
    },
    logger: { warn() {} },
    pptRuntime: {
      options: {},
      recordToolSurface() {},
      canReviewImages: async () => false,
      quality: new QualityRuntime(undefined, undefined, resources),
    },
  }
  applyTools(context as never)
  return { definitions, context }
}

describe('ppt_update element_edits', () => {
  let workspace: TestWorkspace
  let resources: SessionResourceRegistry
  let exec: { agent: { id: string; session: { header: { cwd: string } } } }
  let artifact: string
  let pptxPath: string
  let outlinePath: string
  let originalSlide2: Uint8Array

  beforeEach(async () => {
    workspace = await createTestWorkspace('dsh-ppt-element-edit-')
    resources = new SessionResourceRegistry()
    exec = { agent: { id: 'edit-agent', session: { header: { cwd: workspace.root } } } }
    const slides = [1, 2].map(page => ({
      page, type: 'content' as const, title: `Page ${page}`,
      content: [{ kind: 'point' as const, text: `Point ${page}` }],
      style: { layout: 'title-content' as const, background: 'light' as const, accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Clear' },
    }))
    const outline = await writePptOutline(workspace.root, 'Element edit deck', slides)
    const validatedOutline = validatePptOutline(slides)
    artifact = join(workspace.root, outline.artifact_dir)
    outlinePath = join(workspace.root, outline.outline_path)
    pptxPath = `${outline.artifact_dir}/deck.pptx`
    const ir: DeckIR = {
      widthPx: 1280, heightPx: 720,
      slides: [1, 2].map(page => ({
        page,
        elements: [textLeaf('title', page === 1 ? 'Hello World' : 'Second Page', 1), ...(page === 1 ? [shapeLeaf('accent', 2)] : [])],
        speakerNotes: [],
      })),
    }
    await writeDeckPptx({
      ir, outline: validatedOutline, workspace: workspace.root, artifactRoot: artifact,
      outputPath: join(workspace.root, pptxPath),
    })
    originalSlide2 = unzipSync(new Uint8Array(await readFile(join(workspace.root, pptxPath))))['ppt/slides/slide2.xml']!
  })

  afterEach(async () => {
    await resources.dispose()
    await workspace.cleanup()
  })

  it('edits named elements in place, keeps untouched pages byte-identical, and never resets visual-review.json', async () => {
    const { definitions } = captureTools(resources)
    const update = definitions.get('ppt_update')!
    const reportPath = join(artifact, 'report.json')
    const reviewPath = join(artifact, 'visual-review.json')
    const reviewText = JSON.stringify({
      version: 1, status: 'failed', checklist: ['manual review'],
      reviewed_assets: [], findings: [{ page: 1, severity: 'error', message: 'title needs work' }],
    }, null, 2)
    await writeFile(reviewPath, reviewText)

    const result = await update.execute({
      pptx_path: pptxPath,
      element_edits: [
        { page: 1, id: 'title', text: 'Edited Title', text_color: '#FF0000' },
        { page: 1, id: 'accent', fill: '#00AA00', x: 120, y: 200, w: 240, h: 100 },
      ],
    }, exec) as {
      mode: string; updated_pages: number[]; unchanged_pages: number[]; warnings: string[]; pptx_path: string
    }

    expect(result.mode).toBe('element-edit')
    expect(result.updated_pages).toEqual([1])
    expect(result.unchanged_pages).toEqual([2])
    expect(result.warnings).toEqual([])

    const files = unzipSync(new Uint8Array(await readFile(join(workspace.root, result.pptx_path))))
    const slide1 = strFromU8(files['ppt/slides/slide1.xml']!)
    expect(slide1).toContain('Edited Title')
    expect(slide1).not.toContain('Hello World')
    expect(slide1).toContain('FF0000')
    expect(slide1).toContain('00AA00')
    expect(Buffer.from(files['ppt/slides/slide2.xml']!).equals(Buffer.from(originalSlide2))).toBe(true)

    const patch = JSON.parse(await readFile(join(artifact, 'deck-patch.json'), 'utf8')) as {
      mode: string; updated_pages: number[]; edits_applied: number; changes: Array<{ page: number; id: string; fields: string[] }>; warnings: string[]
    }
    expect(patch.mode).toBe('element-edit')
    expect(patch.updated_pages).toEqual([1])
    expect(patch.edits_applied).toBe(2)
    expect(patch.changes).toEqual(expect.arrayContaining([
      expect.objectContaining({ page: 1, id: 'title' }),
      expect.objectContaining({ page: 1, id: 'accent' }),
    ]))
    expect(patch.warnings).toEqual([])

    const report = JSON.parse(await readFile(reportPath, 'utf8')) as {
      structural_status: string; conversion?: { source?: string }
    }
    expect(report.structural_status).toBe('passed')
    expect(report.conversion?.source).toBe('element-edit')
    expect(await readFile(reviewPath, 'utf8')).toBe(reviewText)
    const template = JSON.parse(await readFile(join(artifact, 'visual-review.template.json'), 'utf8')) as {
      version: number; status: string; checklist: string[]
    }
    expect(template).toMatchObject({ version: 1, status: 'not_performed' })
    expect(template.checklist.length).toBeGreaterThan(0)
  })

  it('proceeds without outline.json when outline_path is omitted, and rejects mixed modes or missing shapes', async () => {
    const { definitions } = captureTools(resources)
    const update = definitions.get('ppt_update')!
    await rm(outlinePath)

    const result = await update.execute({
      pptx_path: pptxPath,
      element_edits: [{ page: 2, id: 'title', replace: { find: 'Second', with: 'Revised' } }],
    }, exec) as { mode: string; updated_pages: number[] }
    expect(result.mode).toBe('element-edit')
    expect(result.updated_pages).toEqual([2])

    await expect(update.execute({
      pptx_path: pptxPath, element_edits: [],
    }, exec)).rejects.toMatchObject({ code: 'PPT_UPDATE_INPUT_INVALID' })

    await expect(update.execute({
      pptx_path: pptxPath, element_edits: [{ page: 1, id: 'title', text: 'x' }], pages: [1],
    }, exec)).rejects.toMatchObject({ code: 'PPT_UPDATE_INPUT_INVALID', message: expect.stringContaining('element_edits cannot be combined') })

    await expect(update.execute({
      pptx_path: pptxPath, element_edits: [{ page: 1, id: 'title', text: 'x' }], effects: [{ page: 1, transition: { type: 'fade' } }],
    }, exec)).rejects.toMatchObject({ code: 'PPT_UPDATE_INPUT_INVALID' })

    await expect(update.execute({
      pptx_path: pptxPath, element_edits: [{ page: 1, id: 'missing-shape', text: 'x' }],
    }, exec)).rejects.toMatchObject({ code: 'PPT_UPDATE_ELEMENT_NOT_FOUND' })
  })

  it('reports the status enum and finding shape when applying an invalid visual review', async () => {
    const { definitions } = captureTools(resources)
    const update = definitions.get('ppt_update')!
    await update.execute({
      pptx_path: pptxPath, element_edits: [{ page: 1, id: 'title', text: 'For review' }],
    }, exec)
    const reportPath = join(artifact, 'report.json')
    const reviewPath = join(artifact, 'visual-review.json')

    await writeFile(reviewPath, JSON.stringify({
      version: 1, status: 'not_performed', checklist: [], reviewed_assets: [], findings: [],
    }))
    await expect(applyVisualReview(workspace.root, reportPath, reviewPath))
      .rejects.toMatchObject({ code: 'PPT_QUALITY_FAILED', message: expect.stringContaining('passed, failed, not_available') })
    await expect(applyVisualReview(workspace.root, reportPath, reviewPath))
      .rejects.toMatchObject({ message: expect.stringContaining('"severity":"warning"|"error"') })

    await writeFile(reviewPath, JSON.stringify({ version: 1, status: 'passed' }))
    await expect(applyVisualReview(workspace.root, reportPath, reviewPath))
      .rejects.toMatchObject({ code: 'PPT_QUALITY_FAILED', message: expect.stringContaining('visual-review.template.json') })
  })

  it('archives an authored visual review before evaluate resets it and ignores template placeholders', async () => {
    const reportPath = join(artifact, 'report.json')
    const reviewPath = join(artifact, 'visual-review.json')
    const previousPath = join(artifact, 'visual-review.previous.json')
    const authored = {
      version: 1, status: 'failed', checklist: ['manual review'], reviewed_assets: [],
      findings: [{ page: 1, severity: 'error', message: 'title clipped' }],
    }
    await writeFile(reviewPath, JSON.stringify(authored))
    const stubImage = new PptImageRuntime(undefined, undefined, resources)
    stubImage.render = (async () => ({
      status: 'not_available', page_count: 2, image_paths: [], contact_sheet_paths: [], cached: false,
      attempts: [{ backend: 'libreoffice', status: 'not_available', message: 'stub' }], warnings: [],
    })) as unknown as PptImageRuntime['render']
    const quality = new QualityRuntime(undefined, undefined, resources, {}, [], stubImage)

    const report = await quality.evaluate(owner, workspace.root, pptxPath, [], reportPath, reviewPath, 2, false)
    expect(report.model_visual_status).toBe('not_available')
    expect(JSON.parse(await readFile(previousPath, 'utf8'))).toEqual(authored)
    expect(JSON.parse(await readFile(reviewPath, 'utf8')).status).toBe('not_available')

    // A template-shaped placeholder is not an authored review and must not replace the archive.
    await writeFile(previousPath, '{"keep":true}')
    await writeFile(reviewPath, JSON.stringify(visualReviewTemplate()))
    await quality.evaluate(owner, workspace.root, pptxPath, [], reportPath, reviewPath, 2, false)
    expect(await readFile(previousPath, 'utf8')).toBe('{"keep":true}')
  })
})
