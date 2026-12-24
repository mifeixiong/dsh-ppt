import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { strFromU8, unzipSync } from 'fflate'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { BrowserRuntime } from '../../src/browser.ts'
import { discoverBrowserExecutable } from '../../src/browser-discovery.ts'
import { QualityRuntime } from '../../src/quality.ts'
import { createPptx } from '../../src/pptx.ts'
import { SessionResourceRegistry } from '../../src/session-resources.ts'
import { apply as applyTools } from '../../src/tools.ts'
import { createPptxFromSvg } from '../../src/svg-lane.ts'
import { writePptOutline } from '../../src/outline.ts'
import { createTestWorkspace, type TestWorkspace } from '../helpers/workspace.ts'

const DECK = [
  {
    page: 1, type: 'cover', title: 'Quarterly review',
    content: [{ kind: 'point', text: 'Board deck' }],
    style: { layout: 'cover', background: 'dark', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Cover' },
  },
  {
    page: 2, type: 'content', title: 'Revenue',
    content: [{ kind: 'point', text: 'ARR grew 18%' }, { kind: 'note', purpose: 'speaker', text: 'Mention renewals' }],
    style: { layout: 'title-content', background: 'light', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Body' },
  },
  {
    page: 3, type: 'content', title: 'Next steps',
    content: [{ kind: 'point', text: 'Hire two engineers' }],
    style: { layout: 'title-content', background: 'light', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Body' },
  },
]

/**
 * Capture the tool definitions `apply` registers, with just enough of the
 * services the PPT tools touch. The audit path is inert here (schemas() is
 * empty), so this fixture cannot hide a bad deny list — the contract suite owns
 * that.
 */
function captureTools(browser?: BrowserRuntime, resources = new SessionResourceRegistry()) {
  const definitions = new Map<string, { execute: (args: Record<string, unknown>, exec: unknown) => Promise<unknown> }>()
  const ctx = {
    tools: {
      register(definition: { name: string; execute: (args: Record<string, unknown>, exec: unknown) => Promise<unknown> }) {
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
      browser,
      recordToolSurface() {},
      canReviewImages: async () => false,
      quality: new QualityRuntime(undefined, undefined, resources),
      options: {},
    },
  }
  applyTools(ctx as never)
  return definitions
}

describe('ppt_update: per-page patch', () => {
  let workspace: TestWorkspace
  let dirRel: string
  let artifactDir: string
  let deckPath: string
  let outlinePath: string
  let tools: ReturnType<typeof captureTools>
  let exec: unknown

  const deckArg = () => `${dirRel}/deck.pptx`
  const outlineArg = () => `${dirRel}/outline.json`
  const svgArg = () => `${dirRel}/deck.svg`

  async function authorSvg() {
    const source = JSON.parse(await readFile(outlinePath, 'utf8')) as Array<{ page: number; title: string; content: Array<{kind: string; text: string}> }>
    const groups = source.map(({ page, title, content }) =>
      `<g data-page="${page}" data-background="#FFFFFF"><text x="72" y="140" font-family="Liter" font-size="44" fill="#101010">${title}</text><text x="72" y="220" font-family="Liter" font-size="24" fill="#101010">${content.find(item => item.kind === 'point')!.text}</text></g>`).join('')
    await writeFile(join(workspace.root, svgArg()), `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">${groups}</svg>`)
  }

  afterEach(async () => { await workspace.cleanup() })

  beforeEach(async () => {
    workspace = await createTestWorkspace('dsh-ppt-patch-')
    const outline = await writePptOutline(workspace.root, 'Patch deck', DECK as never)
    dirRel = outline.artifact_dir
    artifactDir = join(workspace.root, dirRel)
    deckPath = join(artifactDir, 'deck.pptx')
    outlinePath = join(artifactDir, 'outline.json')
    await authorSvg()
    await createPptxFromSvg({ workspace: workspace.root, svg_path: svgArg(), outline_path: outlineArg(), output_path: deckArg() })
    tools = captureTools()
    exec = { agent: { id: 'patch-agent', session: { header: { cwd: workspace.root } } } }
  })

  async function editPage(page: number, title: string, point?: string) {
    const outline = JSON.parse(await readFile(outlinePath, 'utf8')) as Array<{ title: string; content: Array<Record<string, unknown>> }>
    const slide = outline[page - 1]!
    slide.title = title
    if (point !== undefined) {
      const target = slide.content.find(item => item.kind === 'point')
      if (target !== undefined) target.text = point
    }
    await writeFile(outlinePath, JSON.stringify(outline, null, 2))
    await authorSvg()
  }

  function slides(bytes: Uint8Array): Map<string, string> {
    const files = unzipSync(bytes)
    const parts = new Map<string, string>()
    for (const [name, value] of Object.entries(files)) {
      if (/^ppt\/slides\/slide\d+\.xml$/u.test(name)) parts.set(name, strFromU8(value))
    }
    return parts
  }

  it('replaces only the named page and leaves every other page byte-identical', async () => {
    const before = await readFile(deckPath)
    const beforeParts = slides(new Uint8Array(before))

    await editPage(2, 'Revenue revised', 'ARR grew 22% after renewals')
    const update = tools.get('ppt_update')!
    const result = await update.execute({
      pptx_path: deckArg(), outline_path: outlineArg(), svg_path: svgArg(), pages: [2],
    }, exec) as {
      mode: string; updated_pages: number[]; unchanged_pages: number[]; warnings: string[]
      report_status: string; patch_report_path: string; pptx_path: string
      media: { added: string[]; reused: number; pruned: string[] }
    }

    expect(result.mode).toBe('patch')
    expect(result.updated_pages).toEqual([2])
    expect(result.unchanged_pages).toEqual([1, 3])
    expect(result.warnings).toEqual([])
    expect(result.report_status).toBe('recomputed')
    expect(JSON.parse(await readFile(join(artifactDir, 'report.json'), 'utf8'))).toMatchObject({
      pptx_path: deckArg(), render_status: 'not_performed', overall_status: 'unverified',
    })
    expect(result.pptx_path).toBe(`${dirRel}/deck.pptx`)

    const afterParts = slides(new Uint8Array(await readFile(deckPath)))
    expect(afterParts.get('ppt/slides/slide1.xml')).toBe(beforeParts.get('ppt/slides/slide1.xml'))
    expect(afterParts.get('ppt/slides/slide3.xml')).toBe(beforeParts.get('ppt/slides/slide3.xml'))
    expect(afterParts.get('ppt/slides/slide2.xml')).not.toBe(beforeParts.get('ppt/slides/slide2.xml'))
    expect(afterParts.get('ppt/slides/slide2.xml')).toContain('Revenue revised')
    expect(afterParts.get('ppt/slides/slide2.xml')).toContain('22%')

    const record = JSON.parse(await readFile(join(artifactDir, 'deck-patch.json'), 'utf8')) as {
      mode: string; updated_pages: number[]; slide_digests: Array<{ page: number; before: string; after: string }>
    }
    expect(record.mode).toBe('patch')
    expect(record.updated_pages).toEqual([2])
    expect(record.slide_digests).toHaveLength(1)
    expect(record.slide_digests[0]!.before).not.toBe(record.slide_digests[0]!.after)
  })

  it('validates file-authored HTML and uses its layout for a page patch', async () => {
    const found = await discoverBrowserExecutable()
    if (found.executable === undefined) throw new Error('Chrome/Chromium is required')
    const resources = new SessionResourceRegistry()
    const browser = new BrowserRuntime(resources, found.executable)
    const owner = { agentId: 'patch-agent', sessionId: 'patch-session' }
    const htmlTools = captureTools(browser, resources)
    const draft = `${dirRel}/draft.html`
    const htmlCreate = htmlTools.get('html_create')!
    const htmlOutput = `${dirRel}/html-deck.pptx`
    const renderHtml = async (page2: string) => {
      const pages = ['HTML cover', page2, 'HTML closing'].map((text, i) =>
        `<section class="ppt-slide" data-page="${i + 1}"><h1 data-ppt-id="title-${i + 1}" data-ppt-kind="text">${text}</h1></section>`).join('')
      await writeFile(join(workspace.root, draft), `<!doctype html><html><head><style>
        html,body{margin:0}.ppt-slide{position:relative;width:1280px;height:720px;overflow:hidden;background:#fff;color:#111;font-family:Liter}
        h1{position:absolute;left:80px;top:100px;margin:0;width:1000px;height:80px;font-size:44px}
        </style></head><body>${pages}</body></html>`)
      return htmlCreate.execute({ outline_path: outlineArg(), draft_path: draft }, exec) as Promise<{ html_path: string; preview_paths: string[] }>
    }
    try {
      await writeFile(join(workspace.root, draft), Buffer.alloc(5 * 1024 * 1024 + 1, 32))
      await expect(htmlCreate.execute({ outline_path: outlineArg(), draft_path: draft }, exec))
        .rejects.toMatchObject({ code: 'PPT_RESOURCE_LIMIT' })
      const baseline = await renderHtml('HTML baseline')
      expect(baseline.preview_paths).toHaveLength(3)
      await createPptx(browser, owner, workspace.root, baseline.html_path, outlineArg(), htmlOutput)
      const before = slides(await readFile(join(workspace.root, htmlOutput)))
      const updated = await renderHtml('HTML revised visual title')
      const result = await htmlTools.get('ppt_update')!.execute({
        pptx_path: htmlOutput, outline_path: outlineArg(), html_path: updated.html_path, pages: [2],
      }, exec)
      expect(result).toMatchObject({ mode: 'patch', updated_pages: [2], unchanged_pages: [1, 3] })
      const after = slides(await readFile(join(workspace.root, htmlOutput)))
      expect(after.get('ppt/slides/slide1.xml')).toBe(before.get('ppt/slides/slide1.xml'))
      expect(after.get('ppt/slides/slide2.xml')).toContain('HTML revised visual title')
      expect(after.get('ppt/slides/slide3.xml')).toBe(before.get('ppt/slides/slide3.xml'))
    } finally {
      await browser.dispose()
      await resources.dispose()
    }
  })

  it('rebuilds the whole deck when the outline no longer matches the page count', async () => {
    const outline = JSON.parse(await readFile(outlinePath, 'utf8')) as unknown[]
    outline.push({
      page: 4, type: 'content', title: 'Appendix',
      content: [{ kind: 'point', text: 'Extra page' }],
      style: { layout: 'title-content', background: 'light', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Body' },
    })
    await writeFile(outlinePath, JSON.stringify(outline, null, 2))
    await authorSvg()

    const update = tools.get('ppt_update')!
    const result = await update.execute({
      pptx_path: deckArg(), outline_path: outlineArg(), svg_path: svgArg(), pages: [4],
    }, exec) as { mode: string; page_count: number; warnings: string[]; report_status: string }

    expect(result.mode).toBe('full')
    expect(result.page_count).toBe(4)
    expect(result.warnings.join(' | ')).toContain('page(s)')
    expect(result.report_status).toBe('recomputed')
    expect(slides(new Uint8Array(await readFile(deckPath))).size).toBe(4)
  })

  it('rejects a page outside the deck instead of silently doing nothing', async () => {
    await editPage(2, 'Revenue revised')
    const update = tools.get('ppt_update')!
    await expect(update.execute({
      pptx_path: deckArg(), outline_path: outlineArg(), svg_path: svgArg(), pages: [7],
    }, exec)).rejects.toMatchObject({ code: 'PPT_UPDATE_INPUT_INVALID' })
  })

  it('requires an authored source for creation and reports the missing input', async () => {
    const output_path = `${dirRel}/new.pptx`
    await expect(tools.get('ppt_create')!.execute({ outline_path: outlineArg(), output_path }, exec))
      .rejects.toMatchObject({ code: 'PPT_CREATE_INPUT_INVALID', message: expect.stringContaining('html_path') })
    await expect(readFile(join(workspace.root, output_path))).rejects.toMatchObject({ code: 'ENOENT' })
    await expect(tools.get('ppt_create')!.execute({ outline_path: outlineArg(), output_path, html_path: 'fake.html', svg_path: svgArg() }, exec))
      .rejects.toMatchObject({ code: 'PPT_CREATE_INPUT_INVALID' })
  })

  it('requires an authored source for updating without touching the original deck', async () => {
    const before = await readFile(deckPath)
    await expect(tools.get('ppt_update')!.execute({ pptx_path: deckArg(), outline_path: outlineArg(), pages: [2] }, exec))
      .rejects.toMatchObject({ code: 'PPT_UPDATE_INPUT_INVALID', message: expect.stringContaining('html_path') })
    expect(await readFile(deckPath)).toEqual(before)
  })

  it('binds the new report to the revised deck when saving a copy', async () => {
    const before = await readFile(deckPath)
    const output_path = `${dirRel}/revision.pptx`
    await editPage(2, 'Revision should not alter the original')
    await tools.get('ppt_update')!.execute({
      pptx_path: deckArg(), outline_path: outlineArg(), svg_path: svgArg(), pages: [2], output_path,
    }, exec)
    expect(await readFile(deckPath)).toEqual(before)
    expect(JSON.parse(await readFile(join(artifactDir, 'report.json'), 'utf8'))).toMatchObject({
      pptx_path: output_path, pptx_sha256: expect.stringMatching(/^[0-9a-f]{64}$/u), render_status: 'not_performed',
    })
  })

  it('rejects an explicit source type that conflicts with the design file', async () => {
    const update = tools.get('ppt_update')!
    await expect(update.execute({
      pptx_path: deckArg(), outline_path: outlineArg(), pages: [1], source: 'html', svg_path: `${dirRel}/deck.svg`,
    }, exec)).rejects.toMatchObject({ code: 'PPT_UPDATE_INPUT_INVALID' })
  })
})
