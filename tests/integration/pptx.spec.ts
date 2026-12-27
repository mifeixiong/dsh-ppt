import { access, mkdir, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { strFromU8, unzipSync } from 'fflate'
import sharp from 'sharp'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { BrowserRuntime } from '../../src/browser.ts'
import { discoverBrowserExecutable } from '../../src/browser-discovery.ts'
import { createHtmlDeck } from '../../src/html.ts'
import { writePptOutline } from '../../src/outline.ts'
import { createPptx, inspectPptxPackage } from '../../src/pptx.ts'
import { SessionResourceRegistry } from '../../src/session-resources.ts'
import { QualityRuntime } from '../../src/quality.ts'
import { PPT_NATIVE_TOOL_NAMES } from '../../src/schemas.ts'
import { createPptxFromSvg } from '../../src/svg-lane.ts'
import { apply as applyTools, requestedNativeBackends } from '../../src/tools.ts'
import { createTestWorkspace, type TestWorkspace } from '../helpers/workspace.ts'

const owner = { agentId: 'pptx-agent', sessionId: 'pptx-session' }

// The workflow tests need to simulate a splice that produces an unreadable
// package; every other caller keeps the real patch implementation.
const patchMock = vi.hoisted(() => ({ corruptSplice: false }))
vi.mock('../../src/patch.ts', async (importOriginal) => {
  const actual = await importOriginal<typeof import('../../src/patch.ts')>()
  return {
    ...actual,
    splicePptxPages: (...args: Parameters<typeof actual.splicePptxPages>) => {
      const result = actual.splicePptxPages(...args)
      return patchMock.corruptSplice ? { bytes: new Uint8Array([0, 1, 2, 3]), report: result.report } : result
    },
  }
})

// The overwrite transaction test needs one commit rename to fail after the deck
// has already been installed. Every other call delegates to the real rename.
const fsMock = vi.hoisted(() => ({ failRename: undefined as ((from: string, to: string) => boolean) | undefined }))
vi.mock('node:fs/promises', async (importOriginal) => {
  const actual = await importOriginal<typeof import('node:fs/promises')>()
  return {
    ...actual,
    rename: (async (from: string, to: string) => {
      if (fsMock.failRename?.(from, to)) throw new Error('simulated rename failure')
      return actual.rename(from, to)
    }) as typeof actual.rename,
  }
})

describe('editable PPTX generation', () => {
  let workspace: TestWorkspace
  let resources: SessionResourceRegistry
  let browser: BrowserRuntime

  beforeEach(async () => {
    workspace = await createTestWorkspace('dsh-ppt-pptx-')
    resources = new SessionResourceRegistry()
    const found = await discoverBrowserExecutable()
    if (found.executable === undefined) throw new Error('Chrome/Chromium is required')
    browser = new BrowserRuntime(resources, found.executable)
  })

  afterEach(async () => {
    await browser.dispose()
    await resources.dispose()
    await workspace.cleanup()
  })

  async function makeOutline(title: string) {
    return writePptOutline(workspace.root, title, [{
      page: 1, type: 'content', title, content: [
        { kind: 'point', text: 'Editable native objects' },
        { kind: 'note', purpose: 'speaker', text: 'Speaker note survives' },
        { kind: 'note', purpose: 'production', text: 'Production note must stay internal' },
      ],
      style: { layout: 'title-content', background: 'light', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Layered objects' },
    }])
  }

  it('extracts deterministic IR and writes editable text, shape, image, SVG, table, crop, z-order, and speaker notes', async () => {
    const outline = await makeOutline('Editable deck')
    const root = join(workspace.root, outline.artifact_dir)
    const imagePath = join(root, 'assets', 'images', 'photo.png')
    await writeFile(imagePath, await sharp({ create: { width: 320, height: 180, channels: 4, background: '#6699CC' } }).png().toBuffer())
    const source = `<!doctype html><html><head><style>
      html,body{margin:0;padding:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#112233;color:#111111}
      .title{position:absolute;left:60px;top:40px;width:900px;height:70px;margin:0;font-size:48px;line-height:1.1;letter-spacing:1px;text-transform:uppercase}
      .shape{position:absolute;left:60px;top:150px;width:180px;height:90px;background:#2563EB;border-radius:18px}
      .photo{position:absolute;left:280px;top:140px;width:300px;height:190px;object-fit:cover;object-position:center}
      .icon{position:absolute;left:620px;top:150px;width:120px;height:120px}
      .table{position:absolute;left:60px;top:380px;width:680px;height:180px;font-size:20px;line-height:1.2;border:1px solid #999999;background:#FFFFFF;color:#111111}
      .rule{position:absolute;left:60px;top:600px;width:600px;height:1px;background:#C9B48A}
      td{padding:6px;border:1px solid #999999}</style></head><body><section class="ppt-slide" data-page="1">
      <h1 class="title" data-ppt-id="title" data-ppt-kind="text" data-ppt-z="1">Editable <span style="font-weight:700">Native</span></h1>
      <div class="shape" data-ppt-id="accent-shape" data-ppt-kind="shape" data-ppt-z="2"></div>
      <img class="photo" data-ppt-id="photo" data-ppt-kind="image" data-ppt-z="3" src="assets/images/photo.png">
      <svg class="icon" data-ppt-id="icon" data-ppt-kind="svg" data-ppt-z="4" viewBox="0 0 100 100"><circle cx="50" cy="50" r="40" fill="#F97316"/></svg>
      <table class="table" data-ppt-id="data-table" data-ppt-kind="table" data-ppt-z="5"><tr><td>A</td><td>B</td></tr><tr><td>1</td><td>2</td></tr></table>
      <div class="rule" data-ppt-id="hairline" data-ppt-kind="shape" data-ppt-z="6"></div>
      </section></body></html>`
    await createHtmlDeck(browser, owner, workspace.root, outline.outline_path, source)
    const ir = await browser.extractDeckIr(owner, workspace.root, `${outline.artifact_dir}/deck.html`, 1)
    expect(ir.slides[0]?.elements.map(item => [item.id, item.box.x, item.box.y])).toEqual([
      ['title', 60, 40], ['accent-shape', 60, 150], ['photo', 280, 140], ['icon', 620, 150], ['data-table', 60, 380], ['hairline', 60, 600],
    ])
    expect(ir.slides[0]?.background).toEqual({ color: 'rgb(17, 34, 51)', image: 'none' })
    const result = await createPptx(
      browser, owner, workspace.root, `${outline.artifact_dir}/deck.html`, outline.outline_path, `${outline.artifact_dir}/deck.pptx`, 'reject',
    )
    expect(result).toMatchObject({ page_count: 1, native_element_count: 6, rasterized_elements: [], structural_status: 'passed' })
    const bytes = new Uint8Array(await readFile(join(workspace.root, result.pptx_path)))
    expect(inspectPptxPackage(bytes, 1)).toMatchObject({ pageCount: 1, widthEmu: 12_192_000, heightEmu: 6_858_000 })
    const files = unzipSync(bytes)
    const slideXml = strFromU8(files['ppt/slides/slide1.xml']!)
    expect(slideXml).toMatch(/<p:bg>[\s\S]*<a:srgbClr val="112233"\/>[\s\S]*<\/p:bg>/u)
    // CSS casing and tracking are visual, so the IR has to carry them as text
    // and run properties or the exported slide loses the label treatment.
    expect(slideXml).toContain('EDITABLE')
    expect(slideXml).toContain('spc="75"')
    expect(slideXml).toContain('<a:tbl>')
    expect(slideXml).toContain('<p:pic>')
    expect(slideXml).toContain('<a:srcRect')
    expect(slideXml).toContain('<a:off x="571500" y="381000"/>')
    // A 1px rule must stay a filled rectangle; a PowerPoint line shape with no
    // stroke silently vanished and took every hairline rule with it.
    const hairline = /<p:sp>[\s\S]*?name="hairline"[\s\S]*?<\/p:sp>/u.exec(slideXml)?.[0]
    expect(hairline).toContain('prst="rect"')
    expect(hairline).toContain('C9B48A')
    expect(slideXml.indexOf('title')).toBeLessThan(slideXml.indexOf('accent-shape'))
    expect(slideXml.indexOf('accent-shape')).toBeLessThan(slideXml.indexOf('photo'))
    const allXml = Object.entries(files).filter(([name]) => name.endsWith('.xml')).map(([, data]) => strFromU8(data)).join('\n')
    expect(allXml).toContain('Speaker note survives')
    expect(allXml).not.toContain('Production note must stay internal')
  })

  it('carries a native linear-gradient slide background into the PPTX', async () => {
    const outline = await makeOutline('Gradient deck')
    const source = `<!doctype html><html><head><style>
      html,body{margin:0;padding:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:linear-gradient(160deg, #081120 0%, #10294D 55%, #0B3A6B 100%);color:#111111}
      .title{position:absolute;left:60px;top:40px;width:900px;height:70px;margin:0;font-size:48px;line-height:1.1}</style></head><body>
      <section class="ppt-slide" data-page="1"><h1 class="title" data-ppt-id="title" data-ppt-kind="text" data-ppt-z="1">Gradient</h1></section>
      </body></html>`
    const created = await createHtmlDeck(browser, owner, workspace.root, outline.outline_path, source)
    expect(created.preview_paths).toHaveLength(1)
    await access(join(workspace.root, created.preview_paths[0]!))
    const ir = await browser.extractDeckIr(owner, workspace.root, `${outline.artifact_dir}/deck.html`, 1)
    expect(ir.slides[0]?.background?.image)
      .toBe('linear-gradient(160deg, rgb(8, 17, 32) 0%, rgb(16, 41, 77) 55%, rgb(11, 58, 107) 100%)')
    const result = await createPptx(
      browser, owner, workspace.root, `${outline.artifact_dir}/deck.html`, outline.outline_path, `${outline.artifact_dir}/deck.pptx`, 'reject',
    )
    expect(result).toMatchObject({ page_count: 1, structural_status: 'passed' })
    const bytes = new Uint8Array(await readFile(join(workspace.root, result.pptx_path)))
    expect(inspectPptxPackage(bytes, 1).pageCount).toBe(1)
    const slideXml = strFromU8(unzipSync(bytes)['ppt/slides/slide1.xml']!)
    expect(slideXml).toContain('<a:gradFill rotWithShape="1">')
    expect(slideXml).toContain('<a:srgbClr val="081120"/>')
    expect(slideXml).toContain('<a:srgbClr val="10294D"/>')
    expect(slideXml).toContain('<a:srgbClr val="0B3A6B"/>')
    expect(slideXml).toContain('<a:gs pos="55000">')
    expect(slideXml).toContain('ang="4200000"')
  })

  it('carries a pure text rotation and a low-opacity ghost layer into the PPTX', async () => {
    const outline = await makeOutline('Poster type deck')
    const source = `<!doctype html><html><head><style>
      html,body{margin:0;padding:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#FFFFFF;color:#111827}
      .ghost{position:absolute;left:80px;top:60px;width:1000px;height:160px;margin:0;font-size:96px;line-height:1.2;color:#111827;opacity:0.12}
      .title{position:absolute;left:220px;top:230px;width:600px;height:140px;margin:0;font-size:56px;line-height:1.2;transform:rotate(-7deg)}
      </style></head><body><section class="ppt-slide" data-page="1">
      <div class="ghost" data-ppt-id="ghost" data-ppt-kind="text" data-ppt-z="1">GHOST 背景</div>
      <h1 class="title" data-ppt-id="title" data-ppt-kind="text" data-ppt-z="2">Rotated</h1>
      </section></body></html>`
    const created = await createHtmlDeck(browser, owner, workspace.root, outline.outline_path, source)
    expect(created.preview_paths).toHaveLength(1)
    const ir = await browser.extractDeckIr(owner, workspace.root, `${outline.artifact_dir}/deck.html`, 1)
    const ghost = ir.slides[0]?.elements.find(element => element.id === 'ghost')
    const title = ir.slides[0]?.elements.find(element => element.id === 'title')
    expect(ghost?.style.opacity).toBeCloseTo(0.12, 2)
    expect(title?.style.rotationDeg).toBeCloseTo(-7, 2)
    const result = await createPptx(
      browser, owner, workspace.root, `${outline.artifact_dir}/deck.html`, outline.outline_path, `${outline.artifact_dir}/deck.pptx`, 'reject',
    )
    expect(result).toMatchObject({ page_count: 1, structural_status: 'passed' })
    const slideXml = strFromU8(unzipSync(new Uint8Array(await readFile(join(workspace.root, result.pptx_path))))['ppt/slides/slide1.xml']!)
    expect(slideXml).toContain('<a:xfrm rot="-420000">')
    expect(slideXml).toContain('<a:alpha val="12000"/>')
  })

  it('rejects unsupported leaves by default and rasterizes only the authorized element', async () => {
    const outline = await makeOutline('Fallback deck')
    const source = `<!doctype html><html><head><style>html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter}.complex{position:absolute;left:100px;top:100px;width:240px;height:180px}</style></head><body>
      <section class="ppt-slide" data-page="1"><svg class="complex" data-ppt-id="complex" data-ppt-kind="svg" viewBox="0 0 100 100"><filter id="blur"><feGaussianBlur stdDeviation="3"/></filter><rect width="100" height="100" fill="#2563EB" filter="url(#blur)"/></svg></section>
      </body></html>`
    await createHtmlDeck(browser, owner, workspace.root, outline.outline_path, source)
    const output = `${outline.artifact_dir}/deck.pptx`
    await expect(createPptx(browser, owner, workspace.root, `${outline.artifact_dir}/deck.html`, outline.outline_path, output, 'reject'))
      .rejects.toMatchObject({ code: 'PPT_CREATE_UNSUPPORTED_ELEMENT' })
    await expect(access(join(workspace.root, output))).rejects.toBeTruthy()
    const result = await createPptx(browser, owner, workspace.root, `${outline.artifact_dir}/deck.html`, outline.outline_path, output, 'rasterize-element')
    expect(result.rasterized_elements).toEqual([expect.objectContaining({ page: 1, element_id: 'complex', reason: 'complex SVG feature' })])
  })

  it('rejects missing assets and leaves no PPTX on cancellation', async () => {
    const outline = await makeOutline('Missing asset')
    const root = join(workspace.root, outline.artifact_dir)
    const imagePath = join(root, 'assets', 'images', 'soon-missing.png')
    await writeFile(imagePath, await sharp({ create: { width: 10, height: 10, channels: 4, background: '#000' } }).png().toBuffer())
    const source = `<!doctype html><html><head><style>html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter}.i{position:absolute;left:0;top:0;width:100px;height:100px;object-fit:contain}</style></head><body><section class="ppt-slide" data-page="1"><img class="i" src="assets/images/soon-missing.png" data-ppt-id="i" data-ppt-kind="image"></section></body></html>`
    await createHtmlDeck(browser, owner, workspace.root, outline.outline_path, source)
    await rm(imagePath)
    const output = `${outline.artifact_dir}/deck.pptx`
    await expect(createPptx(browser, owner, workspace.root, `${outline.artifact_dir}/deck.html`, outline.outline_path, output))
      .rejects.toMatchObject({ code: 'PPT_CREATE_ASSET_MISSING' })
    const controller = new AbortController(); controller.abort('user cancelled')
    await expect(createPptx(browser, owner, workspace.root, `${outline.artifact_dir}/deck.html`, outline.outline_path, output, 'reject', controller.signal))
      .rejects.toMatchObject({ code: 'PPT_CREATE_ABORTED' })
    await expect(access(join(workspace.root, output))).rejects.toBeTruthy()
  })
})

function captureWorkflowTools(resources = new SessionResourceRegistry()) {
  const definitions = new Map<string, {
    name: string
    parameters?: { properties?: Record<string, Record<string, unknown>> }
    execute: (args: Record<string, unknown>, exec: unknown) => Promise<unknown>
  }>()
  const listeners = new Map<string, (...args: never[]) => unknown>()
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
    on(event: string, listener: (...args: never[]) => unknown) {
      listeners.set(event, listener)
      return () => listeners.delete(event)
    },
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
  return { definitions, listeners, context }
}

function captureSurfaceFixture() {
  const definitions = new Map<string, { name: string }>()
  for (const name of PPT_NATIVE_TOOL_NAMES) definitions.set(name, { name })
  const denied = new Set<string>()
  const warnings: string[] = []
  let recorded: { visible: string[]; unexpected: string[] } | undefined
  let toolChange: (() => void) | undefined
  let preExecute: unknown
  const scopeSymbol = Symbol('dsh.scope')
  const context = {
    [scopeSymbol]: { id: 'workflow-surface-scope' },
    logger: { warn: (text: string) => { warnings.push(text) } },
    effect(factory: () => Generator<() => void>) {
      const effect = factory()
      const yielded = effect.next()
      return () => (yielded.done ? undefined : yielded.value())
    },
    on(event: string, listener: unknown) {
      if (event === 'tools/change') toolChange = listener as () => void
      if (event === 'tools/pre-execute') preExecute = listener
      return () => { if (event === 'tools/change') toolChange = undefined }
    },
    tools: {
      register(definition: { name: string }) {
        definitions.set(definition.name, definition)
        return () => definitions.delete(definition.name)
      },
      restrict(filter: { deny?: string[] }) {
        const deny = filter.deny ?? []
        if (deny.includes('run_code')) throw new Error('tools.restrict() cannot name reserved run_code')
        for (const name of deny) denied.add(name)
        return () => { for (const name of deny) denied.delete(name) }
      },
      getAll() {
        return [...definitions.values()].filter(definition => !denied.has(definition.name))
      },
    },
    pptRuntime: {
      options: {},
      recordToolSurface(value: { visible: string[]; unexpected: string[] }) { recorded = value },
    },
  }
  applyTools(context as never)
  return {
    context, definitions, denied, warnings,
    getRecorded: () => recorded, getToolChange: () => toolChange, getPreExecute: () => preExecute,
  }
}

describe('PPT tool workflow fixes', () => {
  let workspace: TestWorkspace
  const exec = { agent: { id: 'workflow-agent', session: { header: { cwd: '' } } } }

  beforeEach(async () => {
    workspace = await createTestWorkspace('dsh-ppt-workflow-')
    exec.agent.session.header.cwd = workspace.root
  })

  afterEach(async () => {
    patchMock.corruptSplice = false
    fsMock.failRename = undefined
    await workspace.cleanup()
  })

  async function makeSvgDeck(title = 'Workflow deck') {
    const outline = await writePptOutline(workspace.root, title, [1, 2].map(page => ({
      page, type: 'content', title: `Page ${page}`,
      content: [{ kind: 'point', text: `Point ${page}` }],
      style: { layout: 'title-content', background: 'light', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Clear' },
    })))
    const svgPath = `${outline.artifact_dir}/deck.svg`
    const groups = ['One', 'Two'].map((text, index) =>
      `<g data-page="${index + 1}" data-background="#FFFFFF"><text x="72" y="140" font-family="Liter" font-size="44" fill="#101010">${text}</text></g>`).join('')
    await writeFile(join(workspace.root, svgPath), `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720">${groups}</svg>`)
    const pptxPath = `${outline.artifact_dir}/deck.pptx`
    await createPptxFromSvg({ workspace: workspace.root, svg_path: svgPath, outline_path: outline.outline_path, output_path: pptxPath })
    return { outline, svgPath, pptxPath }
  }

  it('rejects effects when finalize_visual_review is set because the deck is not rebuilt', async () => {
    const { outline, pptxPath } = await makeSvgDeck()
    const create = captureWorkflowTools().definitions.get('ppt_create')!
    await expect(create.execute({
      outline_path: outline.outline_path, output_path: pptxPath, finalize_visual_review: true,
      effects: [{ page: 1, transition: { type: 'fade' } }],
    }, exec)).rejects.toMatchObject({ code: 'PPT_CREATE_INPUT_INVALID', message: expect.stringContaining('effects cannot be applied') })
  })

  it('falls back to a full rebuild when the spliced package fails structural validation', async () => {
    const { outline, svgPath, pptxPath } = await makeSvgDeck()
    const update = captureWorkflowTools().definitions.get('ppt_update')!
    patchMock.corruptSplice = true
    const result = await update.execute({
      pptx_path: pptxPath, outline_path: outline.outline_path, svg_path: svgPath, pages: [2],
    }, exec) as {
      mode: string; warnings: string[]; updated_pages: number[]; unchanged_pages: number[]; pptx_path: string
    }
    expect(result.mode).toBe('full')
    expect(result.updated_pages).toEqual([1, 2])
    expect(result.unchanged_pages).toEqual([])
    expect(result.warnings.join(' | ')).toContain('structural validation')
    expect(result.warnings.join(' | ')).toContain('whole deck was rebuilt')
    expect(inspectPptxPackage(new Uint8Array(await readFile(join(workspace.root, result.pptx_path))), 2).pageCount).toBe(2)
    const record = JSON.parse(await readFile(join(workspace.root, outline.artifact_dir, 'deck-patch.json'), 'utf8')) as {
      mode: string; warnings: string[]
    }
    expect(record.mode).toBe('full')
    expect(record.warnings.join(' | ')).toContain('structural validation')
  })

  it('trims ppt_image backends to the platform and only asks for approval when a native app is launched', async () => {
    const { definitions, listeners } = captureWorkflowTools()
    const expected = process.platform === 'darwin'
      ? ['auto', 'keynote', 'powerpoint', 'libreoffice']
      : process.platform === 'win32' ? ['auto', 'powerpoint', 'libreoffice'] : ['auto', 'libreoffice']
    expect(definitions.get('ppt_image')?.parameters?.properties?.backend?.enum).toEqual(expected)

    const policy = listeners.get('tools/pre-execute') as unknown as (
      exec: { name: string; arguments: unknown },
      next: () => Promise<{ kind: 'allow' }>,
    ) => Promise<{ kind: string; reason?: string }>
    expect(policy).toBeTypeOf('function')
    const allow = async () => ({ kind: 'allow' as const })
    expect(await policy({ name: 'ppt_image', arguments: { backend: 'libreoffice' } }, allow)).toEqual({ kind: 'allow' })
    const nativeAuto = await requestedNativeBackends(process.platform, 'auto')
    const decision = await policy({ name: 'ppt_image', arguments: { backend: 'auto' } }, allow)
    if (nativeAuto.length === 0) {
      expect(decision).toEqual({ kind: 'allow' })
    } else {
      expect(decision).toMatchObject({ kind: 'ask', reason: expect.stringMatching(/Keynote|PowerPoint/u) })
    }

    const present = async () => true
    const absent = async () => false
    expect(await requestedNativeBackends('darwin', 'auto', absent)).toEqual([])
    expect(await requestedNativeBackends('darwin', 'auto', present)).toEqual(['keynote', 'powerpoint'])
    expect(await requestedNativeBackends('darwin', 'libreoffice', present)).toEqual([])
    expect(await requestedNativeBackends('win32', 'auto', present)).toEqual(['powerpoint'])
    expect(await requestedNativeBackends('win32', 'keynote', present)).toEqual([])
    expect(await requestedNativeBackends('win32', 'powerpoint', absent)).toEqual([])
    expect(await requestedNativeBackends('linux', 'auto', present)).toEqual([])
    expect(await requestedNativeBackends('linux', 'keynote', present)).toEqual([])
  })

  it('denies a foreign tool that mounts after the preset instead of only reporting it', async () => {
    const fixture = captureSurfaceFixture()
    expect(fixture.getRecorded()?.unexpected).toEqual([])
    fixture.definitions.set('load_workspace_dependencies', { name: 'load_workspace_dependencies' })
    fixture.getToolChange()?.()
    for (let round = 0; round < 4; round += 1) await Promise.resolve()
    expect([...fixture.denied]).toEqual(['load_workspace_dependencies'])
    const visible = fixture.context.tools.getAll().map(tool => tool.name)
    expect(visible).not.toContain('load_workspace_dependencies')
    expect(fixture.getRecorded()?.visible ?? []).not.toContain('load_workspace_dependencies')
    expect(fixture.getRecorded()?.unexpected).toEqual([])
    expect(fixture.warnings.join(' | ')).toContain('denied 1 tool(s)')
    expect(fixture.warnings.join(' | ')).toContain('load_workspace_dependencies')
  })

  it('exposes artifact_dir on ppt_outline and requires a title only when allocating a new directory', async () => {
    const { definitions } = captureWorkflowTools()
    const outline = definitions.get('ppt_outline')!
    expect(outline.parameters?.properties?.artifact_dir).toBeDefined()
    expect(outline.parameters?.properties?.artifact_title?.required).not.toBe(true)
    const artDirection = outline.parameters?.properties?.art_direction as { description?: string } | undefined
    expect(artDirection?.description).toContain('palette')
    expect(artDirection?.description).toContain('visual_anchor')
    await expect(outline.execute({ slides: [] }, exec))
      .rejects.toMatchObject({ code: 'PPT_OUTLINE_INVALID', message: expect.stringContaining('artifact_title') })
  })

  it('refuses to overwrite by default and replaces a deck only after the temporary build passes validation', async () => {
    const { outline, svgPath, pptxPath } = await makeSvgDeck()
    const { definitions, context } = captureWorkflowTools()
    const create = definitions.get('ppt_create')!
    const artifact = join(workspace.root, outline.artifact_dir)
    const reportPath = join(artifact, 'report.json')
    const reviewPath = join(artifact, 'visual-review.json')
    const originalDeck = await readFile(join(workspace.root, pptxPath))
    await writeFile(reportPath, '{"sentinel":"report"}')
    await writeFile(reviewPath, '{"sentinel":"review"}')

    // Default overwrite=false refuses an existing deck before touching anything.
    await expect(create.execute({
      svg_path: svgPath, outline_path: outline.outline_path, output_path: pptxPath,
    }, exec)).rejects.toMatchObject({ code: 'PPT_OUTPUT_EXISTS' })
    expect(await readFile(join(workspace.root, pptxPath))).toEqual(originalDeck)
    expect(await readFile(reportPath, 'utf8')).toBe('{"sentinel":"report"}')
    expect(await readFile(reviewPath, 'utf8')).toBe('{"sentinel":"review"}')

    // A failure during validation must leave the previous deck, report, and review intact.
    const gate = vi.spyOn(context.pptRuntime.quality, 'evaluateStructural').mockRejectedValueOnce(new Error('quality gate failed'))
    await expect(create.execute({
      svg_path: svgPath, outline_path: outline.outline_path, output_path: pptxPath, overwrite: true,
    }, exec)).rejects.toThrow('quality gate failed')
    gate.mockRestore()
    expect(await readFile(join(workspace.root, pptxPath))).toEqual(originalDeck)
    expect(await readFile(reportPath, 'utf8')).toBe('{"sentinel":"report"}')
    expect(await readFile(reviewPath, 'utf8')).toBe('{"sentinel":"review"}')
    expect((await readdir(artifact)).filter(name => name.startsWith('.create.'))).toEqual([])

    // A validated rebuild replaces the deck atomically and rewrites report/review.
    const updatedSvg = (await readFile(join(workspace.root, svgPath), 'utf8')).replace('>One<', '>Updated One<')
    await writeFile(join(workspace.root, svgPath), updatedSvg)
    const rebuilt = await create.execute({
      svg_path: svgPath, outline_path: outline.outline_path, output_path: pptxPath, overwrite: true,
    }, exec) as { pptx_path: string; structural_status: string }
    const newDeck = await readFile(join(workspace.root, pptxPath))
    expect(newDeck.equals(originalDeck)).toBe(false)
    const slideXml = strFromU8(unzipSync(new Uint8Array(newDeck))['ppt/slides/slide1.xml']!)
    expect(slideXml).toContain('Updated One')
    expect(rebuilt.structural_status).toBe('passed')
    const report = JSON.parse(await readFile(reportPath, 'utf8')) as { pptx_path: string; structural_status: string }
    expect(report.pptx_path).toBe(pptxPath)
    expect(report.structural_status).toBe('passed')
    // The SVG lane evaluates structurally and never resets an authored review.
    expect(await readFile(reviewPath, 'utf8')).toBe('{"sentinel":"review"}')
    await access(join(artifact, 'visual-review.template.json'))
    expect((await readdir(artifact)).filter(name => name.startsWith('.create.'))).toEqual([])
  })

  it('skips the ppt_image approval prompt when the runtime allows native rendering', async () => {
    const fixture = captureWorkflowTools()
    const policy = fixture.listeners.get('tools/pre-execute') as unknown as (
      exec: { name: string; arguments: unknown },
      next: () => Promise<{ kind: 'allow' }>,
    ) => Promise<{ kind: string; reason?: string }>
    const allow = async () => ({ kind: 'allow' as const })
    ;(fixture.context.pptRuntime.options as { nativeRenderApproval?: string }).nativeRenderApproval = 'allow'
    expect(await policy({ name: 'ppt_image', arguments: { backend: 'auto' } }, allow)).toEqual({ kind: 'allow' })
  })

  it('restores previews, template, report, and review when an overwrite rebuild fails', async () => {
    const { outline, svgPath, pptxPath } = await makeSvgDeck()
    const { definitions, context } = captureWorkflowTools()
    const create = definitions.get('ppt_create')!
    const artifact = join(workspace.root, outline.artifact_dir)
    const previewDir = join(artifact, 'preview')
    await mkdir(join(previewDir, 'pptx'), { recursive: true })
    const files: Record<string, string> = {
      [join(previewDir, 'pptx', 'page-001.png')]: 'old-preview',
      [join(previewDir, 'pptx', 'render-manifest.json')]: 'old-manifest',
      [join(previewDir, 'contact-sheet-1.png')]: 'old-sheet',
      [join(previewDir, 'high-risk-page-001.png')]: 'old-risk',
      [join(previewDir, 'page-001.png')]: 'html-preview',
      [join(artifact, 'visual-review.template.json')]: 'old-template',
      [join(artifact, 'report.json')]: '{"sentinel":"report"}',
      [join(artifact, 'visual-review.json')]: '{"sentinel":"review"}',
    }
    for (const [path, content] of Object.entries(files)) await writeFile(path, content)
    const oldDeck = await readFile(join(workspace.root, pptxPath))
    const gate = vi.spyOn(context.pptRuntime.quality, 'evaluateStructural').mockImplementation(async () => {
      // Simulate evaluate() rewriting every generated artifact before failing.
      await mkdir(join(previewDir, 'pptx'), { recursive: true })
      await writeFile(join(previewDir, 'pptx', 'page-001.png'), 'new-preview')
      await writeFile(join(previewDir, 'pptx', 'render-manifest.json'), 'new-manifest')
      await writeFile(join(previewDir, 'contact-sheet-1.png'), 'new-sheet')
      await writeFile(join(previewDir, 'contact-sheet-2.png'), 'new-sheet-2')
      await writeFile(join(previewDir, 'high-risk-page-001.png'), 'new-risk')
      await writeFile(join(previewDir, 'high-risk-page-002.png'), 'new-risk-2')
      await writeFile(join(artifact, 'visual-review.template.json'), 'new-template')
      throw new Error('simulated quality failure')
    })
    await expect(create.execute({
      svg_path: svgPath, outline_path: outline.outline_path, output_path: pptxPath, overwrite: true,
    }, exec)).rejects.toThrow('simulated quality failure')
    gate.mockRestore()
    for (const [path, content] of Object.entries(files)) expect(await readFile(path, 'utf8')).toBe(content)
    expect(await readFile(join(workspace.root, pptxPath))).toEqual(oldDeck)
    await expect(access(join(previewDir, 'contact-sheet-2.png'))).rejects.toBeTruthy()
    await expect(access(join(previewDir, 'high-risk-page-002.png'))).rejects.toBeTruthy()
    expect((await readdir(artifact)).filter(name => name.startsWith('.create.'))).toEqual([])
  })

  it('rolls the deck and report back when a later commit rename fails', async () => {
    const { outline, svgPath, pptxPath } = await makeSvgDeck()
    const { definitions } = captureWorkflowTools()
    const create = definitions.get('ppt_create')!
    const artifact = join(workspace.root, outline.artifact_dir)
    const previewDir = join(artifact, 'preview')
    await mkdir(join(previewDir, 'pptx'), { recursive: true })
    const oldPreview = join(previewDir, 'pptx', 'page-001.png')
    await writeFile(oldPreview, 'old-preview')
    const reportPath = join(artifact, 'report.json')
    const templatePath = join(artifact, 'visual-review.template.json')
    const reviewPath = join(artifact, 'visual-review.json')
    await writeFile(reportPath, '{"sentinel":"report"}')
    await writeFile(templatePath, 'old-template')
    await writeFile(reviewPath, '{"sentinel":"review"}')
    const oldDeck = await readFile(join(workspace.root, pptxPath))
    // Fail only when the staged report is renamed onto the live report, after
    // the deck rename has already succeeded.
    fsMock.failRename = (from, to) => to === reportPath && from.includes('.staged')
    await expect(create.execute({
      svg_path: svgPath, outline_path: outline.outline_path, output_path: pptxPath, overwrite: true,
    }, exec)).rejects.toThrow('simulated rename failure')
    expect(await readFile(join(workspace.root, pptxPath))).toEqual(oldDeck)
    expect(await readFile(reportPath, 'utf8')).toBe('{"sentinel":"report"}')
    expect(await readFile(reviewPath, 'utf8')).toBe('{"sentinel":"review"}')
    expect(await readFile(templatePath, 'utf8')).toBe('old-template')
    expect(await readFile(oldPreview, 'utf8')).toBe('old-preview')
    expect((await readdir(artifact)).filter(name => name.startsWith('.create.'))).toEqual([])
  })
})
