import { copyFile, mkdir, mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { BrowserRuntime } from '../../src/browser.ts'
import { discoverBrowserExecutable } from '../../src/browser-discovery.ts'
import { listInstalledFonts } from '../../src/font-files.ts'
import { registeredFont } from '../../src/fonts.ts'
import { createHtmlDeck } from '../../src/html.ts'
import { writePptOutline } from '../../src/outline.ts'
import { systemFontDirectories } from '../../src/platform.ts'
import { QualityRuntime } from '../../src/quality.ts'
import { SessionResourceRegistry } from '../../src/session-resources.ts'
import { apply as applyTools } from '../../src/tools.ts'
import { createTestWorkspace, type TestWorkspace } from '../helpers/workspace.ts'
import { MINIMAL_ART_DIRECTION } from '../fixtures/minimal-art-direction.ts'

const owner = { agentId: 'html-agent', sessionId: 'html-session' }

/** Captures the tool definitions `apply` registers with the minimal runtime the font workflow touches. */
function captureTools(browser: BrowserRuntime, resources: SessionResourceRegistry, fontDirs: readonly string[]) {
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
      options: { fontDirs },
    },
  }
  applyTools(ctx as never)
  return definitions
}

function deckHtml(extraCss = ''): string {
  return `<!doctype html><html><head><style>
    html,body{margin:0;padding:0;background:#fff}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#fff;color:#111}
    .title{position:absolute;left:80px;top:70px;width:1120px;height:90px;font-size:52px;line-height:1.1}
    .body{position:absolute;left:80px;top:200px;width:900px;height:160px;font-size:28px;line-height:1.4}
    ${extraCss}</style></head><body><section class="ppt-slide" data-page="1">
      <h1 class="title" data-ppt-id="title" data-ppt-kind="text" data-ppt-z="2">Validated HTML</h1>
      <p class="body" data-ppt-id="body" data-ppt-kind="text" data-ppt-z="1">A concise supporting statement.</p>
    </section></body></html>`
}

/** One-page deck on a white field for the contrast-field tests. */
function fieldDeck(css: string, body: string): string {
  return `<!doctype html><html><head><style>
    html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#FFFFFF;color:#111318}
    ${css}</style></head><body><section class="ppt-slide" data-page="1">${body}</section></body></html>`
}

describe('HTML browser preview and layout validation', () => {
  let workspace: TestWorkspace
  let resources: SessionResourceRegistry
  let browser: BrowserRuntime
  let outlinePath: string

  beforeEach(async () => {
    workspace = await createTestWorkspace('dsh-ppt-html-')
    const result = await writePptOutline(workspace.root, 'HTML Preview', [{
      page: 1, type: 'content', title: 'Validated HTML', content: [{ kind: 'point', text: 'A concise supporting statement.' }],
      style: { layout: 'title-content', background: 'light', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Simple' },
    }])
    outlinePath = result.outline_path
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

  it('commits deck.html only after rendering a 1280x720 page preview', async () => {
    const result = await createHtmlDeck(browser, owner, workspace.root, outlinePath, deckHtml())
    expect(result).toMatchObject({ page_count: 1, external_resources: 'none', fonts: ['Liter'] })
    expect(result.preview_paths).toHaveLength(1)
    expect(await readFile(`${workspace.root}/${result.html_path}`, 'utf8')).toContain('data-ppt-id="title"')
    // The Refactoring UI audit runs in legacy mode too; raw browser samples never persist.
    const evidence = JSON.parse(await readFile(`${workspace.root}/${result.design_validation_path}`, 'utf8'))
    expect(evidence.mode).toBe('legacy')
    expect(evidence.checks).toContain('refactoring-ui-laws')
    expect(evidence.pages.every((page: Record<string, unknown>) => !('sample' in page))).toBe(true)
  })

  it('automatically loads the adjacent Art Direction when no explicit path was supplied', async () => {
    const plan = join(workspace.root, dirname(outlinePath), 'design-plan.json')
    await writeFile(plan, '{}')
    await expect(createHtmlDeck(browser, owner, workspace.root, outlinePath, deckHtml()))
      .rejects.toMatchObject({ code: 'PPT_ART_DIRECTION_INVALID' })
  })

  it('replaces deck.html on a repeated call instead of refusing', async () => {
    // deck.html is this tool's own deterministic output; forcing the caller to
    // delete it between HTML edits turned every iteration into busywork.
    const first = await createHtmlDeck(browser, owner, workspace.root, outlinePath, deckHtml())
    const second = await createHtmlDeck(browser, owner, workspace.root, outlinePath, deckHtml('.body{color:#123456}'))
    expect(second.html_path).toBe(first.html_path)
    expect(await readFile(`${workspace.root}/${second.html_path}`, 'utf8')).toContain('#123456')
  })

  it('rejects text overflow and element bounds before committing deck.html', async () => {
    const overflowing = deckHtml('.body{width:20px;height:20px;white-space:nowrap}.title{left:1250px;width:200px}')
    await expect(createHtmlDeck(browser, owner, workspace.root, outlinePath, overflowing))
      .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
  })

  it('allows a pure text rotation but rejects scale, skew, off-center origins and transformed ancestors', async () => {
    const rotated = await createHtmlDeck(browser, owner, workspace.root, outlinePath, deckHtml('.title{transform:rotate(-6deg)}'))
    expect(rotated.preview_paths).toHaveLength(1)
    for (const css of [
      '.title{transform:scale(1.2)}',
      '.title{transform:skewX(8deg)}',
      '.title{transform:rotate(-6deg);transform-origin:0 0}',
    ]) {
      await expect(createHtmlDeck(browser, owner, workspace.root, outlinePath, deckHtml(css)))
        .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
    }
    const wrapped = `<!doctype html><html><head><style>
      html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#fff;color:#111}
      .wrap{position:absolute;left:80px;top:70px;width:1120px;height:90px;transform:rotate(2deg)}
      .title{margin:0;width:1120px;height:90px;font-size:52px;line-height:1.1}</style></head><body>
      <section class="ppt-slide" data-page="1"><div class="wrap"><h1 class="title" data-ppt-id="title" data-ppt-kind="text">Wrapped</h1></div></section>
      </body></html>`
    await expect(createHtmlDeck(browser, owner, workspace.root, outlinePath, wrapped))
      .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
    const rotatedShape = `<!doctype html><html><head><style>
      html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#fff;color:#111}
      .rule{position:absolute;left:100px;top:100px;width:600px;height:2px;background:#111;transform:rotate(-6deg)}</style></head><body>
      <section class="ppt-slide" data-page="1"><div class="rule" data-ppt-id="rule" data-ppt-kind="shape"></div></section>
      </body></html>`
    await expect(createHtmlDeck(browser, owner, workspace.root, outlinePath, rotatedShape))
      .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
  })

  it('renders a directed deck and persists browser-backed design fidelity evidence', async () => {
    const directedOutline = await writePptOutline(workspace.root, 'Directed HTML Preview', [{
      page: 1, type: 'content', title: 'Directed HTML', content: [{ kind: 'point', text: 'A deliberate visual anchor.' }],
      style: { layout: 'title-content', background: 'light', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Editorial hero' },
    }], 'ppt-output', undefined, MINIMAL_ART_DIRECTION)
    const directed = `<!doctype html><html><head><style>
      html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#F7F5F0;color:#111318}
      .anchor{position:absolute;left:80px;top:150px;width:720px;height:280px;font-size:56px;line-height:1.1}
    </style></head><body><section class="ppt-slide" data-page="1" data-art-composition="hero" data-art-density="low" data-art-background="base">
      <h1 class="anchor" data-ppt-id="anchor" data-ppt-kind="text" data-art-role="visual-anchor">A deliberate visual anchor.</h1>
    </section></body></html>`
    const result = await createHtmlDeck(
      browser, owner, workspace.root, directedOutline.outline_path, directed, undefined, directedOutline.design_plan_path,
    )
    expect(result).toMatchObject({ design_status: 'directed', design_findings: [] })
    const evidence = JSON.parse(await readFile(`${workspace.root}/${result.design_validation_path}`, 'utf8'))
    expect(evidence).toMatchObject({ mode: 'directed', pages: [{ page: 1, frameCount: 0 }] })
  })

  it('flags low-contrast body text and records the Refactoring UI check in directed mode', async () => {
    const contrastOutline = await writePptOutline(workspace.root, 'Contrast HTML Preview', [{
      page: 1, type: 'content', title: 'Contrast HTML', content: [{ kind: 'point', text: 'Low-contrast supporting copy.' }],
      style: { layout: 'title-content', background: 'light', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Editorial hero' },
    }], 'ppt-output', undefined, MINIMAL_ART_DIRECTION)
    // White field, mid-grey 20px body copy: 3.45:1, under the 4.5:1 normal-text floor.
    const lowContrast = `<!doctype html><html><head><style>
      html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#FFFFFF;color:#111318}
      .anchor{position:absolute;left:80px;top:120px;width:720px;height:280px;font-size:56px;line-height:1.1}
      .body{position:absolute;left:80px;top:480px;width:720px;height:80px;font-size:20px;line-height:1.4;color:#8A8A8A}
      .faint{position:absolute;left:80px;top:580px;width:720px;height:40px;font-size:20px;line-height:1.4;color:#111318;opacity:0.45}
    </style></head><body><section class="ppt-slide" data-page="1" data-art-composition="hero" data-art-density="low" data-art-background="base">
      <h1 class="anchor" data-ppt-id="anchor" data-ppt-kind="text" data-art-role="visual-anchor">A deliberate visual anchor.</h1>
      <p class="body" data-ppt-id="body" data-ppt-kind="text" data-art-role="body">Supporting copy that sits too close in tone to the page.</p>
      <p class="faint" data-ppt-id="faint" data-ppt-kind="text" data-art-role="body">A dimmed line that only reads at 45% opacity.</p>
    </section></body></html>`
    const result = await createHtmlDeck(
      browser, owner, workspace.root, contrastOutline.outline_path, lowContrast, undefined, contrastOutline.design_plan_path,
    )
    expect(result.design_status).toBe('directed')
    const contrast = result.design_findings.find(finding => finding.code === 'RUI_CONTRAST_LOW')
    expect(contrast?.page).toBe(1)
    expect(contrast?.message).toContain('body contrast')
    // Contrast is measured on the composited colour: an opacity-dimmed page text
    // is listed too, not just one that declares a pale colour.
    expect(contrast?.message).toContain('faint')
    const evidence = JSON.parse(await readFile(`${workspace.root}/${result.design_validation_path}`, 'utf8'))
    expect(evidence.mode).toBe('directed')
    expect(evidence.checks).toContain('refactoring-ui-laws')
    expect(evidence.findings).toContainEqual(expect.objectContaining({ code: 'RUI_CONTRAST_LOW', page: 1 }))
    expect(evidence.pages[0]).not.toHaveProperty('sample')
  })

  it('uses solid sibling panels behind text as the contrast field', async () => {
    // Light copy on an ink slab used to be judged against the white page and
    // reported as low contrast; the slab is its field instead.
    const source = fieldDeck(`
      .slab{position:absolute;top:100px;width:540px;height:280px}
      .ink{left:60px;background:#0A0A0A}
      .yellow{left:660px;background:#F5D400}
      .label{position:absolute;top:200px;width:460px;height:70px;margin:0;font-size:44px;line-height:1.1}
      .on-ink{left:100px;color:#F2F0E8}
      .on-yellow{left:700px;color:#111318}
    `, `
      <div class="slab ink" data-ppt-id="ink" data-ppt-kind="shape"></div>
      <div class="slab yellow" data-ppt-id="yellow" data-ppt-kind="shape"></div>
      <h1 class="label on-ink" data-ppt-id="on-ink" data-ppt-kind="text">Light on ink</h1>
      <h1 class="label on-yellow" data-ppt-id="on-yellow" data-ppt-kind="text">Ink on yellow</h1>
    `)
    const result = await createHtmlDeck(browser, owner, workspace.root, outlinePath, source)
    expect(result.design_findings.filter(finding => finding.code === 'RUI_CONTRAST_LOW' || finding.code === 'RUI_GREY_ON_COLOR')).toEqual([])
  })

  it('reads a solid fill nested inside a wrapper sibling as the field', async () => {
    const source = fieldDeck(`
      .wrap{position:absolute;left:60px;top:100px;width:540px;height:280px}
      .fill{width:100%;height:100%;background:#0A0A0A}
      .label{position:absolute;left:100px;top:200px;width:460px;height:70px;margin:0;font-size:44px;line-height:1.1;color:#F2F0E8}
    `, `
      <div class="wrap" data-ppt-id="wrap" data-ppt-kind="shape"><div class="fill"></div></div>
      <h1 class="label" data-ppt-id="label" data-ppt-kind="text">On wrapped ink</h1>
    `)
    const result = await createHtmlDeck(browser, owner, workspace.root, outlinePath, source)
    expect(result.design_findings.filter(finding => finding.code === 'RUI_CONTRAST_LOW')).toEqual([])
  })

  it('detects grey text on a coloured sibling panel', async () => {
    const source = fieldDeck(`
      .yellow{position:absolute;left:60px;top:100px;width:540px;height:280px;background:#F5D400}
      .grey{position:absolute;left:100px;top:200px;width:460px;height:60px;margin:0;font-size:20px;line-height:1.4;color:#8A8A8A}
    `, `
      <div class="yellow" data-ppt-id="yellow" data-ppt-kind="shape"></div>
      <p class="grey" data-ppt-id="grey" data-ppt-kind="text">Grey copy on a yellow panel.</p>
    `)
    const result = await createHtmlDeck(browser, owner, workspace.root, outlinePath, source)
    const grey = result.design_findings.find(finding => finding.code === 'RUI_GREY_ON_COLOR')
    expect(grey?.message).toContain('grey is grey text on a coloured field')
  })

  it('takes the topmost solid panel by z-index and DOM order', async () => {
    const css = (inkZ: number, yellowZ: number) => `
      .panel{position:absolute;left:60px;top:100px;width:540px;height:280px}
      .ink{background:#0A0A0A;z-index:${inkZ}}
      .yellow{background:#F5D400;z-index:${yellowZ}}
      .label{position:absolute;left:100px;top:200px;width:460px;height:70px;margin:0;font-size:44px;line-height:1.1;color:#F2F0E8;z-index:3}
    `
    const body = `
      <div class="panel ink" data-ppt-id="ink" data-ppt-kind="shape"></div>
      <div class="panel yellow" data-ppt-id="yellow" data-ppt-kind="shape"></div>
      <h1 class="label" data-ppt-id="label" data-ppt-kind="text">Top panel</h1>
    `
    // Ink is earlier in DOM order but wins on z-index: light text stays legible.
    const inkOnTop = await createHtmlDeck(browser, owner, workspace.root, outlinePath, fieldDeck(css(2, 1), body))
    expect(inkOnTop.design_findings.find(finding => finding.code === 'RUI_CONTRAST_LOW')).toBeUndefined()
    // Yellow on top of ink: light text on yellow fails the contrast floor.
    const yellowOnTop = await createHtmlDeck(browser, owner, workspace.root, outlinePath, fieldDeck(css(1, 2), body))
    expect(yellowOnTop.design_findings.find(finding => finding.code === 'RUI_CONTRAST_LOW')?.message).toContain('label')
  })

  it('honours an explicit data-art-on colour or element id as the field', async () => {
    const source = fieldDeck(`
      .ink{position:absolute;left:60px;top:100px;width:540px;height:280px;background:#0A0A0A}
      .label{position:absolute;left:700px;top:200px;width:460px;height:70px;margin:0;font-size:44px;line-height:1.1;color:#F2F0E8}
      .declared{position:absolute;left:700px;top:400px;width:460px;height:60px;margin:0;font-size:20px;line-height:1.4;color:#8A8A8A}
    `, `
      <div class="ink" data-ppt-id="ink" data-ppt-kind="shape"></div>
      <h1 class="label" data-ppt-id="by-id" data-ppt-kind="text" data-art-on="ink">Named panel</h1>
      <p class="declared" data-ppt-id="by-hex" data-ppt-kind="text" data-art-on="#F5D400">Grey copy on a declared yellow field.</p>
    `)
    const result = await createHtmlDeck(browser, owner, workspace.root, outlinePath, source)
    // The named panel does not overlap the text, so only data-art-on can find it.
    expect(result.design_findings.find(finding => finding.code === 'RUI_CONTRAST_LOW')?.message ?? '').not.toContain('by-id')
    expect(result.design_findings.find(finding => finding.code === 'RUI_GREY_ON_COLOR')?.message).toContain('by-hex')
  })

  it('treats a covering gradient sibling as an unknown field and ignores low-opacity panels', async () => {
    const source = fieldDeck(`
      .gradient{position:absolute;left:60px;top:100px;width:540px;height:280px;background-image:linear-gradient(90deg,#0A0A0A,#1B1B1B)}
      .ghost{position:absolute;left:660px;top:100px;width:540px;height:280px;background:#0A0A0A;opacity:0.1}
      .label{position:absolute;top:200px;width:460px;height:70px;margin:0;font-size:44px;line-height:1.1;color:#F2F0E8}
      .over-gradient{left:100px}
      .over-ghost{left:700px}
    `, `
      <div class="gradient" data-ppt-id="gradient" data-ppt-kind="shape"></div>
      <div class="ghost" data-ppt-id="ghost" data-ppt-kind="shape"></div>
      <h1 class="label over-gradient" data-ppt-id="over-gradient" data-ppt-kind="text">Light on a gradient</h1>
      <h1 class="label over-ghost" data-ppt-id="over-ghost" data-ppt-kind="text">Light on a ghost</h1>
    `)
    const result = await createHtmlDeck(browser, owner, workspace.root, outlinePath, source)
    // The gradient makes the field unknown, so colour laws are skipped for that
    // copy; the ghost panel is ignored and the white page remains the field.
    const contrast = result.design_findings.find(finding => finding.code === 'RUI_CONTRAST_LOW')
    expect(contrast?.message).toContain('over-ghost')
    expect(contrast?.message ?? '').not.toContain('over-gradient')
  })

  it('reports an unknown field when a gradient sibling covers a solid panel', async () => {
    const source = fieldDeck(`
      .yellow{position:absolute;left:60px;top:100px;width:540px;height:280px;background:#F5D400}
      .gradient{position:absolute;left:60px;top:100px;width:540px;height:280px;background-image:linear-gradient(90deg,#0A0A0A,#1B1B1B)}
      .grey{position:absolute;left:100px;top:200px;width:460px;height:60px;margin:0;font-size:20px;line-height:1.4;color:#8A8A8A;z-index:3}
    `, `
      <div class="yellow" data-ppt-id="yellow" data-ppt-kind="shape"></div>
      <div class="gradient" data-ppt-id="gradient" data-ppt-kind="shape"></div>
      <p class="grey" data-ppt-id="grey" data-ppt-kind="text">Grey copy over a gradient panel.</p>
    `)
    const result = await createHtmlDeck(browser, owner, workspace.root, outlinePath, source)
    // The gradient sits above the yellow panel, so the field is unknown: neither
    // the lower yellow field nor the white page may be used for colour laws.
    expect(result.design_findings.filter(finding => finding.code === 'RUI_CONTRAST_LOW' || finding.code === 'RUI_GREY_ON_COLOR')).toEqual([])
  })

  it('ignores sibling panels dimmed by an ancestor opacity below 0.2', async () => {
    const source = fieldDeck(`
      .wrap{position:absolute;left:60px;top:100px;width:540px;height:280px;opacity:0.1}
      .fill{width:100%;height:100%;background:#0A0A0A}
      .label{position:absolute;left:100px;top:200px;width:460px;height:70px;margin:0;font-size:44px;line-height:1.1;color:#F2F0E8}
    `, `
      <div class="wrap" data-ppt-id="wrap" data-ppt-kind="shape"><div class="fill"></div></div>
      <h1 class="label" data-ppt-id="label" data-ppt-kind="text">On a ghost wrapper</h1>
    `)
    const result = await createHtmlDeck(browser, owner, workspace.root, outlinePath, source)
    // The wrapper's opacity dims the ink fill to a ghost, so the white page is
    // the field and the light copy is still reported.
    expect(result.design_findings.find(finding => finding.code === 'RUI_CONTRAST_LOW')?.message).toContain('label')
  })

  it('keeps full-page grids, frames and ghost layers out of the occupancy silhouette', async () => {
    const source = `<!doctype html><html><head><style>
      html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#FFFFFF}
      .grid{position:absolute;left:8px;top:8px;width:1264px;height:704px;opacity:0.6;background-image:repeating-linear-gradient(0deg,#000 0 1px,transparent 1px 40px),repeating-linear-gradient(90deg,#000 0 1px,transparent 1px 40px)}
      .motif{position:absolute;left:0;top:0;width:1264px;height:704px}
      .frame{position:absolute;left:100px;top:100px;width:1080px;height:520px;border:1px solid #111}
      .ghost{position:absolute;left:800px;top:400px;width:320px;height:220px;background:#F5D400;opacity:0.1}
      .block{position:absolute;left:100px;top:60px;width:200px;height:80px;background:#0A0A0A}
    </style></head><body><section class="ppt-slide" data-page="1">
      <div class="grid" data-ppt-id="grid" data-ppt-kind="shape"></div>
      <svg class="motif" data-ppt-id="motif" data-ppt-kind="svg" viewBox="0 0 100 100"><rect x="0" y="0" width="100" height="100" fill="none"/></svg>
      <div class="frame" data-ppt-id="frame" data-ppt-kind="shape" data-art-role="frame"></div>
      <div class="ghost" data-ppt-id="ghost" data-ppt-kind="shape"></div>
      <div class="block" data-ppt-id="block" data-ppt-kind="shape"></div>
    </section></body></html>`
    const target = join(workspace.root, 'ppt-output', 'occupancy.html')
    await mkdir(dirname(target), { recursive: true })
    await writeFile(target, source)
    const rendered = await browser.renderHtmlPreview(owner, workspace.root, target, 'ppt-output/preview-occupancy', 1, ['Liter'])
    // Only the content block in the top-left cell survives the page furniture.
    expect(rendered.designPages[0]!.occupancy).toEqual([1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0])
  })

  it('resolves sibling fields independently on each page of a multi-page deck', async () => {
    const source = `<!doctype html><html><head><style>
      html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#FFFFFF}
      .panel{position:absolute;left:60px;top:100px;width:540px;height:280px}
      .ink{background:#0A0A0A}
      .yellow{background:#F5D400}
      .label{position:absolute;left:100px;top:200px;width:460px;height:70px;margin:0;font-size:44px;line-height:1.1}
      .on-ink{color:#F2F0E8}
      .on-yellow{color:#111318}
    </style></head><body>
      <section class="ppt-slide" data-page="1">
        <div class="panel ink" data-ppt-id="ink-1" data-ppt-kind="shape"></div>
        <h1 class="label on-ink" data-ppt-id="label-1" data-ppt-kind="text">Page one</h1>
      </section>
      <section class="ppt-slide" data-page="2">
        <div class="panel yellow" data-ppt-id="yellow-2" data-ppt-kind="shape"></div>
        <h1 class="label on-yellow" data-ppt-id="label-2" data-ppt-kind="text">Page two</h1>
      </section>
    </body></html>`
    const target = join(workspace.root, 'ppt-output', 'fields.html')
    await mkdir(dirname(target), { recursive: true })
    await writeFile(target, source)
    const rendered = await browser.renderHtmlPreview(owner, workspace.root, target, 'ppt-output/preview-fields', 2, ['Liter'])
    // Per-pass style and order caches must not leak one page's panel onto another.
    expect(rendered.designPages.map(page => page.sample.texts[0]?.background)).toEqual([
      { r: 10, g: 10, b: 10 },
      { r: 245, g: 212, b: 0 },
    ])
  })

  it('escalates Refactoring UI warnings under strict_design even without a design plan', async () => {
    const error = await createHtmlDeck(
      browser, owner, workspace.root, outlinePath,
      deckHtml('.body{color:#8A8A8A;font-size:20px}'),
      undefined, undefined, true,
    ).then(
      () => { throw new Error('expected strict design validation to fail') },
      (thrown: unknown) => thrown as { code?: string; details?: { issues?: Array<{ code?: string }> } },
    )
    expect(error.code).toBe('HTML_CREATE_VALIDATION_FAILED')
    expect(error.details?.issues?.some(issue => issue.code === 'RUI_CONTRAST_LOW')).toBe(true)
  })

  it('counts one visual line once when a smaller inline run shares it', async () => {
    // A 12px run inside a 24px line must not be read as a second line: that
    // misread would trip the multi-line rules on perfectly ordinary copy.
    const mixed = `<!doctype html><html><head><style>
      html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#FFFFFF;color:#111318}
      .body{position:absolute;left:80px;top:120px;width:900px;height:60px;margin:0;font-size:24px;line-height:1.25}
    </style></head><body><section class="ppt-slide" data-page="1">
      <p class="body" data-ppt-id="body" data-ppt-kind="text" data-art-role="body">Revenue grew <span style="font-size:12px">year on year</span> in every region we serve.</p>
    </section></body></html>`
    const result = await createHtmlDeck(browser, owner, workspace.root, outlinePath, mixed)
    expect(result.design_findings).toEqual([])
  })

  it('carries an installed font from ppt_fonts through ppt_outline into html_create', async () => {
    const systemDir = systemFontDirectories(process.platform)[0]!
    const names = await readdir(systemDir).catch(() => [] as string[])
    const candidates = names.filter(name => /\.(?:ttf|otf|ttc)$/iu.test(name)).slice(0, 8)
    if (candidates.length === 0) return
    const fontsDir = await mkdtemp(join(tmpdir(), 'dsh-ppt-installed-fonts-'))
    try {
      for (const name of candidates) await copyFile(join(systemDir, name), join(fontsDir, basename(name)))
      const faces = (await listInstalledFonts([fontsDir], 'linux')).filter(face => face.file.startsWith(fontsDir))
      const face = faces.find(candidate => registeredFont(candidate.family) === undefined && candidate.supportsLatin)
      if (face === undefined) return
      const family = face.family
      const tools = captureTools(browser, resources, [fontsDir])
      const exec = { agent: { id: owner.agentId, session: { header: { cwd: workspace.root } } } }

      const inventory = await tools.get('ppt_fonts')!.execute({ scope: 'installed', limit: 2000 }, exec) as {
        scope: string
        installed_faces: Array<{ family: string }>
      }
      expect(inventory.scope).toBe('installed')
      expect(inventory.installed_faces.map(entry => entry.family)).toContain(family)

      const outline = await tools.get('ppt_outline')!.execute({
        artifact_title: 'Installed Font Deck',
        slides: [{
          page: 1, type: 'content', title: 'Installed font', content: [{ kind: 'point', text: 'A point' }],
          style: {
            layout: 'title-content', background: 'light', accent: '#2563EB',
            title_font: family, body_font: family, visual_direction: 'Simple',
          },
        }],
      }, exec) as { outline_path: string; fonts: string[]; warnings: string[] }
      expect(outline.fonts).toContain(family)
      expect(outline.warnings.some(warning => warning.startsWith('FONT_FALLBACK'))).toBe(false)
      const stored = JSON.parse(await readFile(`${workspace.root}/${outline.outline_path}`, 'utf8')) as Array<{
        style: { title_font: string; body_font: string }
      }>
      expect(stored[0]!.style).toMatchObject({ title_font: family, body_font: family })

      const source = `<!doctype html><html><head><style>
        html,body{margin:0;padding:0;background:#fff}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:${JSON.stringify(family)};background:#fff;color:#111}
        .title{position:absolute;left:80px;top:70px;width:1120px;height:90px;font-size:52px;line-height:1.1}
        .body{position:absolute;left:80px;top:200px;width:900px;height:160px;font-size:28px;line-height:1.4}
      </style></head><body><section class="ppt-slide" data-page="1">
        <h1 class="title" data-ppt-id="title" data-ppt-kind="text" data-ppt-z="2">Installed font</h1>
        <p class="body" data-ppt-id="body" data-ppt-kind="text" data-ppt-z="1">A point</p>
      </section></body></html>`
      const created = await tools.get('html_create')!.execute({ outline_path: outline.outline_path, html: source }, exec) as {
        page_count: number
        fonts: string[]
        preview_paths: string[]
      }
      expect(created).toMatchObject({ page_count: 1 })
      expect(created.fonts).toContain(family)
      expect(created.preview_paths).toHaveLength(1)
    } finally {
      await rm(fontsDir, { recursive: true, force: true })
    }
  }, 120_000)
})
