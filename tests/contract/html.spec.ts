import { copyFile, mkdtemp, readdir, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { createHtmlDeck, validateDeckHtmlSource } from '../../src/html.ts'
import { validateArtDirection } from '../../src/art-direction.ts'
import { listInstalledFontFamilies } from '../../src/font-files.ts'
import { FONT_REGISTRY, fontNameKeys, fontNameMatches } from '../../src/fonts.ts'
import { writePptOutline } from '../../src/outline.ts'
import { systemFontDirectories } from '../../src/platform.ts'
import { createTestWorkspace } from '../helpers/workspace.ts'
import { MINIMAL_ART_DIRECTION } from '../fixtures/minimal-art-direction.ts'

function html(body: string, css = ''): string {
  return `<!doctype html><html><head><style>
    html,body{margin:0;padding:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter}
    ${css}</style></head><body>${body}</body></html>`
}

/** A standalone deck whose only declared font is `declared`. */
function fontHtml(declared: string): string {
  return `<!doctype html><html><head><style>
    html,body{margin:0;padding:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;background:#fff;color:#111;font-family:${JSON.stringify(declared)}}
    .title{position:absolute;left:80px;top:70px;width:1120px;height:90px;font-size:52px;line-height:1.1}
  </style></head><body><section class="ppt-slide" data-page="1"><h1 class="title" data-ppt-id="title" data-ppt-kind="text">Title</h1></section></body></html>`
}

async function outline(workspace: string): Promise<string> {
  return (await writePptOutline(workspace, 'HTML Contract', [{
    page: 1, type: 'content', title: 'Content', content: [{ kind: 'point', text: 'Point' }],
    style: { layout: 'title-content', background: 'light', accent: '#2563EB', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Simple' },
  }])).outline_path
}

describe('constrained HTML contract', () => {
  it('validates directed page attributes, roles, anchors, and strict design warnings', async () => {
    const workspace = await createTestWorkspace()
    try {
      const plan = validateArtDirection(MINIMAL_ART_DIRECTION, 1)
      const directed = html(`<section class="ppt-slide" data-page="1" data-art-composition="hero" data-art-density="low" data-art-background="base">
        <h1 data-ppt-id="title" data-ppt-kind="text" data-art-role="title">Title</h1>
        <div data-ppt-id="anchor" data-ppt-kind="text" data-art-role="visual-anchor">Anchor</div>
      </section>`)
      const result = await validateDeckHtmlSource(workspace.root, workspace.root, directed, 1, plan)
      expect(result.designFindings).toEqual([])

      const wrong = directed.replace('data-art-composition="hero"', 'data-art-composition="layered"')
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, wrong, 1, plan))
        .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })

      const noAnchor = directed.replace(' data-art-role="visual-anchor"', '')
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, noAnchor, 1, plan))
        .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
    } finally { await workspace.cleanup() }
  })

  it('rejects page order, duplicate IDs, unknown kinds, and unmarked visible text', async () => {
    for (const body of [
      '<section class="ppt-slide" data-page="2"><h1 data-ppt-id="title" data-ppt-kind="text">Title</h1></section>',
      '<section class="ppt-slide" data-page="1"><h1 data-ppt-id="same" data-ppt-kind="text">A</h1><p data-ppt-id="same" data-ppt-kind="text">B</p></section>',
      '<section class="ppt-slide" data-page="1"><div data-ppt-id="x" data-ppt-kind="chart">Chart</div></section>',
      '<section class="ppt-slide" data-page="1">Loose text</section>',
    ]) {
      const workspace = await createTestWorkspace()
      try {
        await expect(createHtmlDeck({} as never, { agentId: 'a', sessionId: 'a' }, workspace.root, await outline(workspace.root), html(body)))
          .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
      } finally { await workspace.cleanup() }
    }
  })

  it('reads an inline style that ends with font-family without a trailing semicolon', async () => {
    const workspace = await createTestWorkspace()
    try {
      const source = html(`<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text" style="position:absolute;left:0;top:0;width:400px;height:80px;font-size:32px;font-family:'Liter'">T</h1></section>`)
      const result = await validateDeckHtmlSource(workspace.root, workspace.root, source, 1)
      expect(result.fonts).toContain('Liter')
    } finally { await workspace.cleanup() }
  })

  it('rejects scripts, remote resources, missing assets, unauthorized fonts, and unsupported CSS', async () => {
    for (const source of [
      html('<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text">T</h1><script>alert(1)</script></section>'),
      html('<section class="ppt-slide" data-page="1"><img data-ppt-id="i" data-ppt-kind="image" src="https://example.com/a.png"></section>'),
      html('<section class="ppt-slide" data-page="1"><img data-ppt-id="i" data-ppt-kind="image" src="assets/missing.png"></section>'),
      html('<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text">T</h1></section>', '.ppt-slide{font-family:DefinitelyNotInstalledFont}'),
      html('<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text">T</h1></section>', '#t{filter:blur(2px)}'),
    ]) {
      const workspace = await createTestWorkspace()
      try {
        await expect(createHtmlDeck({} as never, { agentId: 'b', sessionId: 'b' }, workspace.root, await outline(workspace.root), source))
          .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
      } finally { await workspace.cleanup() }
    }
  })

  it('accepts installed families from fontDirs and still rejects families installed nowhere', async () => {
    const workspace = await createTestWorkspace()
    const fontsDir = await mkdtemp(join(tmpdir(), 'dsh-ppt-html-fonts-'))
    try {
      const systemDir = systemFontDirectories(process.platform)[0]!
      const names = await readdir(systemDir).catch(() => [] as string[])
      const fontFile = names.find(name => /\.(?:ttf|otf|ttc)$/iu.test(name))
      if (fontFile === undefined) return
      await copyFile(join(systemDir, fontFile), join(fontsDir, basename(fontFile)))
      const installed = await listInstalledFontFamilies([fontsDir], 'linux')
      expect(installed.length).toBeGreaterThan(0)
      const entry = installed.find(candidate => candidate.postscriptName !== null) ?? installed[0]!
      const family = entry.family
      const declaredNames = [family, `${family} Heavy`, ...(entry.postscriptName === null ? [] : [entry.postscriptName])]
      for (const declared of declaredNames) {
        const source = html(`<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text" style='position:absolute;left:0;top:0;width:400px;height:80px;font-size:32px;font-family:${JSON.stringify(declared)}'>T</h1></section>`)
        const result = await validateDeckHtmlSource(workspace.root, workspace.root, source, 1, undefined, false, [fontsDir])
        expect(result.fonts).toContain(declared)
        expect(fontNameMatches(result.installedFontKeys, declared)).toBe(true)
        expect(result.allowedFonts).toContain(family)
        expect(result.installedFonts).toContain(family)
      }

      const unknown = html(`<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text" style='position:absolute;left:0;top:0;width:400px;height:80px;font-size:32px;font-family:"DefinitelyNotInstalledFont"'>T</h1></section>`)
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, unknown, 1, undefined, false, [fontsDir]))
        .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
    } finally {
      await workspace.cleanup()
      await rm(fontsDir, { recursive: true, force: true })
    }
  })

  it('accepts weight-suffixed and PostScript primary fonts through the shared matcher', async () => {
    const workspace = await createTestWorkspace()
    const fontsDir = await mkdtemp(join(tmpdir(), 'dsh-ppt-html-primary-'))
    try {
      const systemDir = systemFontDirectories(process.platform)[0]!
      const names = await readdir(systemDir).catch(() => [] as string[])
      const fontFile = names.find(name => /\.(?:ttf|otf|ttc)$/iu.test(name))
      if (fontFile === undefined) return
      await copyFile(join(systemDir, fontFile), join(fontsDir, basename(fontFile)))
      const installed = await listInstalledFontFamilies([fontsDir], 'linux')
      const entry = installed.find(candidate => candidate.postscriptName !== null) ?? installed[0]
      if (entry === undefined) return
      const declaredNames = [`${entry.family} Heavy`, ...(entry.postscriptName === null ? [] : [entry.postscriptName])]
      const outlinePath = await outline(workspace.root)
      const seen: string[][] = []
      const browser = {
        async renderHtmlPreview(_owner: unknown, _workspace: string, _htmlPath: string, _previewDirectory: string, _pageCount: number, allowedFonts: readonly string[]) {
          seen.push([...allowedFonts])
          return { previews: [], fonts: [declaredNames[0]!], warnings: [], designPages: [] }
        },
      } as never
      for (const declared of declaredNames) {
        const created = await createHtmlDeck(
          browser, { agentId: 'c', sessionId: 'c' }, workspace.root, outlinePath, fontHtml(declared),
          undefined, undefined, false, [fontsDir],
        )
        expect(created.page_count).toBe(1)
        expect(seen[seen.length - 1]).toContain(declared)
      }
      // A registry font that is not installed on this host still fails the primary-font check.
      const hostInstalled = await listInstalledFontFamilies([])
      const hostKeys = fontNameKeys(...hostInstalled.flatMap(item => [item.family, item.postscriptName]))
      const uninstalled = FONT_REGISTRY.find(font => !fontNameMatches(hostKeys, font.name))
      if (uninstalled !== undefined) {
        await expect(createHtmlDeck(
          browser, { agentId: 'c', sessionId: 'c' }, workspace.root, outlinePath, fontHtml(uninstalled.name),
          undefined, undefined, false, [fontsDir],
        )).rejects.toMatchObject({ code: 'PPT_DEPENDENCY_MISSING' })
      }
    } finally {
      await workspace.cleanup()
      await rm(fontsDir, { recursive: true, force: true })
    }
  })

  it('treats weight-suffixed HTML font declarations as the planned family in design checks', async () => {
    const workspace = await createTestWorkspace()
    try {
      const written = await writePptOutline(workspace.root, 'Directed Font Names', [{
        page: 1, type: 'content', title: 'Directed', content: [{ kind: 'point', text: 'A point' }],
        style: {
          layout: 'title-content', background: 'light', accent: '#2563EB',
          title_font: 'Liter', body_font: 'Liter', visual_direction: 'Editorial hero',
        },
      }], 'ppt-output', undefined, MINIMAL_ART_DIRECTION)
      const source = `<!doctype html><html><head><style>
        html,body{margin:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:"Liter Bold";background:#F7F5F0;color:#111318}
        .anchor{position:absolute;left:80px;top:150px;width:720px;height:280px;font-size:56px;line-height:1.1}
      </style></head><body><section class="ppt-slide" data-page="1" data-art-composition="hero" data-art-density="low" data-art-background="base">
        <h1 class="anchor" data-ppt-id="anchor" data-ppt-kind="text" data-art-role="visual-anchor">A deliberate visual anchor.</h1>
      </section></body></html>`
      const browser = {
        async renderHtmlPreview() {
          return {
            previews: [], fonts: ['Liter Bold'], warnings: [],
            designPages: [{
              page: 1, anchorAreaRatio: 0.3, frameCount: 0, occupancy: [],
              roleStyles: [{ role: 'title', fontFamily: 'Liter Bold', fontWeight: 700 }],
              sample: { page: 1, texts: [] },
            }],
          }
        },
      } as never
      const created = await createHtmlDeck(
        browser, { agentId: 'd', sessionId: 'd' }, workspace.root, written.outline_path, source,
        undefined, written.design_plan_path,
      )
      expect(created.design_status).toBe('directed')
      expect(created.design_findings).toEqual([])
    } finally {
      await workspace.cleanup()
    }
  })
})
