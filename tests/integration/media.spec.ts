import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { unzipSync } from 'fflate'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { BrowserRuntime } from '../../src/browser.ts'
import { discoverBrowserExecutable } from '../../src/browser-discovery.ts'
import { createHtmlDeck, validateDeckHtmlSource } from '../../src/html.ts'
import { writePptOutline } from '../../src/outline.ts'
import { createPptx } from '../../src/pptx.ts'
import { SessionResourceRegistry } from '../../src/session-resources.ts'
import { createTestWorkspace, type TestWorkspace } from '../helpers/workspace.ts'

const owner = { agentId: 'media-agent', sessionId: 'media-session' }

const poster = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Y9Z1YQAAAAASUVORK5CYII=', 'base64')

describe('media static validation', () => {
  it('keeps existing fragment-only links valid in the deck', async () => {
    const workspace = await createTestWorkspace('dsh-ppt-media-validation-')
    try {
      const html = '<section class="ppt-slide" data-page="1"><a href="#details"></a></section>'
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, html, 1)).resolves.toMatchObject({ warnings: [] })
    } finally {
      await workspace.cleanup()
    }
  })

  it('resolves encoded local image filenames independently of the URL query and fragment', async () => {
    const workspace = await createTestWorkspace('dsh-ppt-media-validation-')
    try {
      await writeFile(join(workspace.root, 'still #1.png'), poster)
      const html = '<section class="ppt-slide" data-page="1"><img data-ppt-id="still" data-ppt-kind="image" src="still%20%231.png?v=1#preview"></section>'
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, html, 1)).resolves.toMatchObject({ warnings: [] })
    } finally {
      await workspace.cleanup()
    }
  })

  it.each([
    ['missing video and poster', '<video data-ppt-id="clip" data-ppt-kind="media" src="missing-clip.mp4" poster="missing-poster.png"></video>', ['missing-clip.mp4', 'missing-poster.png']],
    ['untyped video', '<video></video>', ['kind=media']],
    ['local source child', '<video data-ppt-id="clip" data-ppt-kind="media" src="clip.mp4"><source src="clip.mp4"></video>', ['source']],
    ['directory used as media', '<video data-ppt-id="clip" data-ppt-kind="media" src="directory.mp4"></video>', ['directory.mp4']],
  ] as const)('rejects %s', async (_label, body, expected) => {
    const workspace = await createTestWorkspace('dsh-ppt-media-validation-')
    try {
      const artifact = join(workspace.root, 'directory.mp4')
      await mkdir(artifact)
      await mkdir(join(artifact, 'directory.mp4'))
      await writeFile(join(artifact, 'clip.mp4'), Buffer.alloc(0))
      const html = '<section class="ppt-slide" data-page="1">' + body + '</section>'
      await expect(validateDeckHtmlSource(workspace.root, artifact, html, 1)).rejects.toMatchObject({
        code: 'HTML_CREATE_VALIDATION_FAILED',
        details: { issues: expect.arrayContaining(expected.map(fragment => expect.stringContaining(fragment))) },
      })
    } finally {
      await workspace.cleanup()
    }
  })
})

describe('media leaves', () => {
  let workspace: TestWorkspace
  let resources: SessionResourceRegistry
  let browser: BrowserRuntime

  beforeEach(async () => {
    workspace = await createTestWorkspace('dsh-ppt-media-')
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

  it.each(['png', 'jpg', undefined] as const)('embeds a local video with poster format %s and preserves a declared raster leaf', async (format) => {
    const outline = await writePptOutline(workspace.root, 'Media deck', [{
      page: 1, type: 'content', title: 'Clip', content: [{ kind: 'point', text: 'Video plays in the slide' }],
      style: { layout: 'title-content', background: 'dark', accent: '#35E0FF', title_font: 'Liter', body_font: 'Liter', visual_direction: 'Full bleed' },
    }])
    const root = join(workspace.root, outline.artifact_dir)
    // A tiny but structurally valid MP4 header is enough: the pipeline copies bytes verbatim.
    const mp4 = Buffer.concat([
      Buffer.from([0, 0, 0, 0x18]), Buffer.from('ftypisom'), Buffer.from([0, 0, 2, 0]), Buffer.from('isomiso2mp41'), Buffer.alloc(1024, 0),
    ])
    await writeFile(join(root, 'test clip.mp4'), mp4)
    await mkdir(join(root, 'assets'), { recursive: true })
    const sharp = (await import('sharp')).default
    if (format !== undefined) {
      const posterFile = join(root, 'assets', 'test poster.' + format)
      if (format === 'png') await writeFile(posterFile, poster)
      else await sharp({ create: { width: 5, height: 3, channels: 3, background: '#ec650e' } }).jpeg().toFile(posterFile)
    }
    const posterAttr = format === undefined ? '' : ' poster="assets/test%20poster.' + format + '"'
    const source = '<!doctype html><html><head><style>html,body{margin:0;padding:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter;background:#08131C;color:#E9F4FF}</style></head><body>'
      + '<section class="ppt-slide" data-page="1">'
      + '<video data-ppt-id="clip" data-ppt-kind="media" src="test%20clip.mp4#t=0.5"' + posterAttr + ' muted loop playsinline style="position:absolute;left:0;top:0;width:1280px;height:720px;object-fit:cover"></video>'
      + '<div data-ppt-id="glass" data-ppt-kind="shape" data-ppt-raster style="position:absolute;left:72px;top:72px;width:520px;height:220px;background:#0B2233;border:1px solid #35E0FF"></div>'
      + '<h1 data-ppt-id="title" data-ppt-kind="text" style="position:absolute;left:72px;top:120px;width:480px;font-size:44px">Clip</h1>'
      + '</section></body></html>'
    const html = await createHtmlDeck(browser, owner, workspace.root, outline.outline_path, source, undefined, undefined, false, undefined, { geometryPolicy: 'warn' })
    expect(html.raster_targets).toEqual(['glass'])
    const pptxPath = join(root, 'deck.pptx')
    const result = await createPptx(browser, owner, workshopPath(workspace.root), html.html_path, outline.outline_path, pptxPath, 'reject', undefined, undefined, undefined, true)
    expect(result.rasterized_elements.map(item => item.element_id)).toContain('glass')
    const bytes = new Uint8Array(await readFile(pptxPath))
    const archive = unzipSync(bytes)
    const files = Object.keys(archive)
    const clip = files.find(name => name.startsWith('ppt/media/') && name.endsWith('.mp4'))
    expect(clip).toBeDefined()
    expect(Buffer.from(archive[clip!]!)).toEqual(mp4)
    const relationships = Buffer.from(archive['ppt/slides/_rels/slide1.xml.rels']!).toString('utf8')
    const posterTarget = /Target="\.\.\/media\/(image-[^"/]+\.png)"/u.exec(relationships)?.[1]
    expect(posterTarget).toBeDefined()
    const embeddedPoster = Buffer.from(archive['ppt/media/' + posterTarget]!)
    if (format === 'png') expect(embeddedPoster).toEqual(poster)
    if (format === 'jpg') await expect(sharp(embeddedPoster).metadata()).resolves.toMatchObject({ format: 'png', width: 5, height: 3 })
    const slide = files.filter(name => /^ppt\/slides\/slide\d+\.xml$/u.test(name)).sort()[0]!
    const xml = Buffer.from(unzipSync(bytes)[slide]!).toString('utf8')
    expect(xml).toContain('<p:pic>')
    expect(xml).toMatch(/videoFile|<p:media|<a:videoFile/u)
  }, 180_000)
})

/** createHtmlDeck resolves the artifact root from outline.json, so the workspace must be absolute. */
function workshopPath(root: string): string {
  return root
}
