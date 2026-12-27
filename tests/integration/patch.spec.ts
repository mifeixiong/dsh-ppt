import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import PptxGenJS from 'pptxgenjs'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { BrowserRuntime } from '../../src/browser.ts'
import { discoverBrowserExecutable } from '../../src/browser-discovery.ts'
import { applyElementEdits } from '../../src/element-edit.ts'
import { PptError } from '../../src/errors.ts'
import { QualityRuntime } from '../../src/quality.ts'
import { createPptx } from '../../src/pptx.ts'
import { SessionResourceRegistry } from '../../src/session-resources.ts'
import { apply as applyTools } from '../../src/tools.ts'
import { createPptxFromSvg } from '../../src/svg-lane.ts'
import { splicePptxPages } from '../../src/patch.ts'
import { writePptOutline } from '../../src/outline.ts'
import { readZipDirectory } from '../../src/zip.ts'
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

const CONTENT_TYPES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
  + '<Default Extension="png" ContentType="image/png"/>'
  + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
  + '<Default Extension="xml" ContentType="application/xml"/>'
  + '</Types>'

function relationships(...targets: string[]): string {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + targets.map((target, index) => `<Relationship Id="rId${index + 1}" `
      + `Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`).join('')
    + '</Relationships>'
}

function packageOf(entries: Record<string, string | Uint8Array>): Uint8Array {
  return zipSync(Object.fromEntries(Object.entries(entries).map(([name, value]) => [
    name, typeof value === 'string' ? strToU8(value) : value,
  ])))
}

function bytesOf(value: number): Uint8Array {
  return new Uint8Array([value, value, value])
}

/** Two-page packages that differ only on page 2, with notes parts on that page. */
function packages(notesRels: { target: string[]; reference: string[] }, absolute = false): {
  target: Record<string, string | Uint8Array>
  reference: Record<string, string | Uint8Array>
} {
  const media = (name: string): string => (absolute ? `/ppt/media/${name}` : `../media/${name}`)
  const target: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': CONTENT_TYPES,
    'ppt/slides/slide1.xml': '<p:sld>page one original</p:sld>',
    'ppt/slides/slide2.xml': '<p:sld>page two original</p:sld>',
    'ppt/slides/_rels/slide1.xml.rels': relationships(media('image1.png')),
    'ppt/slides/_rels/slide2.xml.rels': relationships(media('image2.png')),
    'ppt/notesSlides/notesSlide2.xml': '<p:notes>notes original</p:notes>',
    'ppt/media/image1.png': bytesOf(1),
    'ppt/media/image2.png': bytesOf(2),
  }
  const reference: Record<string, string | Uint8Array> = {
    '[Content_Types].xml': CONTENT_TYPES,
    'ppt/slides/slide1.xml': '<p:sld>page one rebuilt</p:sld>',
    'ppt/slides/slide2.xml': '<p:sld>page two rebuilt</p:sld>',
    'ppt/slides/_rels/slide1.xml.rels': relationships(media('image1.png')),
    'ppt/slides/_rels/slide2.xml.rels': relationships(media('image5.png')),
    'ppt/notesSlides/notesSlide2.xml': '<p:notes>notes rebuilt</p:notes>',
    'ppt/media/image1.png': bytesOf(1),
    'ppt/media/image5.png': bytesOf(5),
  }
  if (notesRels.target.length > 0) {
    target['ppt/notesSlides/_rels/notesSlide2.xml.rels'] = relationships(...notesRels.target)
  }
  if (notesRels.reference.length > 0) {
    reference['ppt/notesSlides/_rels/notesSlide2.xml.rels'] = relationships(...notesRels.reference)
  }
  return { target, reference }
}

function unzipped(bytes: Uint8Array): Record<string, Uint8Array> {
  return unzipSync(bytes)
}

describe('splicePptxPages media handling', () => {
  it('remaps media referenced by notesSlide rels, copying or reusing it like slide media', () => {
    const { target, reference } = packages(
      { target: ['../slides/slide2.xml', '../media/image2.png'], reference: ['../slides/slide2.xml', '../media/image6.png'] },
    )
    // The notes image is new; the slide image shares bytes with the existing image1.png.
    reference['ppt/slides/_rels/slide2.xml.rels'] = relationships('../media/image5.png')
    reference['ppt/media/image5.png'] = bytesOf(1)
    reference['ppt/media/image6.png'] = bytesOf(6)
    const targetBytes = packageOf(target)
    const result = splicePptxPages(targetBytes, packageOf(reference), [2])
    const files = unzipped(result.bytes)
    const slideRels = strFromU8(files['ppt/slides/_rels/slide2.xml.rels']!)
    const notesRels = strFromU8(files['ppt/notesSlides/_rels/notesSlide2.xml.rels']!)

    // image5 reuses image1 by content hash; image6 is copied under the next free name.
    expect(slideRels).toContain('Target="../media/image1.png"')
    expect(notesRels).toContain('Target="../media/image3.png"')
    expect(notesRels).toContain('Target="../slides/slide2.xml"')
    expect(files['ppt/media/image3.png']).toEqual(bytesOf(6))
    expect(result.report.media.added).toEqual(['image3.png'])
    expect(result.report.media.reused).toBe(1)
    // image2 was only referenced by the replaced page and notes: it is pruned.
    expect(result.report.media.pruned).toEqual(['image2.png'])
    expect(files['ppt/media/image2.png']).toBeUndefined()
    expect(files['ppt/media/image1.png']).toEqual(bytesOf(1))
    // Unpatched slide 1 keeps its exact bytes.
    expect(files['ppt/slides/slide1.xml']).toEqual(strToU8('<p:sld>page one original</p:sld>'))
    expect(strFromU8(files['ppt/notesSlides/notesSlide2.xml']!)).toBe('<p:notes>notes rebuilt</p:notes>')
  })

  it('accepts package-absolute /ppt/media targets in slides and notes rels and keeps their spelling', () => {
    const { target, reference } = packages(
      { target: ['/ppt/slides/slide2.xml', '/ppt/media/image2.png'], reference: ['/ppt/slides/slide2.xml', '/ppt/media/image6.png'] },
      true,
    )
    reference['ppt/slides/_rels/slide2.xml.rels'] = relationships('/ppt/media/image5.png')
    reference['ppt/media/image5.png'] = bytesOf(5)
    reference['ppt/media/image6.png'] = bytesOf(1)
    const result = splicePptxPages(packageOf(target), packageOf(reference), [2])
    const files = unzipped(result.bytes)
    const slideRels = strFromU8(files['ppt/slides/_rels/slide2.xml.rels']!)
    const notesRels = strFromU8(files['ppt/notesSlides/_rels/notesSlide2.xml.rels']!)

    expect(slideRels).toContain('Target="/ppt/media/image3.png"')
    expect(notesRels).toContain('Target="/ppt/media/image1.png"')
    expect(notesRels).toContain('Target="/ppt/slides/slide2.xml"')
    expect(files['ppt/media/image3.png']).toEqual(bytesOf(5))
    expect(result.report.media.added).toEqual(['image3.png'])
    expect(result.report.media.reused).toBe(1)
    // The absolute reference from the unpatched slide 1 keeps image1 alive.
    expect(result.report.media.pruned).toEqual(['image2.png'])
    expect(files['ppt/media/image1.png']).toEqual(bytesOf(1))
  })

  it('adds a notes relationship part the target package did not carry', () => {
    const { target, reference } = packages(
      { target: [], reference: ['../slides/slide2.xml', '../media/image6.png'] },
    )
    reference['ppt/media/image6.png'] = bytesOf(6)
    const result = splicePptxPages(packageOf(target), packageOf(reference), [2])
    const files = unzipped(result.bytes)
    const addedRels = files['ppt/notesSlides/_rels/notesSlide2.xml.rels']
    expect(addedRels).toBeDefined()
    // image5 (slide 2) takes image3.png; the notes image6 is copied next.
    expect(strFromU8(addedRels!)).toContain('Target="../media/image4.png"')
    expect(files['ppt/media/image4.png']).toEqual(bytesOf(6))
    expect(result.report.media.added).toEqual(['image3.png', 'image4.png'])
  })

  it('refuses a notes relationship that points at media the rebuilt deck does not ship', () => {
    const { target, reference } = packages(
      { target: ['../slides/slide2.xml', '../media/image2.png'], reference: ['../slides/slide2.xml', '../media/image9.png'] },
    )
    expect(() => splicePptxPages(packageOf(target), packageOf(reference), [2]))
      .toThrowError(/media part it does not ship/u)
  })
})

async function editableDeck(): Promise<Uint8Array> {
  const pptx = new PptxGenJS()
  pptx.layout = 'LAYOUT_WIDE'
  const slide = pptx.addSlide()
  slide.addText([
    { text: 'Hello ', options: { bold: true, color: '112233', fontSize: 24 } },
    { text: 'World', options: { italic: true, color: '445566', fontSize: 20 } },
  ], { x: 1, y: 1, w: 4, h: 1, objectName: 'title', color: '112233', fontFace: 'Arial' })
  slide.addText('Alpha', { x: 1, y: 3, w: 4, h: 1, objectName: 'body' })
  slide.addShape(pptx.ShapeType.rect, {
    x: 1, y: 4.5, w: 2, h: 0.8, objectName: 'box',
    fill: { color: 'AABBCC' }, line: { color: '102030', width: 1 },
  } as never)
  const second = pptx.addSlide()
  second.addText('Second page', { x: 1, y: 1, w: 4, h: 1, objectName: 'second' })
  const written = await pptx.write({ outputType: 'uint8array' })
  if (!(written instanceof Uint8Array)) throw new Error('pptxgenjs did not return bytes')
  return written
}

/** Slice the `<p:sp>` carrying `name`; the minimal test decks only have flat shapes. */
function namedShape(slideXml: string, name: string): string {
  const marker = `name="${name}"`
  const markerIndex = slideXml.indexOf(marker)
  if (markerIndex < 0) throw new Error(`no shape named ${name}`)
  const start = slideXml.lastIndexOf('<p:sp>', markerIndex)
  const close = slideXml.indexOf('</p:sp>', markerIndex)
  if (start < 0 || close < 0) throw new Error(`shape ${name} is not a complete p:sp`)
  return slideXml.slice(start, close + '</p:sp>'.length)
}

describe('applyElementEdits in-place element edits', () => {
  it('rewrites only the edited slide and keeps hand edits and every other zip entry byte-identical', async () => {
    const original = await editableDeck()
    const files = unzipSync(original)
    const slide1 = strFromU8(files['ppt/slides/slide1.xml']!)
      .replace('<a:t>Alpha</a:t>', '<a:t>Hand-edited body</a:t>')
      .replace('<a:ln w="12700">', '<a:ln w="25400">')
    files['ppt/slides/slide1.xml'] = strToU8(slide1)
    const deck = zipSync(files)

    const beforeEntries = new Map(readZipDirectory(deck).entries.map(entry => [entry.name, entry]))
    const result = applyElementEdits(deck, [{ page: 1, id: 'title', text: 'Revised title' }])

    expect(result.updated_pages).toEqual([1])
    expect(result.edits_applied).toBe(1)
    expect(result.changes).toEqual([{ page: 1, id: 'title', fields: ['text'] }])
    expect(result.warnings).toEqual([])

    const afterFiles = unzipSync(result.bytes)
    const afterEntries = new Map(readZipDirectory(result.bytes).entries.map(entry => [entry.name, entry]))
    for (const [name, entry] of beforeEntries) {
      if (name === 'ppt/slides/slide1.xml') continue
      // Untouched entries keep their exact local header and compressed payload.
      expect(afterEntries.get(name)?.header).toEqual(entry.header)
      expect(afterFiles[name]).toEqual(files[name])
    }
    const revisedSlide = strFromU8(afterFiles['ppt/slides/slide1.xml']!)
    expect(namedShape(revisedSlide, 'title')).toContain('<a:t>Revised title</a:t>')
    expect(namedShape(revisedSlide, 'body')).toContain('Hand-edited body')
    expect(namedShape(revisedSlide, 'box')).toContain('<a:ln w="25400">')
    expect(strFromU8(afterFiles['ppt/slides/slide2.xml']!)).toBe(strFromU8(files['ppt/slides/slide2.xml']!))
  })

  it('applies text, replace, fill, text_color and move/resize edits across pages', async () => {
    const deck = await editableDeck()
    const result = applyElementEdits(deck, [
      {
        page: 1, id: 'title', text: 'Updated <title>\nLine two', fill: '#654321',
        text_color: '#334455', x: 100, y: 60, w: 800, h: 120,
      },
      { page: 1, id: 'body', replace: { find: 'Alpha', with: 'Omega' } },
      { page: 1, id: 'box', fill: '#00aa55' },
      { page: 2, id: 'second', replace: { find: 'Second', with: 'Edited' } },
    ])
    expect(result.updated_pages).toEqual([1, 2])
    expect(result.edits_applied).toBe(4)
    expect(result.changes).toEqual([
      { page: 1, id: 'title', fields: ['text', 'fill', 'text_color', 'x', 'y', 'w', 'h'] },
      { page: 1, id: 'body', fields: ['replace'] },
      { page: 1, id: 'box', fields: ['fill'] },
      { page: 2, id: 'second', fields: ['replace'] },
    ])
    expect(result.warnings).toEqual([])

    const files = unzipSync(result.bytes)
    const slide1 = strFromU8(files['ppt/slides/slide1.xml']!)
    const title = namedShape(slide1, 'title')
    expect(title).toContain('<a:t>Updated &lt;title&gt;</a:t>')
    expect(title).toContain('<a:t>Line two</a:t>')
    expect(title).toContain('<a:solidFill><a:srgbClr val="654321"/></a:solidFill>')
    expect(title).toContain('<a:srgbClr val="334455"/>')
    expect(title).toContain('<a:off x="952500" y="571500"/>')
    expect(title).toContain('<a:ext cx="7620000" cy="1143000"/>')
    expect(namedShape(slide1, 'body')).toContain('<a:t>Omega</a:t>')
    expect(namedShape(slide1, 'box')).toContain('<a:srgbClr val="00AA55"/>')
    expect(strFromU8(files['ppt/slides/slide2.xml']!)).toContain('<a:t>Edited page</a:t>')
  })

  it('ignores grouped shapes and keeps alpha when recolouring scheme-coloured runs', async () => {
    const files = unzipSync(await editableDeck())
    let slide1 = strFromU8(files['ppt/slides/slide1.xml']!)
    const body = namedShape(slide1, 'body')
    slide1 = slide1.replace(body, `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="99" name="group"/></p:nvGrpSpPr><p:grpSpPr/>${body}</p:grpSp>`)
    slide1 = slide1.replace(
      '<a:solidFill><a:srgbClr val="112233"/></a:solidFill>',
      '<a:solidFill><a:schemeClr val="accent1"><a:alpha val="40000"/></a:schemeClr></a:solidFill>',
    )
    files['ppt/slides/slide1.xml'] = strToU8(slide1)
    const deck = zipSync(files)

    const result = applyElementEdits(deck, [{ page: 1, id: 'title', text_color: '#334455' }])
    expect(result.changes).toEqual([{ page: 1, id: 'title', fields: ['text_color'] }])
    const title = namedShape(strFromU8(unzipSync(result.bytes)['ppt/slides/slide1.xml']!), 'title')
    expect(title).not.toContain('schemeClr')
    expect(title).toContain('<a:srgbClr val="334455"><a:alpha val="40000"/></a:srgbClr>')

    // The top-level box is still editable and the grouped body stays untouched.
    const boxResult = applyElementEdits(deck, [{ page: 1, id: 'box', fill: '#00aa55' }])
    expect(boxResult.changes).toEqual([{ page: 1, id: 'box', fields: ['fill'] }])
    const boxSlide = strFromU8(unzipSync(boxResult.bytes)['ppt/slides/slide1.xml']!)
    expect(namedShape(boxSlide, 'body')).toBe(body)

    expect(() => applyElementEdits(deck, [{ page: 1, id: 'body', text: 'x' }])).toThrowError(PptError)
    try {
      applyElementEdits(deck, [{ page: 1, id: 'body', x: 10 }])
    } catch (error) {
      expect(error).toBeInstanceOf(PptError)
      expect((error as PptError).code).toBe('PPT_UPDATE_ELEMENT_NOT_FOUND')
    }
  })

  it('throws PPT_UPDATE_ELEMENT_NOT_FOUND for a missing shape and only warns for a missing replace literal', async () => {
    const deck = await editableDeck()
    expect(() => applyElementEdits(deck, [{ page: 1, id: 'ghost', text: 'x' }])).toThrowError(PptError)
    try {
      applyElementEdits(deck, [{ page: 1, id: 'ghost', text: 'x' }])
    } catch (error) {
      expect(error).toBeInstanceOf(PptError)
      expect((error as PptError).code).toBe('PPT_UPDATE_ELEMENT_NOT_FOUND')
    }
    const result = applyElementEdits(deck, [{ page: 1, id: 'body', replace: { find: 'Not there', with: 'x' } }])
    expect(result.updated_pages).toEqual([])
    expect(result.edits_applied).toBe(0)
    expect(result.changes).toEqual([])
    expect(result.warnings).toHaveLength(1)
    expect(result.warnings[0]).toContain('was not found')
    expect(result.bytes).toBe(deck)
  })
})
