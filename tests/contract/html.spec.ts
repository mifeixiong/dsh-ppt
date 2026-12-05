import { writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { createHtmlDeck, validateDeckHtmlSource } from '../../src/html.ts'
import { validateArtDirection } from '../../src/art-direction.ts'
import { writePptOutline } from '../../src/outline.ts'
import { createTestWorkspace } from '../helpers/workspace.ts'
import { MINIMAL_ART_DIRECTION } from '../fixtures/minimal-art-direction.ts'

function html(body: string, css = ''): string {
  return `<!doctype html><html><head><style>
    html,body{margin:0;padding:0}.ppt-slide{width:1280px;height:720px;position:relative;overflow:hidden;font-family:Liter}
    ${css}</style></head><body>${body}</body></html>`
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
      const warned = await validateDeckHtmlSource(workspace.root, workspace.root, noAnchor, 1, plan)
      expect(warned.designFindings.map(finding => finding.code)).toContain('ART_ANCHOR_DRIFT')
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, noAnchor, 1, plan, false, { geometryPolicy: 'strict' }))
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

  it('rejects scripts, remote resources, missing assets, unauthorized fonts, and unsupported CSS', async () => {
    for (const source of [
      html('<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text">T</h1><script>alert(1)</script></section>'),
      html('<section class="ppt-slide" data-page="1"><img data-ppt-id="i" data-ppt-kind="image" src="https://example.com/a.png"></section>'),
      html('<section class="ppt-slide" data-page="1"><img data-ppt-id="i" data-ppt-kind="image" src="assets/missing.png"></section>'),
      html('<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text">T</h1></section>', '.ppt-slide{font-family:Papyrus}'),
      html('<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text">T</h1></section>', '#t{transform:scale(2)}'),
    ]) {
      const workspace = await createTestWorkspace()
      try {
        await expect(createHtmlDeck({} as never, { agentId: 'b', sessionId: 'b' }, workspace.root, await outline(workspace.root), source))
          .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
      } finally { await workspace.cleanup() }
    }
  })

  it('reports bleed and overflow as advisories, and keeps them as errors in strict mode', async () => {
    const workspace = await createTestWorkspace()
    try {
      const bleeding = html('<section class="ppt-slide" data-page="1"><div data-ppt-id="plate" data-ppt-kind="shape" style="position:absolute;left:-40px;top:-40px;width:200px;height:200px;background:#111"></div><h1 data-ppt-id="t" data-ppt-kind="text" style="position:absolute;left:80px;top:80px">T</h1></section>')
      const relaxed = await validateDeckHtmlSource(workspace.root, workspace.root, bleeding, 1)
      expect(relaxed.warnings.length).toBe(0)
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, bleeding, 1, undefined, false, { geometryPolicy: 'strict' }))
        .resolves.toBeDefined()
      const bold = html('<section class="ppt-slide" data-page="1"><h1 data-ppt-id="t" data-ppt-kind="text" style="position:absolute;left:80px;top:80px;width:40px;height:20px;font-size:64px;white-space:nowrap">TOO WIDE</h1></section>')
      const overflowRelaxed = await validateDeckHtmlSource(workspace.root, workspace.root, bold, 1, undefined, false, { geometryPolicy: 'warn' })
      expect(overflowRelaxed.unsupported).toEqual([])
    } finally { await workspace.cleanup() }
  })

  it('accepts a local video media leaf and rejects remote or mistyped sources', async () => {
    const workspace = await createTestWorkspace()
    try {
      // Static validation requires existing regular files, without decoding their contents.
      await Promise.all(['clip.mp4', 'clip.gif'].map(name => writeFile(join(workspace.root, name), Buffer.alloc(0))))
      const make = (attrs: string): string => html(`<section class="ppt-slide" data-page="1"><video data-ppt-id="clip" data-ppt-kind="media" ${attrs} style="position:absolute;left:0;top:0;width:640px;height:360px"></video><h1 data-ppt-id="t" data-ppt-kind="text" style="position:absolute;left:80px;top:600px">T</h1></section>`)
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, make('src="clip.mp4" muted loop'), 1)).resolves.toBeDefined()
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, make('src="https://example.com/clip.mp4"'), 1))
        .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, make('src="clip.gif"'), 1))
        .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
    } finally { await workspace.cleanup() }
  })

  it('accepts box-shadow only with shadow rasterization and preserves the other CSS restrictions', async () => {
    const workspace = await createTestWorkspace()
    try {
      const slide = '<section class="ppt-slide" data-page="1"><div data-ppt-id="card" data-ppt-kind="shape" style="color:#000; BOX-SHADOW: 8px 4px red"></div></section>'
      const shadow = html(slide, '[data-ppt-id="card"] { box-shadow: 5px 3px blue }')
      const optedIn = { geometryPolicy: 'strict', rasterizeShadows: true } as const
      await expect(validateDeckHtmlSource(workspace.root, workspace.root, shadow, 1, undefined, false, optedIn))
        .resolves.toMatchObject({ unsupported: [] })
      const inlineOnly = html(slide.replace('<div data-ppt-id="card"', '<div style="color:#123"></div><div data-ppt-id="card"').replace('color:#000; BOX-SHADOW', 'BOX-SHADOW'))
      for (const source of [shadow, inlineOnly]) {
        await expect(validateDeckHtmlSource(workspace.root, workspace.root, source, 1, undefined, false, { rasterizeShadows: false }))
          .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
      }
      for (const declaration of ['filter: blur(3px)', 'background-image: url(https://example.com/pic.png)']) {
        await expect(validateDeckHtmlSource(workspace.root, workspace.root, html(slide, '.ppt-slide{' + declaration + '}'), 1, undefined, false, optedIn))
          .rejects.toMatchObject({ code: 'HTML_CREATE_VALIDATION_FAILED' })
      }
    } finally { await workspace.cleanup() }
  })

  it('collects declared raster targets', async () => {
    const workspace = await createTestWorkspace()
    try {
      const source = html('<section class="ppt-slide" data-page="1"><div data-ppt-id="glass" data-ppt-kind="shape" data-ppt-raster style="position:absolute;left:80px;top:80px;width:200px;height:120px;background:#123"></div><h1 data-ppt-id="t" data-ppt-kind="text" style="position:absolute;left:80px;top:40px">T</h1></section>')
      const result = await validateDeckHtmlSource(workspace.root, workspace.root, source, 1)
      expect(result.rasterTargets).toEqual(['glass'])
    } finally { await workspace.cleanup() }
  })
})
