import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { validateJsonSchemaValue, type ToolDefinition } from '@deepseek-ai/dsh-tools'
import { apply as applyTools } from '../../src/tools.ts'
import { settleMicrotasks, toolContext } from '../helpers/preset-harness.ts'
import { BrowserRuntime } from '../../src/browser.ts'
import { SessionResourceRegistry } from '../../src/session-resources.ts'
import { buildGuideSpec, guideOverlaySvg } from '../../src/guides.ts'
import { createTestWorkspace } from '../helpers/workspace.ts'

const runner = process.platform === 'darwin' || process.platform === 'win32' ? it : it.skip

describe('asset rendering and guide overlay', () => {
  runner('renders generated SVG with transparency at native size and preserves existing PNGs', async () => {
    const workspace = await createTestWorkspace()
    const resources = new SessionResourceRegistry()
    const browser = new BrowserRuntime(resources)
    const svg = (color: string) => '<svg xmlns="http://www.w3.org/2000/svg" width="320" height="180"><rect width="100" height="100" fill="' + color + '"/></svg>'
    try {
      const harness = toolContext()
      Object.assign(harness.context.pptRuntime, { browser })
      applyTools(harness.context as never)
      await settleMicrotasks()
      try {
        const tool = harness.getDefinitions().get('ppt_visual') as ToolDefinition
        type Execution = Parameters<ToolDefinition['execute']>[1]
        const exec = { agent: { id: 'visual-png', session: { header: { cwd: workspace.root } } } } as unknown as Execution
        const result = await tool.execute({ action: 'pattern', id: 'grid', format: 'png', width: 320, height: 180, output_path: 'art/tool.png' }, exec)
        expect(validateJsonSchemaValue(tool.output.schema, result)).toEqual([])
        expect(result).toMatchObject({ format: 'png', path: 'art/tool.png' })
      } finally { harness.disposeEffects() }
      const path = await browser.captureGeneratedSvg(workspace.root, svg('#112233'), 320, 180, 'art/preview.png')
      const png = await readFile(join(workspace.root, path))
      expect([png.readUInt32BE(16), png.readUInt32BE(20), png[25]]).toEqual([320, 180, 6])
      await expect(browser.captureGeneratedSvg(workspace.root, svg('#aabbcc'), 320, 180, path))
        .rejects.toMatchObject({ code: 'PPT_OUTPUT_EXISTS' })
      expect(await readFile(join(workspace.root, path))).toEqual(png)
      await browser.captureGeneratedSvg(workspace.root, svg('#aabbcc'), 320, 180, path, { overwrite: true })
      expect(await readFile(join(workspace.root, path))).not.toEqual(png)
    } finally {
      await browser.dispose()
      await resources.dispose()
      await workspace.cleanup()
    }
  }, 120_000)

  runner('captures an asset page to png and overlays guides on a deck', async () => {
    const workspace = await createTestWorkspace()
    const resources = new SessionResourceRegistry()
    const browser = new BrowserRuntime(resources, undefined, 'ppt-output')
    const owner = { agentId: 'a', sessionId: 'a' }
    try {
      const assetDir = join(workspace.root, 'ppt-output', 'demo')
      await mkdir(assetDir, { recursive: true })
      const assetPage = join(assetDir, 'asset.html')
      await writeFile(assetPage, '<!doctype html><meta charset="utf-8"><style>html,body{margin:0}svg{display:block}</style><svg xmlns="http://www.w3.org/2000/svg" width="320" height="180" viewBox="0 0 320 180"><rect width="320" height="180" fill="#123456"/></svg>')
      const png = await browser.captureAsset(owner, workspace.root, assetPage, 'svg', join(assetDir, 'asset.png'))
      const bytes = await readFile(join(workspace.root, png))
      expect(bytes.subarray(1, 4).toString('latin1')).toBe('PNG')

      const deck = join(assetDir, 'deck.html')
      await writeFile(deck, '<!doctype html><meta charset="utf-8"><style>html,body{margin:0}body{display:block}.ppt-slide{position:relative;width:1280px;height:720px;overflow:hidden;background:#fff}</style>'
        + '<section class="ppt-slide" data-page="1"><div data-ppt-id="plate" data-ppt-kind="shape" style="position:absolute;left:-20px;top:40px;width:300px;height:120px;background:#0af"></div>'
        + '<h1 data-ppt-id="title" data-ppt-kind="text" style="position:absolute;left:72px;top:64px;font-size:44px">Title</h1></section>'
        + '<section class="ppt-slide" data-page="2"><h1 data-ppt-id="title" data-ppt-kind="text" style="position:absolute;left:101px;top:64px">Second slide</h1></section>')
      const annotated = await browser.annotateDeck(owner, workspace.root, deck, guideOverlaySvg(buildGuideSpec()), join(assetDir, 'guide.png'))
      expect(annotated.boxes.map(box => box.id).sort()).toEqual(['plate', 'title'])
      expect(annotated.page).toBe(1)
      expect(annotated.pages).toMatchObject([{ page: 1, boxes: [{ id: 'plate' }, { id: 'title' }] }, { page: 2, boxes: [{ id: 'title', x: 101 }] }])
      const selected = await browser.annotateDeck(owner, workspace.root, deck, '', join(assetDir, 'guide-2.png'), undefined, 2)
      expect(selected).toMatchObject({ page: 2, boxes: [{ id: 'title', x: 101 }], pages: [{ page: 2 }] })
      expect((await readFile(join(workspace.root, annotated.preview))).byteLength).toBeGreaterThan(1000)
    } finally {
      await browser.dispose()
      await resources.dispose()
      await workspace.cleanup()
    }
  }, 120_000)
})
