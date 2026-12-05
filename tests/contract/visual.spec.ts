import { readFile, stat } from 'node:fs/promises'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { apply as applyTools } from '../../src/tools.ts'
import { createTestWorkspace } from '../helpers/workspace.ts'
import { settleMicrotasks, toolContext } from '../helpers/preset-harness.ts'

async function visualTool(workspace: string) {
  const harness = toolContext()
  applyTools(harness.context as never)

  await settleMicrotasks()
  const definition = harness.getDefinitions().get('ppt_visual') as unknown as {
    execute: (args: Record<string, unknown>, exec: unknown) => Promise<Record<string, unknown>>
  }
  const exec = { agent: { id: 'visual-test', session: { header: { cwd: workspace } } }, signal: undefined }
  return { definition, exec }
}

describe('ppt_visual contract', () => {
  it('lists every generator and cover template', async () => {
    const workspace = await createTestWorkspace()
    try {
      const { definition, exec } = await visualTool(workspace.root)
      const result = await definition.execute({ action: 'list' }, exec)
      expect((result.patterns as unknown[]).length).toBeGreaterThanOrEqual(10)
      expect((result.covers as unknown[]).length).toBe(4)
      expect(result.warnings).toEqual([])
    } finally { await workspace.cleanup() }
  })

  it('writes a pattern svg inside the workspace and returns an embeddable snippet', async () => {
    const workspace = await createTestWorkspace()
    try {
      const { definition, exec } = await visualTool(workspace.root)
      const result = await definition.execute({
        action: 'pattern', id: 'halftone', color: '#112233', seed: 4,
        output_path: 'deck/assets/halftone.svg', params: { shape: 'hexagon', spacing: 18 },
      }, exec)
      const path = join(workspace.root, String(result.path))
      expect((await stat(path)).size).toBeGreaterThan(200)
      const written = await readFile(path, 'utf8')
      expect(written.startsWith('<svg')).toBe(true)
      expect(written).toContain('#112233')
      expect(String(result.snippet_image)).toContain('data-ppt-kind="image"')
      expect(String(result.snippet_inline)).toContain('data-ppt-kind="svg"')
    } finally { await workspace.cleanup() }
  })

  it('writes a mixed batch in order and isolates an invalid item', async () => {
    const workspace = await createTestWorkspace()
    try {
      const { definition, exec } = await visualTool(workspace.root)
      const result = await definition.execute({ action: 'batch', items: [
        { action: 'pattern', id: 'halftone', output_path: 'deck/art #1.svg', deck_path: 'deck/deck.html' },
        { action: 'pattern', id: 'nope' },
        { action: 'pattern', id: 'halftone', width: 'not-a-number' },
        { action: 'cover', id: 'ghost-type', cover: { title: '季度复盘' }, output_path: 'deck/cover.html' },
      ] }, exec)
      expect(result).toMatchObject({ action: 'batch', succeeded: 2, failed: 2 })
      const items = result.results as Array<Record<string, unknown>>
      expect(items).toMatchObject([
        { index: 0, ok: true, path: 'deck/art #1.svg' },
        { index: 1, ok: false, error: { code: 'PPT_VISUAL_INVALID' } },
        { index: 2, ok: false, error: { code: 'PPT_VISUAL_INVALID', message: expect.stringContaining('width') } },
        { index: 3, ok: true, path: 'deck/cover.html' },
      ])
      expect(items[0]).not.toHaveProperty('svg')
      expect(items[0]).not.toHaveProperty('snippet_inline')
      expect(items[0]?.snippet_image).toContain('src="art%20%231.svg"')
      expect(items[3]).not.toHaveProperty('html')
      expect(await readFile(join(workspace.root, 'deck/cover.html'), 'utf8')).toContain('季度复盘')
    } finally { await workspace.cleanup() }
  })

  it('returns fileless markup and supports explicit full batch output', async () => {
    const workspace = await createTestWorkspace()
    try {
      const { definition, exec } = await visualTool(workspace.root)
      const item = { action: 'pattern', id: 'halftone', width: 320, height: 180 }
      const result = await definition.execute({ action: 'batch', items: [item] }, exec)
      const full = await definition.execute({ action: 'batch', include_markup: true, items: [
        { ...item, output_path: 'halftone.svg' },
      ] }, exec)
      expect(result.results).toMatchObject([{ ok: true, svg: expect.stringContaining('viewBox="0 0 320 180"') }])
      expect(full.results).toMatchObject([{ ok: true, svg: expect.any(String) }])
      await expect(definition.execute({ action: 'batch', items: [] }, exec))
        .rejects.toMatchObject({ code: 'PPT_VISUAL_INVALID' })
    } finally { await workspace.cleanup() }
  })

  it('returns reusable identifiers without publishing an invalid deck URL', async () => {
    const workspace = await createTestWorkspace()
    try {
      const { definition, exec } = await visualTool(workspace.root)
      const input = { action: 'pattern', id: 'grid', width: 320, height: 180 }
      const valid = await definition.execute({ ...input, element_id: 'p2-grid', deck_path: 'deck/deck.html', output_path: 'deck/grid.svg' }, exec)
      expect(valid.snippet_image).toContain('data-ppt-id="p2-grid"')
      expect(valid.snippet_image).toContain('width:1280px;height:720px')
      expect(valid.snippet_inline).toContain('data-ppt-id="p2-grid"')
      await expect(definition.execute({ ...input, deck_path: 'deck/deck.html', output_path: 'outside.svg' }, exec))
        .rejects.toMatchObject({ code: 'PPT_VISUAL_INVALID' })
      await expect(stat(join(workspace.root, 'outside.svg'))).rejects.toHaveProperty('code', 'ENOENT')
    } finally { await workspace.cleanup() }
  })

  it('loads the optional design reference through the PPT preset itself', async () => {
    const workspace = await createTestWorkspace()
    try {
      const { definition, exec } = await visualTool(workspace.root)
      const result = await definition.execute({ action: 'reference' }, exec)
      expect(result).toMatchObject({ action: 'reference', id: 'dsh-ppt-design-reference', reference: expect.stringContaining('仅供灵感') })
    } finally { await workspace.cleanup() }
  })

  it('renders a cover section and rejects bad input', async () => {
    const workspace = await createTestWorkspace()
    try {
      const { definition, exec } = await visualTool(workspace.root)
      const cover = await definition.execute({
        action: 'cover', id: 'ghost-type',
        cover: { title: '季度复盘', meta: ['Q4', '16:9'] },
        output_path: 'deck/cover.html',
      }, exec)
      expect(String(cover.html)).toContain('data-page="1"')
      expect(String(cover.html)).toContain('季度复盘')
      expect(String(cover.path)).toBe('deck/cover.html')

      await expect(definition.execute({ action: 'pattern', id: 'nope' }, exec))
        .rejects.toMatchObject({ code: 'PPT_VISUAL_INVALID' })
      await expect(definition.execute({ action: 'cover', id: 'ghost-type', cover: { meta: 'not-a-list' } }, exec))
        .rejects.toMatchObject({ code: 'PPT_VISUAL_INVALID' })
      await expect(definition.execute({ action: 'pattern', id: 'grid', output_path: 'deck/grid.txt' }, exec))
        .rejects.toMatchObject({ code: 'PPT_VISUAL_INVALID' })
      await expect(definition.execute({ action: 'pattern', id: 'grid', output_path: '../../escape.svg' }, exec))
        .rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
    } finally { await workspace.cleanup() }
  })
})
