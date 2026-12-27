import { access, mkdir, readFile, rm, symlink, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { validatePptOutline, writePptOutline } from '../../src/outline.ts'
import { apply as applyTools } from '../../src/tools.ts'
import { MINIMAL_OUTLINE } from '../fixtures/minimal-outline.ts'
import { MINIMAL_ART_DIRECTION } from '../fixtures/minimal-art-direction.ts'
import { createTestWorkspace } from '../helpers/workspace.ts'
import type { DiscoveredFont } from '../../src/fonts.ts'

async function symlinksSupported(kind: 'file' | 'dir'): Promise<boolean> {
  const probe = await createTestWorkspace('dsh-ppt-outline-symlink-probe-')
  try {
    if (kind === 'file') {
      await writeFile(join(probe.root, 'target.txt'), 'x')
      await symlink(join(probe.root, 'target.txt'), join(probe.root, 'link.txt'), 'file')
    } else {
      await mkdir(join(probe.root, 'target-dir'))
      await symlink(join(probe.root, 'target-dir'), join(probe.root, 'link-dir'), process.platform === 'win32' ? 'junction' : 'dir')
    }
    return true
  } catch {
    return false
  } finally {
    await probe.cleanup()
  }
}

// Windows only allows file symlinks for elevated or developer-mode users;
// directory junctions work everywhere. Each case runs where its link type works.
const canSymlinkFile = await symlinksSupported('file')
const canSymlinkDir = await symlinksSupported('dir')

function page(overrides: Record<string, unknown> = {}) {
  return {
    page: 1, type: 'content', title: 'Content',
    content: [{ kind: 'point', text: 'A clear point' }],
    style: {
      layout: 'title-content', background: 'light', accent: '#4f46e5',
      title_font: 'Liter', body_font: 'Liter', visual_direction: 'Clear hierarchy and generous whitespace',
    },
    ...overrides,
  }
}

describe('strict PPT outline contract', () => {
  it('normalizes deterministic defaults and writes a non-overwriting outline atomically', async () => {
    const workspace = await createTestWorkspace()
    try {
      const result = await writePptOutline(workspace.root, 'Outline Demo', [page()])
      const stored = JSON.parse(await readFile(`${workspace.root}/${result.outline_path}`, 'utf8'))
      expect(stored[0]).toMatchObject({
        page: 1, style: { accent: '#4F46E5' }, content: [{ level: 1, emphasis: false }],
      })
      expect(result).toMatchObject({ page_count: 1, type_counts: { content: 1 }, blocking_warnings: [] })
      expect(result).toMatchObject({ design_status: 'legacy', warnings: [expect.stringContaining('ART_DIRECTION_MISSING')] })
      const second = await writePptOutline(workspace.root, 'Outline Demo', MINIMAL_OUTLINE)
      expect(second.artifact_dir).toMatch(/outline-demo-2$/)
    } finally {
      await workspace.cleanup()
    }
  })

  it('writes a validated design plan beside the outline and rejects page mismatches before allocation', async () => {
    const workspace = await createTestWorkspace()
    try {
      const result = await writePptOutline(workspace.root, 'Directed', MINIMAL_OUTLINE, 'ppt-output', undefined, MINIMAL_ART_DIRECTION)
      expect(result).toMatchObject({ design_status: 'directed', design_plan_path: expect.stringMatching(/design-plan\.json$/u) })
      const stored = JSON.parse(await readFile(`${workspace.root}/${result.design_plan_path!}`, 'utf8'))
      expect(stored).toMatchObject({ version: 1, slides: [{ page: 1, composition: 'hero' }] })

      const invalid = { ...MINIMAL_ART_DIRECTION, slides: [] }
      await expect(writePptOutline(workspace.root, 'Invalid Direction', MINIMAL_OUTLINE, 'ppt-output', undefined, invalid))
        .rejects.toMatchObject({ code: 'PPT_ART_DIRECTION_INVALID' })
    } finally {
      await workspace.cleanup()
    }
  })

  it('writes installed platform fallbacks into both outline and design plan', async () => {
    const workspace = await createTestWorkspace()
    const characters = new Set([...'中文正文AaZz09_{}[]();'].map(character => character.codePointAt(0)!))
    const pingFang: DiscoveredFont = {
      name: 'PingFang SC', file: '/fonts/PingFang.ttc', sha256: 'b'.repeat(64), familyName: 'PingFang SC',
      postscriptName: 'PingFangSC-Regular', weight: 'Regular', glyphCount: characters.size,
      supportsLatin: true, supportsCjk: true, codePoints: characters,
    }
    const chineseOutline = [{
      page: 1, type: 'content', title: '中文', content: [{ kind: 'point', text: '正文' }],
      style: { ...page().style as object, title_font: 'MiSans', body_font: 'MiSans' },
    }]
    const chineseDirection = {
      ...MINIMAL_ART_DIRECTION,
      typography: Object.fromEntries(Object.keys(MINIMAL_ART_DIRECTION.typography).map(role => [role, { family: 'MiSans', weight: 400 }])),
    }
    try {
      const result = await writePptOutline(
        workspace.root, 'Platform Fonts', chineseOutline, 'ppt-output', undefined, chineseDirection,
        { discovered: [pingFang], platform: 'darwin' },
      )
      const storedOutline = JSON.parse(await readFile(`${workspace.root}/${result.outline_path}`, 'utf8'))
      const storedDesign = JSON.parse(await readFile(`${workspace.root}/${result.design_plan_path!}`, 'utf8'))
      expect(storedOutline[0].style).toMatchObject({ title_font: 'PingFang SC', body_font: 'PingFang SC' })
      expect(Object.values(storedDesign.typography)).toEqual(expect.arrayContaining([
        expect.objectContaining({ family: 'PingFang SC' }),
      ]))
      expect(result.fonts).toEqual(['PingFang SC'])
      expect(result.warnings).toEqual(expect.arrayContaining([expect.stringContaining('FONT_FALLBACK')]))
    } finally {
      await workspace.cleanup()
    }
  })

  it('rejects unknown fields, Unicode boundary overflow, nulls, and non-finite data', () => {
    expect(() => validatePptOutline([{ ...page(), unknown: true }])).toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
    expect(() => validatePptOutline([page({ title: '字'.repeat(61) })])).toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
    expect(() => validatePptOutline([page({ title: null })])).toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
    expect(() => validatePptOutline([page({ content: [{ kind: 'data', label: 'X', value: Number.POSITIVE_INFINITY }] })]))
      .toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
  })

  it('rejects path traversal and mutually present or absent image sources', () => {
    const image = { kind: 'image', role: 'hero', intent: 'Show a hero' }
    expect(() => validatePptOutline([page({ style: { ...page().style as object, layout: 'hero-image' }, content: [{ ...image, asset: '../secret.png' }] })]))
      .toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
    expect(() => validatePptOutline([page({ content: [{ ...image, query: 'city', asset: 'assets/city.png' }] })]))
      .toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
    expect(() => validatePptOutline([page({ content: [image] })]))
      .toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
  })

  it('enforces layout, comparison groups, timeline/process counts, and image-background rules', () => {
    expect(() => validatePptOutline([page({ style: { ...page().style as object, layout: 'closing' } })]))
      .toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
    expect(() => validatePptOutline([page({
      type: 'comparison', style: { ...page().style as object, layout: 'split' },
      content: [{ kind: 'point', text: 'A' }, { kind: 'point', text: 'B' }],
    })])).toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
    expect(() => validatePptOutline([page({
      type: 'timeline', style: { ...page().style as object, layout: 'timeline-horizontal' },
      content: [{ kind: 'point', text: 'A' }, { kind: 'point', text: 'B' }],
    })])).toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
    expect(() => validatePptOutline([page({
      style: { ...page().style as object, background: 'image' }, content: [{ kind: 'point', text: 'No background asset' }],
    })])).toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
  })

  it('blocks charts with missing data unless an explicit production note records pending data', async () => {
    const chart = { kind: 'chart', chart_type: 'bar', subject: 'Comparison', takeaway: 'A leads' }
    expect(() => validatePptOutline([page({ content: [chart] })])).toThrow(expect.objectContaining({ code: 'PPT_OUTLINE_INVALID' }))
    const workspace = await createTestWorkspace()
    try {
      const result = await writePptOutline(workspace.root, 'Pending chart', [page({ content: [
        chart, { kind: 'note', purpose: 'production', text: '待补数据，生成HTML前必须核验' },
      ] })])
      expect(result.blocking_warnings).toEqual(['page 1: chart data is explicitly pending'])
    } finally {
      await workspace.cleanup()
    }
  })

  it('rewrites an existing artifact_dir in place so retries do not allocate -2/-3 directories', async () => {
    const workspace = await createTestWorkspace()
    try {
      const first = await writePptOutline(workspace.root, 'Retry Demo', MINIMAL_OUTLINE, 'ppt-output', undefined, MINIMAL_ART_DIRECTION)
      const revisedDirection = { ...MINIMAL_ART_DIRECTION, concept: 'Revised editorial clarity' }
      const second = await writePptOutline(
        workspace.root, undefined, [page({ title: 'Revised title' })], 'ppt-output', undefined, revisedDirection,
        undefined, undefined, first.artifact_dir,
      )
      expect(second.artifact_dir).toBe(first.artifact_dir)
      expect(second.outline_path).toBe(first.outline_path)
      expect(second.design_plan_path).toBe(first.design_plan_path)
      expect(second.design_status).toBe('directed')
      expect(JSON.parse(await readFile(join(workspace.root, second.outline_path), 'utf8'))[0].title).toBe('Revised title')
      expect(JSON.parse(await readFile(join(workspace.root, second.design_plan_path!), 'utf8')).concept).toBe('Revised editorial clarity')
      await expect(access(join(workspace.root, 'ppt-output', 'retry-demo-2'))).rejects.toBeTruthy()
      await expect(access(join(workspace.root, 'ppt-output', 'retry-demo-3'))).rejects.toBeTruthy()

      // A legacy rewrite removes the stale sibling plan instead of letting html_create infer it.
      const legacy = await writePptOutline(
        workspace.root, undefined, MINIMAL_OUTLINE, 'ppt-output', undefined, undefined, undefined, undefined, first.artifact_dir,
      )
      expect(legacy.artifact_dir).toBe(first.artifact_dir)
      expect(legacy.design_status).toBe('legacy')
      expect(legacy.design_plan_path).toBeUndefined()
      await expect(access(join(workspace.root, first.artifact_dir, 'design-plan.json'))).rejects.toBeTruthy()
      expect(JSON.parse(await readFile(join(workspace.root, legacy.outline_path), 'utf8'))[0].title).toBe('PPT Creator')
    } finally {
      await workspace.cleanup()
    }
  })

  it('keeps the previous revision when an in-place rewrite is aborted', async () => {
    const workspace = await createTestWorkspace()
    try {
      const first = await writePptOutline(workspace.root, 'Abort Demo', MINIMAL_OUTLINE, 'ppt-output', undefined, MINIMAL_ART_DIRECTION)
      const beforeOutline = await readFile(join(workspace.root, first.outline_path), 'utf8')
      const beforePlan = await readFile(join(workspace.root, first.design_plan_path!), 'utf8')
      const controller = new AbortController()
      controller.abort('cancelled')
      await expect(writePptOutline(
        workspace.root, undefined, [page()], 'ppt-output', controller.signal, { ...MINIMAL_ART_DIRECTION, concept: 'Aborted rewrite' },
        undefined, undefined, first.artifact_dir,
      )).rejects.toMatchObject({ code: 'PPT_ABORTED' })
      expect(await readFile(join(workspace.root, first.outline_path), 'utf8')).toBe(beforeOutline)
      expect(await readFile(join(workspace.root, first.design_plan_path!), 'utf8')).toBe(beforePlan)
    } finally {
      await workspace.cleanup()
    }
  })

  it('requires a title for a new artifact and rejects a missing artifact_dir without allocating', async () => {
    const workspace = await createTestWorkspace()
    try {
      await expect(writePptOutline(workspace.root, undefined, MINIMAL_OUTLINE)).rejects.toMatchObject({ code: 'PPT_OUTLINE_INVALID' })
      await expect(access(join(workspace.root, 'ppt-output'))).rejects.toBeTruthy()
      await expect(writePptOutline(
        workspace.root, 'Missing', MINIMAL_OUTLINE, 'ppt-output', undefined, undefined, undefined, undefined, 'ppt-output/does-not-exist',
      )).rejects.toMatchObject({ code: 'PPT_PATH_INVALID' })
      await expect(access(join(workspace.root, 'ppt-output', 'missing'))).rejects.toBeTruthy()
    } finally {
      await workspace.cleanup()
    }
  })

  it('refuses to reuse a directory outside the configured output root', async () => {
    const workspace = await createTestWorkspace()
    try {
      const other = await writePptOutline(workspace.root, 'Other Root', MINIMAL_OUTLINE, 'other-root')
      await writePptOutline(workspace.root, 'Configured Root', MINIMAL_OUTLINE, 'ppt-output')
      await expect(writePptOutline(
        workspace.root, undefined, MINIMAL_OUTLINE, 'ppt-output', undefined, undefined, undefined, undefined, other.artifact_dir,
      )).rejects.toMatchObject({ code: 'PPT_PATH_INVALID', message: expect.stringContaining('output root') })
      expect(JSON.parse(await readFile(join(workspace.root, other.outline_path), 'utf8'))[0].title).toBe('PPT Creator')
    } finally {
      await workspace.cleanup()
    }
  })

  it('rejects arbitrary directories and leaves their files untouched', async () => {
    const workspace = await createTestWorkspace()
    try {
      await writePptOutline(workspace.root, 'Existing', MINIMAL_OUTLINE)
      const arbitrary = join(workspace.root, 'ppt-output', 'not-an-artifact')
      await mkdir(arbitrary, { recursive: true })
      const sentinel = { sentinel: 'keep this plan' }
      await writeFile(join(arbitrary, 'design-plan.json'), JSON.stringify(sentinel))
      await writeFile(join(arbitrary, 'notes.txt'), 'keep')
      await expect(writePptOutline(
        workspace.root, undefined, MINIMAL_OUTLINE, 'ppt-output', undefined, undefined, undefined, undefined, 'ppt-output/not-an-artifact',
      )).rejects.toMatchObject({ code: 'PPT_PATH_INVALID', message: expect.stringContaining('does not look like') })
      // A legacy rewrite must not delete the plan of a directory it refused to reuse.
      expect(JSON.parse(await readFile(join(arbitrary, 'design-plan.json'), 'utf8'))).toEqual(sentinel)
      expect(await readFile(join(arbitrary, 'notes.txt'), 'utf8')).toBe('keep')
      await expect(access(join(arbitrary, 'outline.json'))).rejects.toBeTruthy()
    } finally {
      await workspace.cleanup()
    }
  })

  it('accepts a directory that carries only assets/source-manifest.json as an artifact', async () => {
    const workspace = await createTestWorkspace()
    try {
      const root = join(workspace.root, 'ppt-output', 'manual')
      await mkdir(join(root, 'assets'), { recursive: true })
      await writeFile(join(root, 'assets', 'source-manifest.json'), JSON.stringify({ version: 1, assets: [] }))
      const result = await writePptOutline(
        workspace.root, undefined, MINIMAL_OUTLINE, 'ppt-output', undefined, undefined, undefined, undefined, 'ppt-output/manual',
      )
      expect(result.artifact_dir).toBe('ppt-output/manual')
      expect(JSON.parse(await readFile(join(workspace.root, result.outline_path), 'utf8'))[0].title).toBe('PPT Creator')
      expect(JSON.parse(await readFile(join(root, 'assets', 'source-manifest.json'), 'utf8'))).toEqual({ version: 1, assets: [] })
    } finally {
      await workspace.cleanup()
    }
  })

  it.runIf(canSymlinkDir)('rejects symlinked assets or preview directories that resolve outside the artifact', async () => {
    const workspace = await createTestWorkspace()
    const outside = await createTestWorkspace('dsh-ppt-artifact-outside-')
    const linkType = process.platform === 'win32' ? 'junction' : 'dir'
    try {
      for (const subdir of ['assets', 'preview'] as const) {
        const first = await writePptOutline(workspace.root, `Linked ${subdir}`, MINIMAL_OUTLINE)
        const target = join(workspace.root, first.artifact_dir, subdir)
        await rm(target, { recursive: true, force: true })
        await symlink(outside.root, target, linkType)
        await expect(writePptOutline(
          workspace.root, undefined, MINIMAL_OUTLINE, 'ppt-output', undefined, undefined, undefined, undefined, first.artifact_dir,
        )).rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
        await expect(access(join(outside.root, 'images'))).rejects.toBeTruthy()
        await expect(access(join(outside.root, 'source-manifest.json'))).rejects.toBeTruthy()
        await rm(target, { force: true })
      }
    } finally {
      await outside.cleanup()
      await workspace.cleanup()
    }
  })

  it.runIf(canSymlinkDir)('rejects a symlink to a sibling directory inside the workspace but outside the artifact', async () => {
    const workspace = await createTestWorkspace()
    try {
      const first = await writePptOutline(workspace.root, 'Sibling Link', MINIMAL_OUTLINE)
      const sibling = join(workspace.root, 'sibling')
      await mkdir(sibling, { recursive: true })
      const assets = join(workspace.root, first.artifact_dir, 'assets')
      await rm(assets, { recursive: true, force: true })
      await symlink(sibling, assets, process.platform === 'win32' ? 'junction' : 'dir')
      await expect(writePptOutline(
        workspace.root, undefined, MINIMAL_OUTLINE, 'ppt-output', undefined, undefined, undefined, undefined, first.artifact_dir,
      )).rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
      await expect(access(join(sibling, 'images'))).rejects.toBeTruthy()
      await rm(assets, { force: true })
    } finally {
      await workspace.cleanup()
    }
  })

  it.runIf(canSymlinkFile)('rejects escaping design-plan and source-manifest file symlinks before reading or deleting them', async () => {
    const workspace = await createTestWorkspace()
    const outside = await createTestWorkspace('dsh-ppt-artifact-outside-')
    try {
      const outsidePlan = join(outside.root, 'design-plan.json')
      await writeFile(outsidePlan, JSON.stringify({ sentinel: 'outside plan' }))
      const first = await writePptOutline(workspace.root, 'Plan Link', MINIMAL_OUTLINE, 'ppt-output', undefined, MINIMAL_ART_DIRECTION)
      const planPath = join(workspace.root, first.design_plan_path!)
      await rm(planPath, { force: true })
      await symlink(outsidePlan, planPath, 'file')
      await expect(writePptOutline(
        workspace.root, undefined, MINIMAL_OUTLINE, 'ppt-output', undefined, undefined, undefined, undefined, first.artifact_dir,
      )).rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
      expect(await readFile(outsidePlan, 'utf8')).toBe(JSON.stringify({ sentinel: 'outside plan' }))
      await rm(planPath, { force: true })

      const second = await writePptOutline(workspace.root, 'Manifest Link', MINIMAL_OUTLINE)
      const outsideManifest = join(outside.root, 'source-manifest.json')
      await writeFile(outsideManifest, JSON.stringify({ version: 1, assets: [] }))
      const manifestPath = join(workspace.root, second.artifact_dir, 'assets', 'source-manifest.json')
      await rm(manifestPath, { force: true })
      await symlink(outsideManifest, manifestPath, 'file')
      await expect(writePptOutline(
        workspace.root, undefined, MINIMAL_OUTLINE, 'ppt-output', undefined, undefined, undefined, undefined, second.artifact_dir,
      )).rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
      expect(await readFile(outsideManifest, 'utf8')).toBe(JSON.stringify({ version: 1, assets: [] }))
      await rm(manifestPath, { force: true })
    } finally {
      await outside.cleanup()
      await workspace.cleanup()
    }
  })
})

function capturePptFontsInstallDescription(): string {
  const definitions = new Map<string, { parameters?: { properties?: Record<string, { description?: string }> } }>()
  const ctx = {
    tools: {
      register(definition: { name: string; parameters?: { properties?: Record<string, { description?: string }> } }) {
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
    pptRuntime: { options: {}, recordToolSurface() {} },
  }
  applyTools(ctx as never)
  return definitions.get('ppt_fonts')?.parameters?.properties?.install_path?.description ?? ''
}

describe('ppt_fonts install_path contract', () => {
  it('documents install_path as a workspace-only path rather than any absolute path', () => {
    const description = capturePptFontsInstallDescription()
    expect(description).toContain('workspace')
    expect(description).toContain('Paths outside the workspace are rejected')
    expect(description).not.toContain('workspace-relative or absolute')
  })
})

function captureToolDefinitions(): Map<string, {
  description?: string
  parameters?: { properties?: Record<string, Record<string, unknown>> }
}> {
  const definitions = new Map<string, {
    description?: string
    parameters?: { properties?: Record<string, Record<string, unknown>> }
  }>()
  const ctx = {
    tools: {
      register(definition: { name: string; description?: string; parameters?: { properties?: Record<string, Record<string, unknown>> } }) {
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
    pptRuntime: { options: {}, recordToolSurface() {} },
  }
  applyTools(ctx as never)
  return definitions
}

describe('PPT tool discoverability contracts', () => {
  it('documents the data-art contract on html_create, including the text-leaf anchor and data-art-on', () => {
    const description = captureToolDefinitions().get('html_create')?.description ?? ''
    for (const attribute of [
      'data-art-composition', 'data-art-density', 'data-art-background',
      'data-art-role="visual-anchor"', 'data-art-role="frame"', 'data-art-on',
    ]) {
      expect(description).toContain(attribute)
    }
    expect(description).toContain('text leaf')
    expect(description).toContain('element box')
    expect(description).toContain('not an on/off switch')
  })

  it('documents the visual-review template and overwrite behavior on ppt_create', () => {
    const create = captureToolDefinitions().get('ppt_create')!
    expect(create.description).toContain('visual-review.template.json')
    expect(create.description).toContain('reviewed_assets')
    expect(create.description).toContain('severity')
    expect(create.description).toContain('overwrite')
    const overwrite = create.parameters?.properties?.overwrite as { type?: string; description?: string } | undefined
    expect(overwrite?.type).toBe('boolean')
    expect(overwrite?.description).toContain('temporary file')
  })

  it('documents element_edits, its exclusions, and the visual-review template on ppt_update', () => {
    const update = captureToolDefinitions().get('ppt_update')!
    expect(update.description).toContain('element_edits')
    expect(update.description).toContain('visual-review.template.json')
    expect(update.description).toContain('visual-review.json')
    expect(update.description).toContain('findings')
    const edits = update.parameters?.properties?.element_edits as {
      type?: string
      items?: { properties?: Record<string, unknown> }
    } | undefined
    expect(edits?.type).toBe('array')
    expect(Object.keys(edits?.items?.properties ?? {}).sort()).toEqual([
      'fill', 'h', 'id', 'page', 'replace', 'text', 'text_color', 'w', 'x', 'y',
    ])
    const outlinePath = update.parameters?.properties?.outline_path as { required?: boolean } | undefined
    expect(outlinePath?.required).not.toBe(true)
    const pages = update.parameters?.properties?.pages as { required?: boolean } | undefined
    expect(pages?.required).not.toBe(true)
  })

  it('points ppt_image at the visual-review template and finding shape', () => {
    const description = captureToolDefinitions().get('ppt_image')?.description ?? ''
    expect(description).toContain('visual-review.template.json')
    expect(description).toContain('reviewed_assets')
    expect(description).toContain('severity')
    expect(description).toContain('message')
  })
})
