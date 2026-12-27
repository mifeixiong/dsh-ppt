import { lstat, mkdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { describe, expect, it, vi } from 'vitest'
import { allocateArtifactDirectory, SourceManifest } from '../../src/artifacts.ts'
import { resolveRegisteredFont, type DiscoveredFont } from '../../src/fonts.ts'
import { createPptRuntime } from '../../src/runtime.ts'
import { SessionResourceRegistry } from '../../src/session-resources.ts'
import { createTestWorkspace } from '../helpers/workspace.ts'

describe('session resources and artifacts', () => {
  it('isolates owner resources and cleans only uncommitted temporary paths', async () => {
    const workspace = await createTestWorkspace()
    const registry = new SessionResourceRegistry()
    try {
      const ownerA = { agentId: 'a', sessionId: 'one' }
      const ownerB = { agentId: 'b', sessionId: 'two' }
      registry.open(ownerA, workspace.root)
      registry.open(ownerB, workspace.root)
      const temporary = join(workspace.root, 'temporary-a')
      const delivered = join(workspace.root, 'delivered.txt')
      await mkdir(temporary)
      await writeFile(delivered, 'keep')
      let disposed = false
      registry.trackTemporaryPath(ownerA, temporary)
      registry.track(ownerA, { label: 'browser', dispose() { disposed = true } })
      await registry.release(ownerA)
      expect(disposed).toBe(true)
      await expect(readFile(delivered, 'utf8')).resolves.toBe('keep')
      expect(registry.state(ownerB)?.workspace).toBe(workspace.root)
    } finally {
      await registry.dispose()
      await workspace.cleanup()
    }
  })

  it('rolls back a failed release, keeps only failed cleanup tracked, and retries', async () => {
    const workspace = await createTestWorkspace()
    const registry = new SessionResourceRegistry()
    try {
      const owner = { agentId: 'a', sessionId: 'retry' }
      registry.open(owner, workspace.root)
      const temporary = join(workspace.root, 'temporary-retry')
      await mkdir(temporary)
      await writeFile(join(temporary, 'file.txt'), 'x')
      registry.trackTemporaryPath(owner, temporary)
      const order: string[] = []
      let attempts = 0
      registry.track(owner, { label: 'first', dispose() { order.push('first') } })
      registry.track(owner, {
        label: 'flaky',
        dispose() {
          order.push('flaky')
          attempts += 1
          if (attempts === 1) throw new Error('resource busy')
        },
      })
      await expect(registry.release(owner)).rejects.toBeInstanceOf(AggregateError)
      // Reverse tracking order, and both disposals were attempted despite the failure.
      expect(order).toEqual(['flaky', 'first'])
      expect(registry.state(owner)?.resourceCount).toBe(1)
      expect(registry.state(owner)?.temporaryPaths.size).toBe(0)
      await expect(lstat(temporary)).rejects.toMatchObject({ code: 'ENOENT' })
      await registry.release(owner)
      expect(attempts).toBe(2)
      expect(registry.state(owner)).toBeUndefined()
    } finally {
      await registry.dispose()
      await workspace.cleanup()
    }
  })

  it('rolls back the disposed flag when session disposal fails so it can be retried', async () => {
    const workspace = await createTestWorkspace()
    const registry = new SessionResourceRegistry()
    try {
      const owner = { agentId: 'a', sessionId: 'dispose-retry' }
      registry.open(owner, workspace.root)
      let attempts = 0
      registry.track(owner, {
        label: 'flaky',
        dispose() {
          attempts += 1
          if (attempts === 1) throw new Error('still busy')
        },
      })
      await expect(registry.dispose()).rejects.toBeInstanceOf(AggregateError)
      expect(registry.state(owner)?.resourceCount).toBe(1)
      await registry.dispose()
      expect(attempts).toBe(2)
      expect(registry.state(owner)).toBeUndefined()
    } finally {
      await workspace.cleanup()
    }
  })

  it('disposes runtime services with allSettled so one failure does not skip the other', async () => {
    const runtime = createPptRuntime()
    let browserAttempts = 0
    const browserDispose = vi.fn(async () => {
      browserAttempts += 1
      if (browserAttempts === 1) throw new Error('browser stuck')
    })
    const resourcesDispose = vi.fn(async () => undefined)
    ;(runtime.browser as unknown as { dispose: () => Promise<void> }).dispose = browserDispose
    ;(runtime.resources as unknown as { dispose: () => Promise<void> }).dispose = resourcesDispose
    await expect(runtime.dispose()).rejects.toBeInstanceOf(AggregateError)
    expect(resourcesDispose).toHaveBeenCalledTimes(1)
    await expect(runtime.dispose()).resolves.toBeUndefined()
    expect(browserDispose).toHaveBeenCalledTimes(2)
    expect(resourcesDispose).toHaveBeenCalledTimes(2)
    // Once disposal succeeds it is idempotent.
    await runtime.dispose()
    expect(browserDispose).toHaveBeenCalledTimes(2)
  })

  it('allocates deterministic non-overwriting directories and appends hashed source records', async () => {
    const workspace = await createTestWorkspace()
    try {
      const first = await allocateArtifactDirectory(workspace.root, 'Quarterly Review')
      const second = await allocateArtifactDirectory(workspace.root, 'Quarterly Review')
      expect(first.root).not.toBe(second.root)
      expect(second.root).toMatch(/quarterly-review-2$/)
      const image = join(first.images, 'chart.png')
      await writeFile(image, 'fixture')
      const manifest = new SourceManifest(workspace.root, first.sourceManifest)
      const item = await manifest.append({
        original_url: 'https://images.example/chart.png',
        source_page: 'https://example/source',
        fetched_at: '2026-08-24T00:00:00.000Z',
        author: null,
        license: 'unknown',
        license_url: null,
        localFile: image,
      })
      expect(item.local_path).toBe('images/chart.png')
      expect(item.sha256).toMatch(/^[a-f0-9]{64}$/)
      expect(JSON.parse(await readFile(first.sourceManifest, 'utf8')).assets).toHaveLength(1)
    } finally {
      await workspace.cleanup()
    }
  })

  it('uses only deterministic registered font fallbacks with glyph coverage', () => {
    const latin = new Set([...'AaZz09Hello'].map(character => character.codePointAt(0)!))
    const fallback: DiscoveredFont = {
      name: 'HedvigLettersSans', file: '/fonts/hedvig.ttf', sha256: 'a'.repeat(64), familyName: 'HedvigLettersSans',
      postscriptName: null, weight: 'Regular', glyphCount: latin.size, supportsLatin: true, supportsCjk: false, codePoints: latin,
    }
    expect(resolveRegisteredFont('Liter', 'Hello', [fallback])).toMatchObject({ fallback: true, resolved: { name: 'HedvigLettersSans' } })
    // An unknown family degrades to a deterministic registry-order fallback rather
    // than aborting: a deck authored against a newer registry must still render.
    expect(resolveRegisteredFont('Unregistered', 'Hello', [fallback]))
      .toMatchObject({ requested: 'Unregistered', fallback: true, resolved: { name: 'HedvigLettersSans' } })
    expect(() => resolveRegisteredFont('MiSans', '中文', [fallback])).toThrow(expect.objectContaining({ code: 'PPT_DEPENDENCY_MISSING' }))
  })
})
