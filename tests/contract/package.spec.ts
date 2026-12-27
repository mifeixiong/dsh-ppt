import { existsSync } from 'node:fs'
import { readFile } from 'node:fs/promises'
import { describe, expect, it } from 'vitest'
import { inject } from '../../src/index.ts'

const repoRoot = new URL('../../', import.meta.url)

describe('package contract', () => {
  it('publishes the five runtime entries and three-platform support', async () => {
    const manifest = JSON.parse(await readFile(new URL('package.json', repoRoot), 'utf8')) as {
      name: string
      engines: { node: string; dsh: string }
      main: string
      os: string[]
      exports: Record<string, string | { types: string; default: string }>
      files: string[]
    }
    expect(manifest.name).toBe('@mifeixiong/dsh-ppt')
    expect(manifest.engines.dsh).toBe('^0.4.0-alpha.1')
    expect(manifest.os).toEqual(['darwin', 'linux', 'win32'])
    expect(Object.keys(manifest.exports)).toEqual(expect.arrayContaining(['.', './tools', './headless', './runtime', './schemas']))
    expect(manifest.files).toContain('cordis.patch.yml')
    // README links into docs/ and assets/, so both directories must be in the
    // published tarball; otherwise GitHub renders the links but npm users get 404s.
    expect(manifest.files).toEqual(expect.arrayContaining(['docs/**', 'assets/**']))
    expect(manifest.files).not.toContain('preset/**')
    expect(manifest.main).toBe('lib/index.mjs')
    expect(inject).toEqual(['sandbox', 'subprocess'])
    for (const value of Object.values(manifest.exports)) {
      if (typeof value !== 'object') continue
      expect(value.default).toMatch(/^\.\/lib\/.+\.mjs$/u)
      expect(value.types).toMatch(/^\.\/lib\/types\/.+\.d\.ts$/u)
    }
  })

  it('declares sharp as a required peer instead of publishing a private native copy', async () => {
    const manifest = JSON.parse(await readFile(new URL('package.json', repoRoot), 'utf8')) as {
      dependencies: Record<string, string>
      devDependencies: Record<string, string>
      peerDependencies: Record<string, string>
      peerDependenciesMeta?: Record<string, { optional?: boolean }>
    }
    expect(manifest.dependencies).not.toHaveProperty('sharp')
    expect(manifest.devDependencies.sharp).toBe('0.35.4')
    expect(manifest.peerDependencies.sharp).toBe('^0.35.3')
    // Four modules import sharp at top level with no fallback, so marking the
    // peer optional would let package managers install a package that cannot load.
    expect(manifest.peerDependenciesMeta ?? {}).not.toHaveProperty('sharp')
  })

  it('keeps the default test run free of integration and e2e suites', async () => {
    const manifest = JSON.parse(await readFile(new URL('package.json', repoRoot), 'utf8')) as {
      scripts: Record<string, string>
    }
    expect(manifest.scripts.test).toBe('vitest run tests/unit tests/contract')
    expect(manifest.scripts['test:unit']).toBe('vitest run tests/unit tests/contract')
    expect(manifest.scripts['test:integration']).toBe('vitest run tests/integration')
    expect(manifest.scripts['test:e2e']).toBe('vitest run tests/e2e')
    expect(manifest.scripts['test:all']).toBe('vitest run')
  })

  it('ships every docs/ and assets/ file the READMEs link to', async () => {
    const manifest = JSON.parse(await readFile(new URL('package.json', repoRoot), 'utf8')) as { files: string[] }
    for (const readme of ['README.md', 'README.en.md']) {
      const source = await readFile(new URL(readme, repoRoot), 'utf8')
      const targets = new Set<string>()
      for (const match of source.matchAll(/\]\(([^)\s]+)\)|<img[^>]+src="([^"]+)"/gu)) {
        const raw = match[1] ?? match[2]
        const target = raw?.split('#')[0]
        if (target !== undefined && (target.startsWith('docs/') || target.startsWith('assets/'))) targets.add(target)
      }
      expect(targets.size, `${readme} should link at least one shipped doc or asset`).toBeGreaterThan(0)
      for (const target of targets) {
        expect(existsSync(new URL(target, repoRoot)), `${readme} links to missing ${target}`).toBe(true)
        const top = target.split('/')[0]
        expect(manifest.files, `${readme} link ${target} must be covered by package.json files`).toContain(`${top}/**`)
      }
    }
  })

  it('runs typecheck, unit tests, build and a committed-lib check in CI', async () => {
    const workflow = await readFile(new URL('.github/workflows/ci.yml', repoRoot), 'utf8')
    for (const command of ['pnpm run typecheck', 'pnpm run test:unit', 'pnpm run build', 'pnpm run test:e2e', 'git status --porcelain -- lib']) {
      expect(workflow, `CI workflow must run ${command}`).toContain(command)
    }
  })

  it('documents in-place element edits, overwrite, review templates, render approval and the 17 motifs', async () => {
    for (const file of ['README.md', 'README.en.md']) {
      const source = await readFile(new URL(file, repoRoot), 'utf8')
      for (const token of [
        'element_edits', 'overwrite', 'visual-review.template.json', 'nativeRenderApproval',
        'data-art-on', 'checkerboard', 'hazard-stripe', '17 ',
        // Task-27 corrections: top-level shapes only, fill has no null form,
        // overwrite rollback + previous-review archive, and passed conditions.
        'p:spTree', 'grpSp', 'visual-review.previous.json', 'render_status', 'PPT_UPDATE_ELEMENT_NOT_FOUND',
      ]) {
        expect(source, `${file} must document ${token.trim()}`).toContain(token)
      }
      // The motif library grew from 15 to 17; a stale count would misstate the tool surface.
      expect(source, `${file} still carries the old 15-motif count`).not.toMatch(/\b15 (?:类|self-contained SVG)/u)
      // The tool schema only accepts a string fill; documenting a null form would mislead callers.
      expect(source, `${file} must not advertise a null fill`).not.toMatch(/`"none"` \/ `null`|with `"none"` \/ `null`/u)
      // Only implemented data-art attributes belong in the contract docs.
      expect(source, `${file} must not document unimplemented data-art attributes`).not.toMatch(/data-art-(?:anchor|title-treatment|title)\b/u)
    }
    const workflow = await readFile(new URL('docs/agent-workflow.md', repoRoot), 'utf8')
    for (const token of [
      'element_edits', 'data-art-on', 'nativeRenderApproval', 'visual-review.template.json', 'PPT_UPDATE_ELEMENT_NOT_FOUND',
      'p:spTree', 'grpSp', 'visual-review.previous.json', 'render_status', 'commitFilesAtomically',
    ]) {
      expect(workflow, `docs/agent-workflow.md must document ${token}`).toContain(token)
    }
    expect(workflow, 'docs/agent-workflow.md must not document unimplemented data-art attributes').not.toMatch(/data-art-(?:anchor|title-treatment|title)\b/u)
    const rules = await readFile(new URL('docs/design-rules.md', repoRoot), 'utf8')
    for (const token of ['data-art-on', 'ART_SILHOUETTE_REPEATED']) {
      expect(rules, `docs/design-rules.md must document ${token}`).toContain(token)
    }
    expect(rules, 'docs/design-rules.md must not document unimplemented data-art attributes').not.toMatch(/data-art-(?:anchor|title-treatment|title)\b/u)
  })

  it('ships a valid host entry and a headless-only preset bridge', async () => {
    const plugin = JSON.parse(await readFile(new URL('dsh-plugin.json', repoRoot), 'utf8')) as {
      version: string
      facets: { host: { entry: string } }
    }
    const manifest = JSON.parse(await readFile(new URL('package.json', repoRoot), 'utf8')) as { version: string }
    expect(plugin.version).toBe(manifest.version)
    // Windows checkouts with core.autocrlf=true hand us CRLF; the contract is
    // about the YAML content, not the platform's line-ending convention.
    const patch = (await readFile(new URL('cordis.patch.yml', repoRoot), 'utf8')).replace(/\r\n/gu, '\n')
    expect(plugin.facets.host.entry).toBe('lib/index.mjs')
    expect(patch).toContain("name: '@deepseek-ai/dsh-agent-preset'")
    // The preset registry is shipped by the host profile; inserting a second
    // registry row here collides with it.
    expect(patch).not.toContain("name: '@deepseek-ai/dsh-agent-preset-registry'")
    expect(patch).toContain("name: '@mifeixiong/dsh-ppt/headless'")
    expect(patch).toContain("name: '@deepseek-ai/dsh-tool-registry-native'")
    expect(patch).not.toContain('dsh-agent-tool-presentation')
    // DSH 0.4's stock headless runner stays enabled: it owns stdin, --json,
    // --session-id, permission options and exit codes. The plugin only adds a
    // headless-only bridge that mounts the PPT tool surface per Agent.
    expect(patch).not.toMatch(/^- id: headless-runner\b/mu)
    expect(patch).not.toContain('headlessStartup')
    expect(patch).toMatch(/id: ppt-headless-bridge[\s\S]*?name: '@mifeixiong\/dsh-ppt\/headless'[\s\S]*?config:\n\s+presetId: ppt/u)
    expect(patch.match(/process\.argv\.includes\('--profile=headless'\)/gu)).toHaveLength(3)
    // The three headless rows detect the profile from the launcher's
    // profileContext (covers `dsh headless` shorthand, `--profile headless`,
    // `--profile=headless`, and custom profiles carrying the headless bundle),
    // with an argv fallback for programmatic boots that provide no context.
    expect(patch.match(/startedBundles\?\.includes\('@deepseek-ai\/dsh-headless'\)/gu)).toHaveLength(3)
    expect(patch.match(/process\.argv\[2\] === 'headless'/gu)).toHaveLength(3)
  })
})
