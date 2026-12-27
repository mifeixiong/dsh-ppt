import { execFile } from 'node:child_process'
import { existsSync } from 'node:fs'
import { mkdir, mkdtemp, readFile, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'
import { describe, expect, it } from 'vitest'

const execFileAsync = promisify(execFile)
const repoRoot = fileURLToPath(new URL('../../', import.meta.url))
const dshBin = join(repoRoot, 'node_modules', '@deepseek-ai', 'dsh', 'lib', 'bin.js')

/**
 * End-to-end smoke tests for the shipped artifact. They run against `lib/`, so
 * `pnpm run build` must have produced it first (CI builds before `test:e2e`).
 * The second test drives the real DSH launcher with an isolated DSH_HOME and a
 * throwaway profile that links this checkout as an out-of-tree plugin bundle;
 * `--dump-config` composes the bundle patch layers without calling a model.
 */
describe('published artifact smoke', () => {
  it('loads the five built runtime entries and validates their default config', async () => {
    const manifest = JSON.parse(await readFile(join(repoRoot, 'package.json'), 'utf8')) as {
      exports: Record<string, string | { default?: string }>
    }
    for (const entry of ['.', './tools', './headless', './runtime', './schemas']) {
      const value = manifest.exports[entry]
      expect(value, `package.json is missing export ${entry}`).toBeDefined()
      const target = typeof value === 'string' ? value : value?.default
      expect(target).toMatch(/^\.\/lib\/.+\.mjs$/u)
      expect(existsSync(join(repoRoot, target!)), `${String(target)} is missing; run pnpm run build first`).toBe(true)
    }
    const index = await import(new URL('../../lib/index.mjs', import.meta.url).href) as {
      apply: unknown
      inject: string[]
      Config: (value: unknown) => Record<string, unknown>
      PPT_CORE_TOOL_NAMES: string[]
    }
    expect(index.apply).toBeTypeOf('function')
    expect(index.inject).toEqual(['sandbox', 'subprocess'])
    expect(index.Config({})).toMatchObject({ presetId: 'ppt', outputRoot: 'ppt-output', fontDirs: [] })
    expect(index.PPT_CORE_TOOL_NAMES).toEqual(expect.arrayContaining([
      'ppt_outline', 'html_create', 'ppt_create', 'ppt_update', 'ppt_image', 'ppt_fonts', 'python',
    ]))
    const tools = await import(new URL('../../lib/tools.mjs', import.meta.url).href) as { apply: unknown; name: string }
    expect(tools.apply).toBeTypeOf('function')
    expect(tools.name).toBe('dsh-ppt-tools')
    const headless = await import(new URL('../../lib/headless.mjs', import.meta.url).href) as {
      apply: unknown
      Config: (value: unknown) => Record<string, unknown>
    }
    expect(headless.apply).toBeTypeOf('function')
    // The stock DSH headless runner owns `task` now; this plugin's headless
    // row only carries the preset id it should mount.
    expect(headless.Config({ task: 'smoke' })).toMatchObject({ presetId: 'ppt' })
    const runtime = await import(new URL('../../lib/runtime.mjs', import.meta.url).href) as { createPptRuntime: unknown }
    expect(runtime.createPptRuntime).toBeTypeOf('function')
    const schemas = await import(new URL('../../lib/schemas.mjs', import.meta.url).href) as { PPT_TOOL_NAMES: string[] }
    expect(schemas.PPT_TOOL_NAMES).toContain('python')
  })

  it('composes the plugin bundle into a fresh headless profile through the DSH launcher', async () => {
    const dshHome = await mkdtemp(join(tmpdir(), 'dsh-ppt-e2e-'))
    const profileDir = join(dshHome, 'profiles', 'headless')
    const scopeDir = join(profileDir, 'node_modules', '@mifeixiong')
    const link = join(scopeDir, 'dsh-ppt')
    try {
      await mkdir(scopeDir, { recursive: true })
      // Link the checkout the way `dsh plugin add` installs an out-of-tree bundle.
      await symlink(repoRoot, link, process.platform === 'win32' ? 'junction' : 'dir')
      await writeFile(join(profileDir, 'package.json'), JSON.stringify({
        name: 'dsh-ppt-e2e-profile',
        private: true,
        dsh: { profile: { bundles: ['@deepseek-ai/dsh-base', '@deepseek-ai/dsh-headless', '@mifeixiong/dsh-ppt'] } },
      }, null, 2))
      await writeFile(join(profileDir, 'cordis.patch.yml'), '[]\n')
      const run = async (args: string[]): Promise<string> => {
        const { stdout } = await execFileAsync(process.execPath, [dshBin, ...args], {
          cwd: dshHome,
          env: { ...process.env, DSH_HOME: dshHome },
          timeout: 60_000,
          maxBuffer: 16 * 1024 * 1024,
        })
        return stdout
      }
      const stdout = await run(['--profile', 'headless', '--dump-config'])
      // The launcher expands the `dsh headless` shorthand to the same profile.
      const shorthand = await run(['headless', '--dump-config'])
      for (const dump of [stdout, shorthand]) {
        expect(dump).toContain("name: '@mifeixiong/dsh-ppt'")
        expect(dump).toContain('id: preset-ppt')
        expect(dump).toContain("name: '@mifeixiong/dsh-ppt/tools'")
        expect(dump).toContain("name: '@mifeixiong/dsh-ppt/headless'")
        // All three headless-only rows are composed for the shorthand too, and
        // detect the profile from profileContext rather than the flag spelling.
        expect(dump).toContain('id: ppt-headless-persona')
        expect(dump).toContain('id: ppt-headless-ask-user')
        expect(dump).toContain('id: ppt-headless-bridge')
        expect(dump).toContain('startedBundles')
        expect(dump).toContain("process.argv[2] === 'headless'")
      }
    } finally {
      // Remove the link on its own first: a directory tree containing a junction
      // must never be walked into (that would delete the checkout it points at).
      await rm(link, { recursive: true, force: true }).catch(() => undefined)
      await rm(dshHome, { recursive: true, force: true })
    }
  }, 90_000)
})
