import { readFileSync } from 'node:fs'
import AgentPreset from '@deepseek-ai/dsh-agent-preset'
import { Config as PersonaConfig } from '@deepseek-ai/dsh-persona'
import { Config as ToolAskUserConfig } from '@deepseek-ai/dsh-tool-ask-user'
import { Config as ToolBashConfig } from '@deepseek-ai/dsh-tool-bash'
import { Config as ToolFsConfig } from '@deepseek-ai/dsh-tool-fs'
import { Config as ToolRegistryNativeConfig } from '@deepseek-ai/dsh-tool-registry-native'
import { Config as ToolTodoConfig } from '@deepseek-ai/dsh-tool-todo'
import yaml from 'js-yaml'
import { describe, expect, it } from 'vitest'
import { Config as HeadlessConfig } from '../../src/headless.ts'
import { Config as PptHostConfig } from '../../src/index.ts'

function loadPatch(): Array<Record<string, unknown>> {
  const source = readFileSync(new URL('../../cordis.patch.yml', import.meta.url), 'utf8')
  // `!!js` scalars stay unevaluated strings: only the row shape is under test.
  const schema = yaml.DEFAULT_SCHEMA.extend([
    new yaml.Type('tag:yaml.org,2002:js', { kind: 'scalar', construct: (data: string) => data }),
  ])
  return yaml.load(source, { schema }) as Array<Record<string, unknown>>
}

interface Row {
  id?: string
  name?: string
  disabled?: unknown
  config?: Record<string, unknown>
  insert?: Row[]
}

function allRows(entries: Row[]): Row[] {
  const rows: Row[] = []
  for (const entry of entries) {
    if (Array.isArray(entry.insert)) rows.push(...allRows(entry.insert))
    else rows.push(entry)
  }
  return rows
}

/**
 * Every plugin row carries config that only its own package can validate. A 0.1
 * preset file was migrated here by hand, and `persona` kept its removed `text`
 * key, so the preset failed to mount with `$.prefix missing required value`.
 * These assertions run each row through the owning package's published Config.
 */
describe('PPT preset row configuration', () => {
  const rows = allRows(loadPatch() as Row[])
  const preset = rows.find(row => row.id === 'preset-ppt')
  const headlessPersona = rows.find(row => row.id === 'ppt-headless-persona')
  const headlessAskUser = rows.find(row => row.id === 'ppt-headless-ask-user')
  const headlessBridge = rows.find(row => row.id === 'ppt-headless-bridge')

  // Schemastery schemas are callable validators, but each package's generic signature
  // differs; the map is typed by the one contract the assertions below rely on.
  const pluginConfig = {
    '@deepseek-ai/dsh-persona': PersonaConfig,
    '@deepseek-ai/dsh-tool-registry-native': ToolRegistryNativeConfig,
    '@deepseek-ai/dsh-tool-bash': ToolBashConfig,
    '@deepseek-ai/dsh-tool-fs': ToolFsConfig,
    '@deepseek-ai/dsh-tool-ask-user': ToolAskUserConfig,
    '@deepseek-ai/dsh-tool-todo': ToolTodoConfig,
  } as unknown as Record<string, (value: unknown) => unknown>

  it('declares a definition the preset package accepts', () => {
    expect(preset).toBeDefined()
    expect(() => AgentPreset.Config(preset!.config as never)).not.toThrow()
    expect(preset!.config?.id).toBe('ppt')
  })

  it('gives every plugin row config that its own package accepts', () => {
    const plugins = preset!.config?.plugins as Row[]
    expect(plugins.length).toBeGreaterThan(0)
    const checked: string[] = []
    for (const row of plugins) {
      const validate = row.name === undefined ? undefined : pluginConfig[row.name]
      if (validate === undefined || row.config === undefined) continue
      expect(() => validate(row.config), `${String(row.id)} (${String(row.name)}) config must satisfy its package Config`).not.toThrow()
      checked.push(String(row.id))
    }
    // Guards against silently skipping a row whose Config stopped being exported.
    expect(checked).toEqual(['persona', 'tool-todo'])
  })

  it('mounts the native tool registry directly instead of the removed presentation selector', () => {
    const plugins = preset!.config?.plugins as Row[]
    const registry = plugins.find(row => row.id === 'tool-registry-native')
    expect(registry?.name).toBe('@deepseek-ai/dsh-tool-registry-native')
    expect(registry?.config).toBeUndefined()
    expect(JSON.stringify(rows)).not.toContain('dsh-agent-tool-presentation')
  })

  it('keys the persona prompt on prefix, the field 0.2 requires', () => {
    const persona = (preset!.config?.plugins as Row[]).find(row => row.id === 'persona')
    expect(persona?.config).toHaveProperty('prefix')
    expect(persona?.config).not.toHaveProperty('text')
    // DSH registers only provider/model as prompt variables; `{{cwd}}` is not one
    // of them and fails prompt assembly before any model request.
    expect(String(persona?.config?.prefix)).toContain('运行时上下文')
    expect(String(persona?.config?.prefix)).not.toContain('{{cwd}}')
  })

  it('directs the agent through design authoring and review before delivery', () => {
    const persona = (preset!.config?.plugins as Row[]).find(row => row.id === 'persona')
    const prefix = String(persona?.config?.prefix)
    expect(prefix).toMatch(/ppt_outline.*html_create.*ppt_create\(html_path\).*审看最终 PPTX/su)
    expect(prefix).toContain('html_create(draft_path=...)')
    expect(prefix).toContain('交付前默认审稿')
    expect(prefix).toContain('finalize_visual_review=true')
    expect(prefix).not.toContain('快车道')
  })

  it('leaves the preset registry to the shipped bundles so Web keeps its default', () => {
    // DSH 0.4's base row owns the registry and the Web/headless bundles enable
    // it; a second insertion would duplicate the service, and patching the row
    // would overwrite Web's `standard` default with this package's choice.
    expect(rows.some(row => row.name === '@deepseek-ai/dsh-agent-preset-registry')).toBe(false)
    expect(rows.some(row => row.id === 'agent-preset-registry')).toBe(false)
    const source = readFileSync(new URL('../../cordis.patch.yml', import.meta.url), 'utf8')
    expect(source).not.toMatch(/- id: headless-runner\s+disabled: true/u)
    expect(source).not.toContain('headlessStartup')
  })

  it('mounts the headless-only PPT rows without putting the preset on the registry', () => {
    for (const row of [headlessPersona, headlessAskUser, headlessBridge]) {
      expect(row).toBeDefined()
      // Only the headless profile mounts these rows; Web keeps its preset plane.
      expect(String(row!.disabled)).toContain("process.argv.includes('--profile=headless')")
    }
    // The preset's tool row is mounted per Agent by the bridge, not on the host.
    expect(rows.some(row => row.id === 'ppt-headless-tools')).toBe(false)
    expect(headlessPersona!.name).toBe('@deepseek-ai/dsh-persona')
    expect(() => PersonaConfig(headlessPersona!.config as never)).not.toThrow()
    const persona = (preset!.config?.plugins as Row[]).find(row => row.id === 'persona')
    expect(headlessPersona!.config?.prefix).toBe(persona?.config?.prefix)
    expect(headlessAskUser!.name).toBe('@deepseek-ai/dsh-tool-ask-user')
    expect(() => ToolAskUserConfig(headlessAskUser!.config)).not.toThrow()
    expect(headlessBridge!.name).toBe('@mifeixiong/dsh-ppt/headless')
    expect(() => HeadlessConfig(headlessBridge!.config)).not.toThrow()
    expect(headlessBridge!.config?.presetId).toBe('ppt')
  })

  it('mirrors the preset row configuration on the headless host plane', () => {
    const plugins = preset!.config?.plugins as Row[]
    for (const id of ['tool-todo', 'tool-web']) {
      const presetRow = plugins.find(row => row.id === id)
      const hostRow = rows.find(row => row.id === id)
      expect(presetRow?.config).toBeDefined()
      expect(hostRow?.config).toEqual(presetRow?.config)
    }
    // The base host plane already supplies these rows with the preset's shape.
    for (const id of ['tool-bash', 'tool-pwsh', 'tool-fs', 'tool-registry-native']) {
      expect(rows.find(row => row.id === id)).toBeUndefined()
    }
  })

  it('accepts the host plugin config and defaults nativeRenderApproval to ask', () => {
    const hostRow = rows.find(row => row.name === '@mifeixiong/dsh-ppt')
    expect(hostRow).toBeDefined()
    expect(() => PptHostConfig(hostRow!.config ?? {})).not.toThrow()
    expect(PptHostConfig(hostRow!.config ?? {})).toMatchObject({ nativeRenderApproval: 'ask' })
    expect(PptHostConfig({ nativeRenderApproval: 'allow' }).nativeRenderApproval).toBe('allow')
    expect(() => PptHostConfig({ nativeRenderApproval: 'sometimes' as never })).toThrow()
  })

  it('enables the headless rows for the dsh headless shorthand and any profile carrying the headless bundle', () => {
    const evaluateDisabled = (row: Row, profileContext: unknown, argv: string[]): boolean => {
      const evaluate = new Function('ctx', 'process', `return (${String(row.disabled)})`) as (ctx: unknown, proc: unknown) => boolean
      return evaluate({ get: (name: string) => name === 'profileContext' ? profileContext : undefined }, { argv })
    }
    const headlessRows = rows.filter(row => ['ppt-headless-persona', 'ppt-headless-ask-user', 'ppt-headless-bridge'].includes(String(row.id)))
    expect(headlessRows).toHaveLength(3)
    const web = { name: 'web', startedBundles: ['@deepseek-ai/dsh-base', '@deepseek-ai/dsh-web-app'] }
    const headless = { name: 'headless', startedBundles: ['@deepseek-ai/dsh-base', '@deepseek-ai/dsh-headless'] }
    const custom = { name: 'my-headless', startedBundles: ['@deepseek-ai/dsh-base', '@deepseek-ai/dsh-headless'] }
    for (const row of headlessRows) {
      expect(evaluateDisabled(row, web, ['node', 'dsh', 'web']), String(row.id)).toBe(true)
      // profileContext is authoritative: a web launch whose argv happens to start
      // with the word "headless" stays disabled.
      expect(evaluateDisabled(row, web, ['node', 'dsh', 'headless']), String(row.id)).toBe(true)
      expect(evaluateDisabled(row, headless, ['node', 'dsh', 'headless', 'task']), String(row.id)).toBe(false)
      expect(evaluateDisabled(row, headless, ['node', 'dsh', '--profile', 'headless', 'task']), String(row.id)).toBe(false)
      // A custom profile that composes the headless bundle gets the same rows.
      expect(evaluateDisabled(row, custom, ['node', 'dsh', 'my-headless']), String(row.id)).toBe(false)
      // Programmatic boots without a profileContext fall back to argv, including
      // the launcher's `dsh headless` shorthand (`argv[2]`).
      expect(evaluateDisabled(row, undefined, ['node', 'dsh', 'headless', 'task']), String(row.id)).toBe(false)
      expect(evaluateDisabled(row, undefined, ['node', 'dsh', '--profile', 'headless', 'task']), String(row.id)).toBe(false)
      expect(evaluateDisabled(row, undefined, ['node', 'dsh', '--profile=headless']), String(row.id)).toBe(false)
      expect(evaluateDisabled(row, undefined, ['node', 'dsh', 'web', 'headless']), String(row.id)).toBe(true)
    }
  })

  it('only patches the todo and web configs outside its inserts, leaving the Web host plane unchanged', () => {
    // Row patches apply on every profile, so they must not disable or reshape
    // base rows Web relies on. The bridge's Agent-scoped ppt-tools hides
    // foreign tools per Agent; the headless host plane is never trimmed.
    const patched = (loadPatch() as Row[]).filter(entry => !Array.isArray(entry.insert))
    expect(patched.map(row => row.id).sort()).toEqual(['tool-todo', 'tool-web'])
    for (const row of patched) expect(row.disabled).toBeUndefined()
    for (const id of ['tool-jobs', 'tool-fs-search', 'agent-instructions', 'tool-skill', 'tool-goal', 'tool-subagent-control', 'tool-subagent', 'tool-subagent-fork', 'tool-agent-team', 'headless-runner', 'agent-preset-registry']) {
      expect(rows.find(row => row.id === id), id).toBeUndefined()
    }
  })
})
