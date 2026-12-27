import { readFileSync } from 'node:fs'
import { Context } from '@deepseek-ai/cordis'
import { createScope, scopeTarget } from '@deepseek-ai/dsh-scope'
import ToolsService, { type ToolDefinition } from '@deepseek-ai/dsh-tools'
import { NativeToolRegistry } from '@deepseek-ai/dsh-tool-registry-native'
import yaml from 'js-yaml'
import { describe, expect, it } from 'vitest'
import { apply, Config, inject, name } from '../../src/headless.ts'
import { PPT_CORE_TOOL_NAMES, PPT_MODE_TOOL_NAMES, PPT_NATIVE_TOOL_NAMES, PPT_OFFICE_TOOL_NAMES } from '../../src/schemas.ts'

interface AgentFixture {
  session: { header: { origin?: string } }
  ctx: {
    plugin: (plugin: unknown) => { await: () => Promise<void> }
  }
}

interface BridgeListener {
  (payload: { agent: AgentFixture }): unknown
}

function bridgeContext(options: { visible: string[]; resolveThrows?: unknown }) {
  let listener: BridgeListener | undefined
  const resolved: string[] = []
  const context = {
    on(event: string, callback: BridgeListener) {
      if (event === 'agent/created') listener = callback
      return () => { listener = undefined }
    },
    agentPresets: {
      async resolve(id: string) {
        resolved.push(id)
        if (options.resolveThrows !== undefined) throw options.resolveThrows
        return { id }
      },
    },
    tools: {
      getAll: (scope?: unknown) => {
        // The bridge must read the Agent's own scoped view, not the host view.
        expect(scope).toBeDefined()
        return options.visible.map(toolName => ({ name: toolName }))
      },
    },
  }
  return {
    context,
    resolved,
    trigger: (agent: AgentFixture) => Promise.resolve(listener!({ agent })),
  }
}

function agentWith(visible: string[], origin?: string, mounted: unknown[] = []): AgentFixture {
  return {
    session: { header: origin === undefined ? {} : { origin } },
    ctx: {
      plugin: (plugin: unknown) => {
        mounted.push(plugin)
        return { await: async () => undefined }
      },
    },
  }
}

describe('PPT headless bridge', () => {
  it('declares the preset identity it reproduces', () => {
    expect(name).toBe('ppt-headless-bridge')
    expect(inject).toEqual(['agentPresets', 'tools'])
    expect(Config({})).toEqual({ presetId: 'ppt' })
    expect(Config({ presetId: 'ppt' })).toEqual({ presetId: 'ppt' })
    expect(() => Config({ presetId: 'Not A Preset' })).toThrow()
  })

  it('mounts the preset tool row in the Agent scope and accepts the PPT surface', async () => {
    const mounted: unknown[] = []
    const fixture = bridgeContext({ visible: [...PPT_MODE_TOOL_NAMES] })
    apply(fixture.context as never, { presetId: 'ppt' })
    await expect(fixture.trigger(agentWith([...PPT_MODE_TOOL_NAMES], undefined, mounted))).resolves.toBeUndefined()
    expect(fixture.resolved).toEqual(['ppt'])
    expect(mounted).toHaveLength(1)
    expect(mounted[0]).toMatchObject({ name: 'dsh-ppt-tools', inject: ['tools', 'pptRuntime'] })
  })

  it('tolerates the route-gated web_search being absent at mount time', async () => {
    // tool-web shows web_search only while the Agent's model route can
    // authenticate a search provider; the Web preset has the same property.
    const visible = PPT_MODE_TOOL_NAMES.filter(toolName => toolName !== 'web_search')
    const fixture = bridgeContext({ visible })
    apply(fixture.context as never, { presetId: 'ppt' })
    await expect(fixture.trigger(agentWith(visible))).resolves.toBeUndefined()
  })

  it('ignores the reserved PTC transport, which is the host presentation', async () => {
    const visible = [...PPT_MODE_TOOL_NAMES, 'run_code']
    const fixture = bridgeContext({ visible })
    apply(fixture.context as never, { presetId: 'ppt' })
    await expect(fixture.trigger(agentWith(visible))).resolves.toBeUndefined()
  })

  it('leaves subagent Agents to the composition they inherit', async () => {
    const mounted: unknown[] = []
    const fixture = bridgeContext({ visible: ['glob'] })
    apply(fixture.context as never, { presetId: 'ppt' })
    await expect(fixture.trigger(agentWith(['glob'], 'subagent', mounted))).resolves.toBeUndefined()
    expect(fixture.resolved).toEqual([])
    expect(mounted).toEqual([])
  })

  it('fails loud when a required PPT tool is missing from the Agent surface', async () => {
    const visible = PPT_MODE_TOOL_NAMES.filter(toolName => toolName !== 'ppt_outline')
    const fixture = bridgeContext({ visible })
    apply(fixture.context as never, { presetId: 'ppt' })
    await expect(fixture.trigger(agentWith(visible))).rejects.toMatchObject({
      code: 'PPT_CAPABILITY_UNAVAILABLE',
      message: expect.stringContaining('missing: ppt_outline'),
    })
  })

  it('fails loud when a foreign tool is still visible in the Agent surface', async () => {
    const visible = [...PPT_MODE_TOOL_NAMES, 'glob']
    const fixture = bridgeContext({ visible })
    apply(fixture.context as never, { presetId: 'ppt' })
    await expect(fixture.trigger(agentWith(visible))).rejects.toMatchObject({
      code: 'PPT_CAPABILITY_UNAVAILABLE',
      message: expect.stringContaining('unexpected: glob'),
    })
  })

  it('fails loud when the host exposes no readable tool registry', async () => {
    const fixture = bridgeContext({ visible: [] })
    apply(fixture.context as never, { presetId: 'ppt' })
    await expect(fixture.trigger(agentWith([]))).rejects.toMatchObject({
      code: 'PPT_CAPABILITY_UNAVAILABLE',
      message: expect.stringContaining('tool surface unavailable'),
    })
  })

  it('surfaces a broken preset definition before the run starts', async () => {
    const mounted: unknown[] = []
    const fixture = bridgeContext({ visible: [...PPT_MODE_TOOL_NAMES], resolveThrows: new Error('agent preset ppt: broken') })
    apply(fixture.context as never, { presetId: 'ppt' })
    await expect(fixture.trigger(agentWith([...PPT_MODE_TOOL_NAMES], undefined, mounted))).rejects.toThrow('agent preset ppt: broken')
    expect(mounted).toEqual([])
  })

  it('keeps apply_patch in the required native core', () => {
    expect(PPT_CORE_TOOL_NAMES).toContain('apply_patch')
    expect(PPT_CORE_TOOL_NAMES).toContain('ask_user_question')
  })

  it('mounts the real PPT tool row into the Agent scope and hides inherited foreign tools', async () => {
    const ctx = new Context()
    ctx.provide('systemPrompt', {
      tools() { return () => undefined },
      section() { return () => undefined },
    } as never)
    await ctx.plugin(ToolsService).await()
    ctx.tools.setRoot(new NativeToolRegistry())
    let recorded: { visible: string[]; missing: string[]; unexpected: string[] } | undefined
    ctx.provide('pptRuntime', { recordToolSurface(value: typeof recorded) { recorded = value } } as never)
    ctx.provide('agentPresets', { async resolve(id: string) { return { id } } } as never)

    const fixture = (toolName: string): ToolDefinition => ({
      name: toolName,
      description: `fixture ${toolName}`,
      parameters: { type: 'object', properties: {} },
      output: { schema: { type: 'string' }, render: (_args, value) => [{ type: 'text', text: value as string }] },
      execute: () => Promise.resolve(toolName),
    })
    for (const toolName of [...PPT_NATIVE_TOOL_NAMES, 'glob']) ctx.tools.register(fixture(toolName))

    const agent = { session: { header: {} } } as { session: { header: { origin?: string } }; ctx: Context }
    const scope = createScope(ctx, agent)
    agent.ctx = scope.ctx
    try {
      apply(ctx, { presetId: 'ppt' })
      await (ctx as unknown as { serial: (...args: unknown[]) => Promise<unknown> })
        .serial(scopeTarget(agent, agent), 'agent/created', { agent, source: 'startup' })
      const visible = ctx.tools.getAll(agent).map(tool => tool.name).sort()
      // No office bundle is mounted here, so the core surface is the whole view.
      expect(visible).toEqual(PPT_CORE_TOOL_NAMES)
      expect(recorded).toEqual({ visible: PPT_CORE_TOOL_NAMES, missing: [], unexpected: [], office: { available: false, visible: [], missing: [...PPT_OFFICE_TOOL_NAMES] } })
      // The host plane keeps its own tools; only this Agent's scope is restricted.
      expect(ctx.tools.getAll().map(tool => tool.name)).toContain('glob')
      // The Session records no agent preset, so --session-id can adopt it later.
      expect(Object.getOwnPropertyNames(agent.session)).toEqual(['header'])
    } finally {
      await scope.dispose()
    }
  })
})

interface PatchRow {
  id?: string
  name?: string
  disabled?: unknown
  inject?: unknown
  config?: Record<string, unknown>
  insert?: PatchRow[]
}

function loadPatch(): PatchRow[] {
  const source = readFileSync(new URL('../../cordis.patch.yml', import.meta.url), 'utf8')
  const schema = yaml.DEFAULT_SCHEMA.extend([
    new yaml.Type('tag:yaml.org,2002:js', { kind: 'scalar', construct: (data: string) => data }),
  ])
  return yaml.load(source, { schema }) as PatchRow[]
}

function allRows(entries: PatchRow[]): PatchRow[] {
  const rows: PatchRow[] = []
  for (const entry of entries) {
    if (Array.isArray(entry.insert)) rows.push(...allRows(entry.insert))
    else rows.push(entry)
  }
  return rows
}

describe('DSH 0.4 headless compatibility contract', () => {
  const entries = loadPatch()
  const rows = allRows(entries)
  const source = readFileSync(new URL('../../cordis.patch.yml', import.meta.url), 'utf8')

  it('keeps the stock headless runner enabled so its CLI and exit contract survives', () => {
    // stdin, --json, --session-id, --permission-mode, --approval-policy and
    // --add-dir all belong to the stock runner; this patch must not replace it,
    // disable it, or reach into its headless-only startup service.
    expect(rows.some(row => row.id === 'headless-runner')).toBe(false)
    expect(source).not.toMatch(/- id: headless-runner\s+disabled: true/u)
    expect(source).not.toContain('headlessStartup')
    expect(rows.some(row => row.name === '@mifeixiong/dsh-ppt/headless')).toBe(true)
  })

  it('does not insert or patch the agent preset registry that the bundles own', () => {
    // Duplicating the registry row conflicts with the service the base and
    // headless bundles already compose; patching its config would replace
    // Web's `standard` default with the headless choice.
    expect(rows.some(row => row.name === '@deepseek-ai/dsh-agent-preset-registry')).toBe(false)
    expect(rows.some(row => row.id === 'agent-preset-registry')).toBe(false)
    expect(source).not.toContain('default: ppt')
  })

  it('mounts the PPT persona, ask_user_question and bridge only in headless', () => {
    const preset = rows.find(row => row.id === 'preset-ppt')
    const plugins = preset?.config?.plugins as PatchRow[]
    const presetPersona = plugins.find(row => row.id === 'persona')
    for (const id of ['ppt-headless-persona', 'ppt-headless-ask-user', 'ppt-headless-bridge']) {
      const row = rows.find(entry => entry.id === id)
      expect(row, id).toBeDefined()
      // Headless-only rows are disabled everywhere else (the expression is negated).
      expect(String(row?.disabled).trimStart().startsWith('!('), id).toBe(true)
      expect(String(row?.disabled), id).toContain("process.argv.includes('--profile=headless')")
    }
    // The tool row is mounted per Agent by the bridge, not on the host plane.
    expect(rows.some(row => row.id === 'ppt-headless-tools')).toBe(false)
    const persona = rows.find(row => row.id === 'ppt-headless-persona')
    expect(persona?.config?.prefix).toBe(presetPersona?.config?.prefix)
    const bridge = rows.find(row => row.id === 'ppt-headless-bridge')
    expect(bridge?.config?.presetId).toBe('ppt')
    expect(bridge?.inject).toBeUndefined()
  })

  it('only restates the preset todo and web configs on base rows, leaving Web untouched', () => {
    const patched = entries.filter(entry => !Array.isArray(entry.insert))
    expect(patched.map(row => row.id).sort()).toEqual(['tool-todo', 'tool-web'])
    for (const row of patched) expect(row.disabled).toBeUndefined()
    // No base tool row is disabled or otherwise patched for headless: the
    // Agent-scoped PPT tool row denies foreign tools per Agent instead.
    for (const id of ['tool-jobs', 'tool-fs-search', 'agent-instructions', 'tool-skill', 'tool-goal', 'tool-subagent-control', 'tool-subagent', 'tool-subagent-fork', 'tool-agent-team', 'tool-bash', 'tool-pwsh', 'tool-fs', 'tool-registry-native']) {
      expect(rows.find(row => row.id === id), id).toBeUndefined()
    }
    const preset = rows.find(row => row.id === 'preset-ppt')
    const plugins = preset?.config?.plugins as PatchRow[]
    for (const id of ['tool-todo', 'tool-web']) {
      const presetRow = plugins.find(row => row.id === id)
      const hostRow = rows.find(row => row.id === id)
      expect(presetRow?.config, id).toBeDefined()
      expect(hostRow?.config, id).toEqual(presetRow?.config)
    }
  })
})
