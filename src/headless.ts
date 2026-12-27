/**
 * Headless compatibility bridge for the DSH 0.4 one-shot runner.
 *
 * DSH 0.4's stock `headless-runner` owns the one-shot contract: stdin tasks,
 * `--json`, `--session-id`, permission and approval options, `--add-dir` grants,
 * output, and exit codes. It creates its Agent with no agent preset, and it
 * refuses to adopt a Session that records one, so the PPT preset cannot be
 * mounted through the preset registry here without losing `--session-id`.
 * Instead, `cordis.patch.yml` puts the preset's persona and ask-user rows on
 * the headless host plane, and this bridge mounts the preset's `ppt-tools` row
 * in each top-level Agent's own scope before the stock runner submits the
 * task. The Agent scope is what `tools.restrict()` and the tool-surface audit
 * need, and the Session records no `agent-preset/selected`, so a later
 * `--session-id` run can adopt it. This plugin never reads stdin, writes
 * output, or exits the process itself.
 */
import type { Context } from '@deepseek-ai/cordis'
import type { Agent } from '@deepseek-ai/dsh-agent'
import type {} from '@deepseek-ai/dsh-agent-preset-registry'
import type {} from '@deepseek-ai/dsh-tools'
import z from 'schemastery'
import { PptError } from './errors.ts'
import { PPT_CORE_TOOL_NAMES, PPT_MODE_TOOL_NAMES } from './schemas.ts'
import { visibleToolNames } from './tool-surface.ts'
import * as pptTools from './tools.ts'

export const name = 'ppt-headless-bridge'
export const inject = ['agentPresets', 'tools']

export interface Config {
  presetId: string
}

export const Config = z.object({
  presetId: z.string().pattern(/^[a-z0-9][a-z0-9-]*$/).default('ppt'),
})

/**
 * The PTC presentation transport. The tool registry synthesizes it into every
 * mode-aware view, it is reserved against registration, and it is the host's
 * presentation rather than a tool another plugin registered.
 */
const RESERVED_PTC_TRANSPORT = 'run_code'

/**
 * `tool-web` shows `web_search` per Agent only while that Agent's model route
 * can authenticate a search provider. The Web preset has the same property, so
 * its absence at mount time is not a composition defect; the tool-web row
 * itself is still checked by the preset and by the remaining core names.
 */
const ROUTE_GATED_TOOL_NAMES = new Set(['web_search'])

/**
 * Compose one top-level Agent with the PPT tool surface and verify it.
 * @param ctx - bridge context carrying the preset registry and tool service.
 * @param config - preset identity whose composition this bridge reproduces.
 * @param agent - Agent the stock runner created for this one-shot run.
 */
async function compose(ctx: Context, config: Config, agent: Agent): Promise<void> {
  // A child agent inherits its parent's composition; only the one-shot
  // runner's top-level Agent runs the task.
  if (agent.session.header.origin === 'subagent') return
  // The preset definition stays part of the roster in headless too (the
  // headless bundle enables the registry), so a missing definition is a
  // profile defect worth naming before the run starts.
  await ctx.agentPresets.resolve(config.presetId)
  // Mount the preset's tool row in this Agent's scope. `tools.restrict()` and
  // the surface audit both require a scoped context, and the preset's scope
  // behaviour (shadow inherited tools, deny foreign ones) is then reproduced
  // per Agent without writing `agent-preset/selected` to the Session.
  await agent.ctx.plugin(pptTools).await()
  const visible = visibleToolNames(ctx, agent).sort()
  if (visible.length === 0) {
    throw new PptError('PPT_CAPABILITY_UNAVAILABLE', 'PPT headless tool surface unavailable: the host exposes no readable tool registry')
  }
  const allowed = new Set<string>(PPT_MODE_TOOL_NAMES)
  const unexpected = visible.filter(toolName => !allowed.has(toolName) && toolName !== RESERVED_PTC_TRANSPORT)
  const missing = PPT_CORE_TOOL_NAMES.filter(toolName => !visible.includes(toolName) && !ROUTE_GATED_TOOL_NAMES.has(toolName))
  if (unexpected.length > 0 || missing.length > 0) {
    throw new PptError(
      'PPT_CAPABILITY_UNAVAILABLE',
      `PPT headless tool surface mismatch; unexpected: ${unexpected.join(', ') || 'none'}; missing: ${missing.join(', ') || 'none'}`,
    )
  }
}

export function apply(ctx: Context, config: Config): void {
  ctx.on('agent/created', async ({ agent }) => {
    await compose(ctx, config, agent)
  })
}
