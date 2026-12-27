/*!
 * DSH PPT — host-plane entry for the PPT design plugin.
 *
 * Project home : https://github.com/mifeixiong/dsh-ppt
 *
 * DSH PPT is an independent project. It originated from yejiming/dsh-ppt (MIT);
 * that attribution is kept in LICENSE and the READMEs. Keep this header in step
 * with package.json (repository / homepage / bugs / dsh.install) and
 * dsh-plugin.json (id / source.repository).
 */
import type { Context } from '@deepseek-ai/cordis'
import type {} from '@deepseek-ai/dsh-agent-preset-registry'
import type {} from '@deepseek-ai/dsh-sandbox'
import type {} from '@deepseek-ai/dsh-subprocess'
import z from 'schemastery'
import { PptError, PPT_ERROR_CODES, type PptErrorCode } from './errors.ts'
import { isSupportedPlatform } from './platform.ts'
import { createPptRuntime, type NativeRenderApproval, type PptRuntime, type PptRuntimeOptions } from './runtime.ts'
import { PPT_CORE_TOOL_NAMES, PPT_MODE_TOOL_NAMES, PPT_OFFICE_TOOL_NAMES, PPT_TOOL_NAMES, type PptToolName } from './schemas.ts'

declare module '@deepseek-ai/cordis' {
  interface Context {
    pptRuntime: PptRuntime
  }
}

export {
  createPptRuntime, PptError, PPT_ERROR_CODES,
  PPT_CORE_TOOL_NAMES, PPT_MODE_TOOL_NAMES, PPT_OFFICE_TOOL_NAMES, PPT_TOOL_NAMES,
}
export type { NativeRenderApproval, PptErrorCode, PptRuntime, PptRuntimeOptions, PptToolName }

export const name = 'dsh-ppt'
export const inject = ['sandbox', 'subprocess']

export interface Config {
  presetId: string
  pythonExecutable: string
  browserExecutable: string
  fontDirs: string[]
  outputRoot: string
  nativeRenderApproval: NativeRenderApproval
}

export const Config = z.object({
  presetId: z.string().pattern(/^[a-z0-9][a-z0-9-]*$/).default('ppt'),
  pythonExecutable: z.string().default(process.platform === 'win32' ? 'python' : 'python3'),
  browserExecutable: z.string().default(''),
  fontDirs: z.array(z.string()).default([]),
  outputRoot: z.string().default('ppt-output'),
  nativeRenderApproval: z.union([z.const('ask'), z.const('allow')]).default('ask'),
})

export function assertSupportedPlatform(platform: NodeJS.Platform = process.platform): void {
  if (!isSupportedPlatform(platform)) {
    throw new PptError('PPT_PLATFORM_UNSUPPORTED', `PPT mode supports macOS, Linux, and Windows; unsupported platform: ${platform}`)
  }
}

/**
 * Provide the host-plane PPT runtime. The model-facing PPT preset is declared by
 * this package's `cordis.patch.yml`, because the DSH agent-preset registry
 * composes presets from ordinary plugin rows and no longer scans
 * `<dshHome>/.agent-presets`.
 */
export async function apply(ctx: Context, config: Config): Promise<void> {
  assertSupportedPlatform()
  const runtime = createPptRuntime({
    context: ctx,
    pythonExecutable: config.pythonExecutable,
    browserExecutable: config.browserExecutable || undefined,
    fontDirs: config.fontDirs,
    outputRoot: config.outputRoot,
    nativeRenderApproval: config.nativeRenderApproval,
  })
  ctx.provide('pptRuntime', runtime)
  ctx.effect(() => () => runtime.dispose(), 'dsh-ppt: dispose runtime resources')
}
