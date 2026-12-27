import type { Context } from '@deepseek-ai/cordis'
import type { Agent } from '@deepseek-ai/dsh-agent'
import { diagnosePptRuntime, type PptDiagnosticReport } from './diagnostics.ts'
import { SessionResourceRegistry } from './session-resources.ts'
import { BrowserRuntime } from './browser.ts'
import { PythonRuntime } from './python.ts'
import { ImageSearchRuntime } from './image-search.ts'
import { QualityRuntime } from './quality.ts'
import { PptImageRuntime } from './ppt-image.ts'

/** Whether ppt_image asks the host before launching a native renderer. */
export type NativeRenderApproval = 'ask' | 'allow'

export interface PptRuntimeOptions {
  context?: Context
  workspaceRoot?: string
  outputRoot?: string
  pythonExecutable?: string
  browserExecutable?: string
  fontDirs?: readonly string[]
  /** Host approval policy for native Keynote/PowerPoint automation; defaults to 'ask'. */
  nativeRenderApproval?: NativeRenderApproval
}

/**
 * The inherited office document lane, as seen by the preset's surface audit.
 * `available` is false when the host mounted no office bundle at all, which is
 * a supported composition (headless), not a defect.
 */
export interface ToolSurfaceOfficeStatus {
  readonly available: boolean
  readonly visible: readonly string[]
  readonly missing: readonly string[]
}

export interface ToolSurfaceStatus {
  visible: readonly string[]
  missing: readonly string[]
  unexpected: readonly string[]
  office?: ToolSurfaceOfficeStatus
}

export interface PptRuntime {
  readonly options: Readonly<PptRuntimeOptions>
  readonly toolSurface?: ToolSurfaceStatus
  readonly resources: SessionResourceRegistry
  readonly browser: BrowserRuntime
  readonly python: PythonRuntime
  readonly imageSearch: ImageSearchRuntime
  readonly pptImage: PptImageRuntime
  readonly quality: QualityRuntime
  recordToolSurface(status: ToolSurfaceStatus): void
  canReviewImages(agent?: Agent): Promise<boolean>
  diagnose(agent?: Agent): Promise<PptDiagnosticReport>
  dispose(): Promise<void>
}

class DefaultPptRuntime implements PptRuntime {
  readonly options: Readonly<PptRuntimeOptions>
  toolSurface?: ToolSurfaceStatus
  private disposed = false
  readonly resources = new SessionResourceRegistry()
  readonly browser: BrowserRuntime
  readonly python: PythonRuntime
  readonly imageSearch = new ImageSearchRuntime()
  readonly pptImage: PptImageRuntime
  readonly quality: QualityRuntime

  constructor(options: PptRuntimeOptions) {
    this.options = Object.freeze({
      ...options,
      nativeRenderApproval: options.nativeRenderApproval ?? 'ask',
      fontDirs: Object.freeze([...(options.fontDirs ?? [])]),
    })
    this.browser = new BrowserRuntime(this.resources, options.browserExecutable, options.outputRoot)
    this.python = new PythonRuntime(options.context?.get('subprocess'), options.context?.get('sandbox'), this.resources, options.pythonExecutable)
    this.pptImage = new PptImageRuntime(options.context?.get('subprocess'), options.context?.get('sandbox'), this.resources, {}, options.fontDirs)
    this.quality = new QualityRuntime(options.context?.get('subprocess'), options.context?.get('sandbox'), this.resources, {}, options.fontDirs, this.pptImage)
  }

  recordToolSurface(status: ToolSurfaceStatus): void {
    // Tool registrations can emit a final change event while Cordis is
    // unwinding sibling fibers. A previously queued audit is stale once the
    // runtime starts disposing, so ignore it instead of turning Ctrl-C into an
    // unhandled shutdown error.
    if (this.disposed) return
    this.toolSurface = Object.freeze({
      visible: Object.freeze([...status.visible]),
      missing: Object.freeze([...status.missing]),
      unexpected: Object.freeze([...status.unexpected]),
      ...(status.office === undefined
        ? {}
        : {
          office: Object.freeze({
            available: status.office.available,
            visible: Object.freeze([...status.office.visible]),
            missing: Object.freeze([...status.office.missing]),
          }),
        }),
    })
  }

  async canReviewImages(agent?: Agent): Promise<boolean> {
    const context = this.options.context
    if (context?.get('attachments') === undefined || agent?.options.provider === undefined || agent.options.model === undefined) return false
    const llm = context.get('llm')
    if (llm === undefined) return false
    try {
      const info = await llm.resolveModelInfo(agent.options.provider, agent.options.model)
      return info.inputModalities?.includes('image') ?? false
    } catch {
      return false
    }
  }

  diagnose(agent?: Agent): Promise<PptDiagnosticReport> {
    return diagnosePptRuntime(this, agent)
  }

  async dispose(): Promise<void> {
    if (this.disposed) return
    this.disposed = true
    // Both services clean up independently; allSettled guarantees a failure in one
    // (for example a browser that will not close) never skips the other.
    const settlements = await Promise.allSettled([this.browser.dispose(), this.resources.dispose()])
    const errors = settlements.filter(result => result.status === 'rejected').map(result => result.reason)
    if (errors.length > 0) {
      // Roll back so a caller can retry disposing the services that failed.
      this.disposed = false
      throw new AggregateError(errors, `failed to dispose ${errors.length} PPT runtime services`)
    }
  }
}

export function createPptRuntime(options: PptRuntimeOptions = {}): PptRuntime {
  return new DefaultPptRuntime(options)
}
