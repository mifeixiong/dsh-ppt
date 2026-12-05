import { PPT_NATIVE_TOOL_NAMES } from '../../src/schemas.ts'

interface ToolSurfaceRecord { visible: string[]; missing: string[]; unexpected: string[] }

export function toolContext(native = [...PPT_NATIVE_TOOL_NAMES, 'glob'], options: { scoped?: boolean; logger?: boolean } = {}) {
  const { scoped = true, logger = true } = options
  const definitions = new Map(native.map(name => [name, { name }]))
  const denied = new Set<string>()
  const scopeSymbol = Symbol('dsh.scope')
  const scopeKey = { id: 'ppt-contract-scope' }
  let recorded: unknown
  let recordCount = 0
  const warnings: string[] = []
  const errors: string[] = []
  let preExecute: ((exec: { name: string; arguments: unknown }, next: () => Promise<{ kind: 'allow' }>) => Promise<{ kind: string; reason?: string }>) | undefined
  let toolChange: (() => void) | undefined
  const effectDisposers: Array<() => void> = []
  const context = {
    ...(scoped ? { [scopeSymbol]: scopeKey } : {}),
    ...(logger ? { logger: { warn: (text: string) => warnings.push(text), error: (text: string) => errors.push(text) } } : {}),
    effect(factory: () => Generator<() => void>) {
      const effect = factory()
      const yielded = effect.next()
      if (!yielded.done) effectDisposers.push(yielded.value)
      return () => yielded.done ? undefined : yielded.value()
    },
    on(event: string, listener: unknown) {
      if (event === 'tools/pre-execute') preExecute = listener as typeof preExecute
      if (event === 'tools/change') toolChange = listener as () => void
      return () => {
        if (event === 'tools/change') toolChange = undefined
      }
    },
    tools: {
      register(definition: { name: string }) {
        definitions.set(definition.name, definition)
        return () => definitions.delete(definition.name)
      },
      restrict(filter: { deny?: string[] }) {
        for (const name of filter.deny ?? []) denied.add(name)
        return () => { for (const name of filter.deny ?? []) denied.delete(name) }
      },
      schemas() {
        return [...definitions.values()].filter(definition => !denied.has(definition.name))
      },
    },
    pptRuntime: {
      recordToolSurface(value: unknown) { recorded = value; recordCount += 1 },
    },
  }
  return {
    context, getRecorded: () => recorded as ToolSurfaceRecord | undefined, getRecordCount: () => recordCount,
    getWarnings: () => [...warnings], getErrors: () => [...errors], getDenied: () => [...denied].sort(),
    getDefinitions: () => definitions, getPreExecute: () => preExecute,
    // Another plugin mounted after this preset registering its own tool.
    addExternalTool: (name: string) => { definitions.set(name, { name }) },
    triggerToolChange: () => toolChange?.(),
    disposeEffects: () => { for (const dispose of effectDisposers.reverse()) dispose() },
  }
}

/** Let every queued microtask (dsh-ppt's deferred audit) and their follow-ups run. */
export async function settleMicrotasks(rounds = 4): Promise<void> {
  for (let round = 0; round < rounds; round += 1) await Promise.resolve()
}
