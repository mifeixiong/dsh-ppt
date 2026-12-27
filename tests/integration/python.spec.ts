import { chmod, mkdir, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { Context } from '@deepseek-ai/cordis'
import type { SandboxProvider } from '@deepseek-ai/dsh-sandbox'
import { LocalSandboxProvider } from '@deepseek-ai/dsh-sandbox-local'
import type { SubprocessRuntime } from '@deepseek-ai/dsh-subprocess'
import { LocalSubprocessRuntime } from '@deepseek-ai/dsh-subprocess-local'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { PythonRuntime } from '../../src/python.ts'
import { SessionResourceRegistry } from '../../src/session-resources.ts'
import { createTestWorkspace, type TestWorkspace } from '../helpers/workspace.ts'

interface SpawnCall { argv: readonly string[]; stdin?: string }

/**
 * A fake subprocess/sandbox pair that reports full enforcement, so the runtime's
 * bookkeeping can be exercised on every platform (the real local sandbox is only
 * fully enforcing on Linux/macOS).
 */
function createFakeServices(options: {
  preflightExit?: () => number
  execute?: (argv: readonly string[], stdin: string | undefined) => Promise<number> | number
} = {}) {
  const calls: SpawnCall[] = []
  const subprocess = {
    resolveExecutable: async (command: string) => `fake:${command}`,
    spawn: (spec: { argv: readonly string[]; stdio?: { stdin?: 'ignore' | { data: string } } }) => {
      const argv = [...spec.argv]
      const stdin = typeof spec.stdio?.stdin === 'object' ? spec.stdio.stdin.data : undefined
      calls.push({ argv, ...(stdin === undefined ? {} : { stdin }) })
      const done = (async () => {
        let exitCode = 0
        if (argv.includes('-c')) exitCode = options.preflightExit?.() ?? 0
        else if (options.execute !== undefined) exitCode = await options.execute(argv, stdin)
        return { exitCode, signal: null }
      })()
      const collected = {
        stdout: { readFrom: () => ({ text: '', lossy: false }) },
        stderr: { readFrom: () => ({ text: '', lossy: false }) },
      }
      return { done, collected, argv }
    },
  } as unknown as SubprocessRuntime
  const sandbox = {
    confine: async (argv: readonly string[]) => ({ argv: [...argv], enforcement: 'full' as const }),
  } as unknown as SandboxProvider
  return { subprocess, sandbox, calls }
}

describe('Python runtime through DSH subprocess and sandbox', () => {
  let workspace: TestWorkspace
  let resources: SessionResourceRegistry
  let subprocess: LocalSubprocessRuntime
  let sandbox: LocalSandboxProvider

  beforeEach(async () => {
    workspace = await createTestWorkspace('dsh-ppt-python-')
    resources = new SessionResourceRegistry()
    const context = new Context()
    subprocess = new LocalSubprocessRuntime(context)
    sandbox = new LocalSandboxProvider(context, { runnerCommand: [], runnerFailureSignatures: [], probeTimeoutMs: 5_000 })
  })

  afterEach(async () => {
    await resources.dispose()
    await workspace.cleanup()
  })

  async function executable(name: string, source: string): Promise<string> {
    const path = join(workspace.root, name)
    await writeFile(path, source)
    await chmod(path, 0o755)
    return path
  }

  // The fixtures below are POSIX shell scripts and the Windows sandbox backend
  // reports partial enforcement by design, so these real-process cases are skipped
  // there; the fake-service suite below covers the runtime logic on every platform.
  it.skipIf(process.platform === 'win32')('runs independently, truncates output, and reports changed artifacts', async () => {
    const command = await executable('fake-python', `#!/bin/sh
if [ "$1" = "-c" ]; then echo ready; exit 0; fi
cat >/dev/null
mkdir -p assets/charts
printf 'x,y\\n1,2\\n' > assets/charts/chart.csv
/usr/bin/yes X | /usr/bin/head -c 90000
`)
    const runtime = new PythonRuntime(subprocess, sandbox, resources, command)
    const result = await runtime.execute({ agentId: 'a', sessionId: 'a' }, workspace.root, {
      code: 'print("chart")', expected_outputs: ['assets/charts/chart.csv'], timeout_ms: 5_000,
    })
    expect(result.exit_code).toBe(0)
    expect(result.stdout_truncated).toBe(true)
    expect(result.artifacts).toEqual([expect.objectContaining({ path: 'assets/charts/chart.csv', mime_type: 'text/csv' })])
  })

  it.skipIf(process.platform === 'win32')('reports dependency failure before user code runs', async () => {
    const command = await executable('missing-python', '#!/bin/sh\necho "No module named matplotlib" >&2\nexit 3\n')
    const runtime = new PythonRuntime(subprocess, sandbox, resources, command)
    await expect(runtime.execute({ agentId: 'b', sessionId: 'b' }, workspace.root, { code: 'print(1)' }))
      .rejects.toMatchObject({ code: 'PYTHON_DEPENDENCY_MISSING' })
  })

  it.skipIf(process.platform === 'win32')('terminates a timed-out process tree with a stable error', async () => {
    const command = await executable('slow-python', '#!/bin/sh\nif [ "$1" = "-c" ]; then exit 0; fi\ncat >/dev/null\nsleep 10\n')
    const runtime = new PythonRuntime(subprocess, sandbox, resources, command)
    await expect(runtime.execute({ agentId: 'c', sessionId: 'c' }, workspace.root, { code: 'print(1)', timeout_ms: 1_000 }))
      .rejects.toMatchObject({ code: 'PPT_RESOURCE_LIMIT' })
  })

  it.skipIf(process.platform === 'win32')('terminates a cancelled process tree with a stable abort error', async () => {
    const command = await executable('cancel-python', '#!/bin/sh\nif [ "$1" = "-c" ]; then exit 0; fi\ncat >/dev/null\nsleep 10\n')
    const runtime = new PythonRuntime(subprocess, sandbox, resources, command)
    const controller = new AbortController()
    setTimeout(() => controller.abort('user cancelled'), 150)
    await expect(runtime.execute(
      { agentId: 'd', sessionId: 'd' }, workspace.root, { code: 'print(1)', timeout_ms: 5_000 }, controller.signal,
    )).rejects.toMatchObject({ code: 'PPT_ABORTED' })
  })

  it.skipIf(process.platform === 'win32')('rejects a run that creates more files than the hard artifact limit', async () => {
    const command = await executable('many-files-python', `#!/bin/sh
if [ "$1" = "-c" ]; then exit 0; fi
cat >/dev/null
i=1
while [ $i -le 101 ]; do printf x > "generated-$i.txt"; i=$((i + 1)); done
`)
    const runtime = new PythonRuntime(subprocess, sandbox, resources, command)
    await expect(runtime.execute({ agentId: 'e', sessionId: 'e' }, workspace.root, { code: 'print(1)', timeout_ms: 5_000 }))
      .rejects.toMatchObject({ code: 'PPT_RESOURCE_LIMIT' })
  })

  it('caches a successful dependency preflight across runs', async () => {
    const services = createFakeServices()
    const runtime = new PythonRuntime(services.subprocess, services.sandbox, resources, 'python')
    const owner = { agentId: 'mock-a', sessionId: 'cache' }
    await runtime.execute(owner, workspace.root, { code: 'print(1)' })
    await runtime.execute(owner, workspace.root, { code: 'print(2)' })
    expect(services.calls.filter(call => call.argv.includes('-c'))).toHaveLength(1)
    expect(services.calls.filter(call => call.argv.includes('-'))).toHaveLength(2)
    expect(services.calls[0]?.argv[0]).toBe('fake:python')
  })

  it('retries a failed dependency preflight instead of caching the failure', async () => {
    let ready = false
    const services = createFakeServices({ preflightExit: () => ready ? 0 : 3 })
    const runtime = new PythonRuntime(services.subprocess, services.sandbox, resources, 'python')
    const owner = { agentId: 'mock-b', sessionId: 'retry' }
    await expect(runtime.execute(owner, workspace.root, { code: 'print(1)' }))
      .rejects.toMatchObject({ code: 'PYTHON_DEPENDENCY_MISSING' })
    ready = true
    await expect(runtime.execute(owner, workspace.root, { code: 'print(1)' })).resolves.toMatchObject({ exit_code: 0 })
    expect(services.calls.filter(call => call.argv.includes('-c'))).toHaveLength(2)
  })

  it('skips node_modules and cache directories when diffing generated artifacts', async () => {
    await mkdir(join(workspace.root, 'node_modules', 'existing'), { recursive: true })
    await writeFile(join(workspace.root, 'node_modules', 'existing', 'lib.js'), 'before')
    await mkdir(join(workspace.root, '.venv', 'lib'), { recursive: true })
    await writeFile(join(workspace.root, '.venv', 'lib', 'module.py'), 'before')
    const services = createFakeServices({
      execute: async () => {
        await mkdir(join(workspace.root, 'assets', 'charts'), { recursive: true })
        await writeFile(join(workspace.root, 'assets', 'charts', 'chart.csv'), 'x,y\n1,2\n')
        await writeFile(join(workspace.root, 'node_modules', 'existing', 'lib.js'), 'after')
        await writeFile(join(workspace.root, 'node_modules', 'existing', 'new.js'), 'generated')
        await writeFile(join(workspace.root, '.venv', 'lib', 'module.py'), 'after')
        return 0
      },
    })
    const runtime = new PythonRuntime(services.subprocess, services.sandbox, resources, 'python')
    const result = await runtime.execute({ agentId: 'mock-c', sessionId: 'scan' }, workspace.root, {
      code: 'print("chart")', expected_outputs: ['assets/charts/chart.csv'], timeout_ms: 5_000,
    })
    expect(result.artifacts).toEqual([expect.objectContaining({ path: 'assets/charts/chart.csv', mime_type: 'text/csv' })])
  })
})
