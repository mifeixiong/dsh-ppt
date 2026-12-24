import { describe, expect, it } from 'vitest'
import { visibleToolNames } from '../../src/tool-surface.ts'

const contextWith = (tools: unknown): Parameters<typeof visibleToolNames>[0] => ({ tools }) as Parameters<typeof visibleToolNames>[0]

describe('tool surface across DSH registry generations', () => {
  it('reads names through the 0.2.3 root registry', () => {
    const ctx = contextWith({ getAll: () => [{ name: 'ppt_create' }, { name: 'run_code' }] })
    expect(visibleToolNames(ctx)).toEqual(['ppt_create', 'run_code'])
  })

  it('uses the viewing scope when the registry accepts one', () => {
    const seen: unknown[] = []
    const scope = { kind: 'preset' }
    const ctx = contextWith({ getAll: (value: unknown) => { seen.push(value); return [] } })
    visibleToolNames(ctx, scope)
    expect(seen).toEqual([scope])
  })

  it('falls back to the 0.2.2 schema view', () => {
    const ctx = contextWith({ schemas: () => [{ name: 'ppt_read' }] })
    expect(visibleToolNames(ctx)).toEqual(['ppt_read'])
  })

  it('reports an empty surface when no root registry is selected', () => {
    const ctx = contextWith({
      getAll: () => { throw new Error('TOOL_REGISTRY_UNAVAILABLE') },
      schemas: () => [{ name: 'ppt_read' }],
    })
    expect(visibleToolNames(ctx)).toEqual(['ppt_read'])
  })

  it('reports an empty surface when neither reader exists', () => {
    expect(visibleToolNames(contextWith({}))).toEqual([])
  })
})
