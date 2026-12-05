import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { Context } from '@deepseek-ai/cordis'
import SkillRegistry from '@deepseek-ai/dsh-skill'
import { describe, expect, it } from 'vitest'
import * as pptPlugin from '../../src/index.ts'

const name = 'dsh-ppt-design-reference'
const resourceDir = new URL('../../skills/dsh-ppt-design-reference/', import.meta.url)
const skillFile = new URL('SKILL.md', resourceDir)

function hostContext(): Context {
  const ctx = new Context()
  ctx.provide('sandbox', {} as Context['sandbox'])
  ctx.provide('subprocess', {} as Context['subprocess'])
  return ctx
}

describe('optional PPT design reference skill', () => {
  it('mounts PPT without a skill registry, then discovers and loads the bundled reference if the service appears', async () => {
    const ctx = hostContext()
    try {
      const ppt = ctx.plugin(pptPlugin, {})
      await ppt.await()
      expect(ctx.pptRuntime).toBeDefined()

      await ctx.plugin(SkillRegistry).await()
      const path = fileURLToPath(skillFile)
      const summary = {
        name,
        path,
        description: expect.stringContaining('可选'),
        provider: 'dsh-ppt',
        source: 'bundled',
        invocation: { userInvocable: true, modelInvocable: true },
        resourceBase: { kind: 'directory', path: fileURLToPath(new URL('.', skillFile)).replace(/[\\/]$/, '') },
      }
      expect(await ctx.skills.list()).toEqual([summary])
      const markdown = await readFile(skillFile, 'utf8')
      const body = markdown.replace(/^---\r?\n[\s\S]*?\r?\n---\r?\n/u, '').trim()
      expect(await ctx.skills.get(name)).toEqual({ ...summary, content: body })
      expect(body).toContain('仅供灵感')
      expect(body).toContain('https://github.com/op7418/guizang-ppt-skill')

      await ppt.dispose()
      expect(await ctx.skills.get(name)).toBeUndefined()
      expect(await ctx.skills.list()).toEqual([])
    } finally {
      await ctx.fiber.dispose()
    }
  })

  it('includes the documentation in the package publish allowlist', async () => {
    const manifest = JSON.parse(await readFile(new URL('../../package.json', import.meta.url), 'utf8'))
    expect(manifest.files).toContain('skills/**')
  })
})
