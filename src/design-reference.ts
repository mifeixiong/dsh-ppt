import type { Context } from '@deepseek-ai/cordis'
import type { SkillCandidate, SkillProvider } from '@deepseek-ai/dsh-skill'
import { readFile } from 'node:fs/promises'
import { dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

// Both src/ and the built lib/ live one directory below the package root.
const path = fileURLToPath(new URL('../skills/dsh-ppt-design-reference/SKILL.md', import.meta.url))
export const DESIGN_REFERENCE_NAME = 'dsh-ppt-design-reference'
const name = DESIGN_REFERENCE_NAME
const provider = 'dsh-ppt'
// DSH's bundled provider rank; do not import a runtime dependency just for this constant.
const bundledRank = 600

export async function readDesignReference(signal?: AbortSignal) {
  const markdown = await readFile(path, { encoding: 'utf8', signal })
  // This packaged document has exactly two single-line frontmatter fields.
  const header = /^---\r?\nname: dsh-ppt-design-reference\r?\ndescription: ([^\r\n]+)\r?\n---\r?\n/u.exec(markdown)
  if (header === null) return undefined
  return { description: header[1]!.trim(), content: markdown.slice(header[0].length).trim() }
}

function summary(description: string) {
  return {
    name, description, path, provider, source: 'bundled',
    invocation: { modelInvocable: true, userInvocable: true },
    resourceBase: { kind: 'directory', path: dirname(path) },
  } as const
}

function createProvider(): SkillProvider {
  return {
    name: provider,
    async list({ signal }) {
      const reference = await readDesignReference(signal)
      if (reference === undefined) return []
      const candidate: SkillCandidate = { ...summary(reference.description), rank: bundledRank, locator: path }
      return [candidate]
    },
    async get(candidate, { signal }) {
      if (candidate.name !== name || candidate.locator !== path) return undefined
      const reference = await readDesignReference(signal)
      return reference && { ...summary(reference.description), content: reference.content }
    },
  }
}

export function registerDesignReference(ctx: Context): void {
  // The host PPT runtime also works in profiles without the skills service.
  // Using a separate injection fiber also handles late service startup and teardown.
  ctx.inject(['skills'], inner => { inner.skills.registerProvider(createProvider) })
}
