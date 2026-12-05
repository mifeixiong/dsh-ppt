import { describe, expect, it } from 'vitest'
import { COVER_TEMPLATES, coverCatalogue, coverSpecWithDefaults, findCoverTemplate } from '../../src/cover.ts'
import { validateDeckHtmlSource } from '../../src/html.ts'
import { createTestWorkspace } from '../helpers/workspace.ts'

function document(body: string): string {
  return '<!doctype html><html><head><meta charset="utf-8"><style>html,body{margin:0;padding:0}</style></head><body>'
    + body + '</body></html>'
}

describe('cover templates', () => {
  it('lists every template with defaults the model can start from', () => {
    const catalogue = coverCatalogue()
    expect(catalogue.length).toBe(COVER_TEMPLATES.length)
    const ids = catalogue.map(entry => entry.id)
    expect(new Set(ids).size).toBe(ids.length)
    for (const entry of catalogue) {
      expect(entry.name.length).toBeGreaterThan(0)
      expect(entry.description.length).toBeGreaterThan(30)
      expect(String(entry.defaults.title ?? '').length).toBeGreaterThan(0)
      expect(Array.isArray(entry.defaults.meta)).toBe(true)
    }
  })

  it('emits a single slide section with editable text leaves and one svg leaf', () => {
    for (const template of COVER_TEMPLATES) {
      const markup = template.render(coverSpecWithDefaults(template, {}))
      expect(markup.startsWith('<section class="ppt-slide" data-page="1"')).toBe(true)
      expect(markup.endsWith('</section>')).toBe(true)
      expect((markup.match(/<section/gu) ?? []).length).toBe(1)
      expect((markup.match(/data-ppt-kind="text"/gu) ?? []).length).toBeGreaterThanOrEqual(4)
      expect((markup.match(/data-ppt-kind="svg"/gu) ?? []).length).toBe(1)
      expect(markup).not.toMatch(/transform\s*:|filter\s*:|box-shadow|clip-path\s*:|animation\s*:/u)
      expect(markup).not.toMatch(/(?:src|href)="https?:/u)
      const ids = [...markup.matchAll(/data-ppt-id="([^"]+)"/gu)].map(match => match[1])
      expect(new Set(ids).size).toBe(ids.length)
    }
  })

  it('escapes copy instead of injecting markup', () => {
    const template = findCoverTemplate('ghost-type')!
    const markup = template.render(coverSpecWithDefaults(template, {
      title: '<script>alert(1)</script>', kicker: 'A & B', meta: ['x < y'],
    }))
    expect(markup).not.toContain('<script>')
    expect(markup).toContain('&lt;script&gt;')
    expect(markup).toContain('A &amp; B')
    expect(markup).toContain('x &lt; y')
  })

  it('passes the deck static validator for the default copy of every template', async () => {
    const workspace = await createTestWorkspace()
    try {
      for (const template of COVER_TEMPLATES) {
        const markup = document(template.render(coverSpecWithDefaults(template, {})))
        const result = await validateDeckHtmlSource(workspace.root, workspace.root, markup, 1)
        expect(result.unsupported).toEqual([])
        expect(result.fonts.length).toBeGreaterThan(0)
      }
    } finally { await workspace.cleanup() }
  })

  it('respects a caller supplied palette and fonts', () => {
    const template = findCoverTemplate('scan-sheet')!
    const markup = template.render(coverSpecWithDefaults(template, {
      accent: '#00aa88', ink: '#222222', paper: '#fafafa', font_display: 'Liter', font_body: 'Liter',
    }))
    expect(markup).toContain('#00aa88')
    expect(markup).toContain('#222222')
    expect(markup).toContain('#fafafa')
    expect(markup).toContain('Liter')
  })
})
