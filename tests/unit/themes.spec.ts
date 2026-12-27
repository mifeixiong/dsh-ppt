import { describe, expect, it } from 'vitest'
import { ART_COMPOSITIONS, validateArtDirection } from '../../src/art-direction.ts'
import { registeredFont } from '../../src/fonts.ts'
import { validatePptOutline } from '../../src/outline.ts'
import { resolveTheme, themeConformanceFindings } from '../../src/outline.ts'
import { SLIDE_TYPES } from '../../src/outline.ts'
import {
  contrastRatio, findTheme, gradientCss, listThemes, planThemePages, PPT_THEMES, relativeLuminance,
  themeFindings, themeFindingsForPlan, themePaletteAndType, validateTheme,
} from '../../src/themes.ts'
import { MINIMAL_ART_DIRECTION } from '../fixtures/minimal-art-direction.ts'
import { apply as applyTools } from '../../src/tools.ts'

/** Which compositions each slide role can actually be rendered as. */
const COMPOSITION_TYPES: Record<string, readonly string[]> = {
  hero: ['cover', 'section'],
  'editorial-split': ['agenda', 'content', 'summary'],
  'asymmetric-split': ['content', 'comparison', 'data'],
  process: ['process', 'timeline'],
  layered: ['agenda', 'content', 'summary', 'data'],
  'data-focus': ['data'],
  quote: ['quote'],
  'full-bleed': ['cover', 'section', 'quote', 'ending'],
  closing: ['ending'],
}

describe('theme library', () => {
  it('ships a theme for every common briefing scene', () => {
    expect(PPT_THEMES.length).toBeGreaterThanOrEqual(8)
    const ids = PPT_THEMES.map(theme => theme.id)
    expect(new Set(ids).size).toBe(ids.length)
    const scenes = PPT_THEMES.flatMap(theme => theme.scenes)
    for (const required of ['技术方案', '季度复盘', '融资路演', '学术报告', '产品发布', '培训']) {
      expect(scenes).toContain(required)
    }
  })

  it('validates every built-in theme against the real registry and schema', () => {
    for (const theme of PPT_THEMES) {
      expect(validateTheme(theme)).toBe(theme)
      expect(theme.composition_cycle.every(entry => (ART_COMPOSITIONS as readonly string[]).includes(entry))).toBe(true)
    }
  })

  it('holds every built-in palette to WCAG AA', () => {
    const findings = PPT_THEMES.flatMap(theme => themeFindings(theme).filter(finding => finding.severity === 'error'))
    expect(findings).toEqual([])
  })

  it('gives every theme a type voice, a signature and anti-patterns', () => {
    for (const theme of PPT_THEMES) {
      expect(theme.signature.length).toBeGreaterThan(10)
      expect(theme.image_treatment.length).toBeGreaterThan(20)
      expect(theme.avoid.length).toBeGreaterThanOrEqual(1)
      expect(theme.type_treatment.measure.length).toBeGreaterThan(10)
      expect(['sentence', 'upper']).toContain(theme.type_treatment.label_case)
      expect(['tabular', 'proportional']).toContain(theme.type_treatment.numerals)
      expect(theme.poster_moves.length).toBeGreaterThanOrEqual(2)
      expect(theme.poster_moves.every(move => move.length > 20 && move.length <= 180)).toBe(true)
      expect(new Set(theme.poster_moves).size).toBe(theme.poster_moves.length)
      expect(theme.motifs.length).toBeGreaterThanOrEqual(1)
      expect(theme.motifs.length).toBeLessThanOrEqual(4)
      expect(new Set(theme.motifs).size).toBe(theme.motifs.length)
      // A themed layout must say how every poster role is built, not just the
      // four roles the old catalogue happened to mention.
      for (const composition of ['hero', 'editorial-split', 'asymmetric-split', 'process', 'layered', 'data-focus', 'quote', 'full-bleed', 'closing']) {
        expect(theme.layout_notes[composition as keyof typeof theme.layout_notes], `${theme.id} ${composition}`).toBeTruthy()
      }
    }
  })

  it('keeps gradients rare, poster-only and never over budget', () => {
    for (const theme of PPT_THEMES) {
      expect(theme.gradients.length).toBeLessThanOrEqual(2)
      expect(new Set(theme.gradients.map(gradient => gradient.group)).size).toBe(theme.gradients.length)
      for (const gradient of theme.gradients) {
        expect(gradient.stops.length).toBeGreaterThanOrEqual(2)
        expect(gradientCss(gradient)).toBe(`linear-gradient(${gradient.angle}deg, ${gradient.stops.join(', ')})`)
      }
      const plan = planThemePages(theme, [...SLIDE_TYPES])
      for (const gradient of theme.gradients) {
        const used = plan.filter(entry => entry.gradient?.name === gradient.name)
        expect(used.length).toBeLessThanOrEqual(gradient.max_pages)
        for (const entry of used) {
          expect(['hero', 'full-bleed', 'closing', 'quote']).toContain(entry.composition)
          expect(entry.gradient?.fallback).toBe(gradient.stops[0])
        }
      }
    }
  })

  it('walks bold poster moves only on poster pages and never repeats them back to back', () => {
    for (const theme of PPT_THEMES) {
      const plan = planThemePages(theme, [...SLIDE_TYPES])
      const posters = plan.filter(entry => entry.poster_move !== undefined)
      expect(posters.length).toBeGreaterThan(0)
      for (const entry of posters) {
        expect(['hero', 'full-bleed', 'closing', 'quote']).toContain(entry.composition)
        expect(theme.poster_moves).toContain(entry.poster_move)
      }
      for (let index = 1; index < posters.length; index += 1) {
        expect(posters[index]!.poster_move).not.toBe(posters[index - 1]!.poster_move)
      }
      for (const entry of plan.filter(candidate => candidate.poster_move === undefined)) {
        expect(['hero', 'full-bleed', 'closing', 'quote']).not.toContain(entry.composition)
      }
    }
  })

  it('rejects a gradient whose text would not clear AA on every stop', () => {
    const theme = findTheme('midnight-raise', PPT_THEMES)
    const broken = {
      ...theme,
      gradients: [{
        ...theme.gradients[0]!,
        stops: ['#F7F8FC', '#F7F8FC'],
      }],
    }
    expect(themeFindings(broken).filter(finding => finding.severity === 'error')).not.toEqual([])
  })

  it('rejects a theme whose font is outside the approved registry', () => {
    const [first] = PPT_THEMES
    expect(() => validateTheme({ ...first!, typography: { ...first!.typography, display: { family: 'Inter', weight: 700 } } }))
      .toThrow(expect.objectContaining({ code: 'PPT_THEME_INVALID' }))
  })

  it('rejects a theme whose palette is not six-digit hex', () => {
    const [first] = PPT_THEMES
    expect(() => validateTheme({ ...first!, palette: { ...first!.palette, accent: '#fff' } }))
      .toThrow(expect.objectContaining({ code: 'PPT_THEME_INVALID' }))
  })

  it('computes WCAG contrast against the known reference values', () => {
    expect(contrastRatio('#000000', '#FFFFFF')).toBeCloseTo(21, 5)
    expect(contrastRatio('#FFFFFF', '#FFFFFF')).toBeCloseTo(1, 5)
    expect(relativeLuminance('#FFFFFF')).toBeCloseTo(1, 5)
  })

  it('plans only compositions the page role can render', () => {
    for (const theme of PPT_THEMES) {
      const plan = planThemePages(theme, [...SLIDE_TYPES])
      expect(plan.map(entry => entry.page)).toEqual(plan.map((_, index) => index + 1))
      for (const entry of plan) {
        expect(COMPOSITION_TYPES[entry.composition]).toContain(entry.type)
        expect(theme.background_cycle).toContain(entry.background_role)
      }
    }
  })

  it('avoids repeating the previous composition when the theme offers an alternative', () => {
    const theme = findTheme('carbon-blueprint', PPT_THEMES)
    const plan = planThemePages(theme, ['cover', 'content', 'content', 'content', 'ending'])
    const body = plan.slice(1, 4).map(entry => entry.composition)
    expect(body).toHaveLength(3)
    for (let index = 1; index < body.length; index += 1) expect(body[index]).not.toBe(body[index - 1])
  })

  it('keeps grouped frame pages inside the theme budget', () => {
    for (const theme of PPT_THEMES) {
      const plan = planThemePages(theme, [...SLIDE_TYPES])
      const grouped = plan.filter(entry => entry.frame_policy === 'grouped')
      expect(grouped.length).toBeLessThanOrEqual(theme.rhythm_limits.max_grouped_frame_slides)
    }
  })

  it('does not stack the same composition past the theme run limit when alternatives exist', () => {
    // Two slide roles have exactly one composition that can express them
    // (process and timeline both render as `process`), so only decks whose roles
    // leave the theme a choice are checked here.
    const plan = planThemePages(findTheme('slate-review', PPT_THEMES), ['cover', 'agenda', 'content', 'content', 'summary', 'ending'])
    let run = 1
    for (let index = 1; index < plan.length; index += 1) {
      run = plan[index]!.composition === plan[index - 1]!.composition ? run + 1 : 1
      expect(run).toBeLessThanOrEqual(2)
    }
  })

  it('filters the catalogue by scene and reports an empty result', () => {
    expect(listThemes(PPT_THEMES, '技术方案').themes.map(theme => theme.id)).toContain('carbon-blueprint')
    expect(listThemes(PPT_THEMES, '不存在的场景').warnings).toHaveLength(1)
  })

  it('reports an unknown theme with the available ids', () => {
    expect(() => findTheme('not-a-theme', PPT_THEMES)).toThrow(expect.objectContaining({ code: 'PPT_THEME_UNKNOWN' }))
  })

  it('carries the theme palette and typography into a plan shape', () => {
    const theme = findTheme('carbon-blueprint', PPT_THEMES)
    expect(themePaletteAndType(theme).palette.accent).toBe(theme.palette.accent)
    expect(themePaletteAndType(theme).typography.display).toEqual(theme.typography.display)
  })

  it('flags palette and typography drift away from the declared theme', () => {
    const theme = findTheme('carbon-blueprint', PPT_THEMES)
    const base = validateArtDirection(MINIMAL_ART_DIRECTION, 1)
    const drifted = {
      ...base,
      palette: { background: [...base.palette.background], surface: [...base.palette.surface], accent: '#FF00FF', text: [...base.palette.text] },
    }
    const codes = themeFindingsForPlan(theme, drifted).map(finding => finding.code)
    expect(codes).toContain('THEME_PALETTE_DRIFT')
    expect(codes).toContain('THEME_ACCENT_REPLACED')
    expect(codes).toContain('THEME_TYPOGRAPHY_REPLACED')
  })

  it('accepts a plan that stays inside its theme', () => {
    const theme = findTheme('carbon-blueprint', PPT_THEMES)
    const base = validateArtDirection(MINIMAL_ART_DIRECTION, 1)
    const { palette, typography } = themePaletteAndType(theme)
    expect(themeFindingsForPlan(theme, { ...base, palette, typography })).toEqual([])
  })

  it('reports conformance problems between an outline and the theme it names', () => {
    const theme = findTheme('carbon-blueprint', PPT_THEMES)
    const outline = validatePptOutline([{
      page: 1, type: 'cover', title: 'A', content: [],
      style: {
        layout: 'cover', background: 'light', accent: '#FF00FF',
        title_font: 'Arial', body_font: 'Arial', visual_direction: 'x',
      },
    }])

    // No plan at all: the theme cannot be enforced.
    expect(themeConformanceFindings(theme, outline, undefined)).toEqual(expect.arrayContaining([
      expect.stringContaining('THEME_PLAN_MISSING'),
    ]))

    const base = validateArtDirection(MINIMAL_ART_DIRECTION, 1)
    const drifted = {
      ...base,
      palette: { background: [...base.palette.background], surface: [...base.palette.surface], accent: '#FF00FF', text: [...base.palette.text] },
    }
    const findings = themeConformanceFindings(theme, outline, drifted)
    expect(findings).toEqual(expect.arrayContaining([
      expect.stringContaining('THEME_ACCENT_DRIFT'),
      expect.stringContaining('THEME_FONT_DRIFT'),
      expect.stringContaining('THEME_ACCENT_REPLACED'),
    ]))
  })

  it('resolves a theme id and rejects an unknown one', () => {
    expect(resolveTheme('paper-ink').name).toBe('纸墨')
    expect(() => resolveTheme('nope')).toThrow(expect.objectContaining({ code: 'PPT_THEME_UNKNOWN' }))
  })

  it('ships techwear-signal as an industrial three-layer poster theme', () => {
    const theme = findTheme('techwear-signal', PPT_THEMES)
    expect(theme.name).toBe('机能信号')
    expect(validateTheme(theme)).toBe(theme)
    expect(themeFindings(theme)).toEqual([])
    expect(theme.palette).toEqual({
      background: ['#F2F0E8', '#0A0A0A'],
      surface: ['#F5D400', '#1B1B1B'],
      accent: '#111111',
      accent_inverted: '#F5D400',
      text: ['#111111', '#F2F0E8'],
    })
    // Flat signal colour: no gradient, and the yellow only enters as a surface.
    expect(theme.gradients).toEqual([])
    expect(theme.motifs).toEqual(['halftone-dots', 'square-grid', 'barcode', 'checkerboard'])
    expect(theme.motifs).not.toContain('dot-matrix')
    expect(theme.poster_moves.length).toBeGreaterThanOrEqual(3)
    for (const role of ['display', 'body', 'latin', 'code'] as const) {
      expect(registeredFont(theme.typography[role].family), role).toBeDefined()
    }
    expect(theme.typography.display.weight).toBeGreaterThanOrEqual(800)
    // L1 grid and registration marks, L2 yellow slabs with halftone/checkerboard photo bands, L3 mega type and micro-labels.
    for (const layer of ['L1', 'L2', 'L3']) expect(theme.signature).toContain(layer)
    const decoration = theme.decoration.join('\n')
    for (const layer of ['L1 底层', 'L2 中层', 'L3 前层']) expect(decoration).toContain(layer)
    expect(decoration).toContain('#F5D400')
    expect(decoration).toMatch(/半调/u)
    expect(decoration).toMatch(/棋盘格/u)
    expect(decoration).toMatch(/坐标微标签/u)
    const compositions = ['hero', 'editorial-split', 'asymmetric-split', 'process', 'layered', 'data-focus', 'quote', 'full-bleed', 'closing'] as const
    expect(theme.composition_cycle).toEqual([...compositions])
    for (const composition of compositions) {
      const note = theme.layout_notes[composition]
      expect(note, composition).toBeTruthy()
      for (const layer of ['L1', 'L2', 'L3']) expect(note, composition + ' ' + layer).toContain(layer)
    }
    expect(theme.avoid.join('\n')).toMatch(/Swiss/u)
    expect(theme.background_cycle).toContain('accent')
  })
})

function captureThemeTools() {
  const definitions = new Map<string, { execute: (args: Record<string, unknown>, exec: unknown) => Promise<unknown> }>()
  const ctx = {
    tools: {
      register(definition: { name: string; execute: (args: Record<string, unknown>, exec: unknown) => Promise<unknown> }) {
        definitions.set(definition.name, definition)
        return () => definitions.delete(definition.name)
      },
      schemas: () => [],
      restrict() { throw new Error('the fixture registered no inherited tools, so no restriction is expected') },
    },
    on: () => () => undefined,
    effect(factory: () => Generator<() => void>) {
      const iterator = factory()
      const first = iterator.next()
      return () => (first.done ? undefined : first.value())
    },
    logger: { warn() {} },
    pptRuntime: { options: {}, recordToolSurface() {} },
  }
  applyTools(ctx as never)
  return definitions
}

describe('ppt_themes tool output', () => {
  it('returns the catalogue only when no theme_id is supplied', async () => {
    const themes = captureThemeTools().get('ppt_themes')!
    const catalog = await themes.execute({}, {}) as Record<string, unknown>
    expect(catalog.themes).toHaveLength(PPT_THEMES.length)
    expect(catalog.theme).toBeUndefined()

    for (const args of [
      { theme_id: 'carbon-blueprint' },
      { theme_id: 'carbon-blueprint', motif_id: 'square-grid' },
      { theme_id: 'midnight-raise', page_types: ['cover', 'content'] },
    ]) {
      const detail = await themes.execute(args, {}) as Record<string, unknown>
      expect(detail.theme ?? detail.motif ?? detail.pages).toBeDefined()
      expect('themes' in detail).toBe(false)
    }
  })
})
