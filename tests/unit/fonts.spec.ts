import { describe, expect, it } from 'vitest'
import { mkdtemp, rm, utimes, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  buildFontCatalog, clearFontDiscoveryCache, discoverRegisteredFonts, FONT_REGISTRY, fontDiscoveryCacheStats,
  fontFallbackCandidates, fontNameKeys, fontNameMatches, installedFontsAsDiscovered, matchFontName, registeredFont,
  resolveRegisteredFont, summarizeFontAvailability, supportsText, type DiscoveredFont,
} from '../../src/fonts.ts'
import type { InstalledFontFace } from '../../src/font-files.ts'

function discovered(name: string, characters: string): DiscoveredFont {
  const codePoints = new Set([...characters].map(character => character.codePointAt(0)!))
  return {
    name, file: `/fonts/${name}.ttf`, sha256: 'a'.repeat(64), familyName: name, postscriptName: null,
    weight: 'Regular', glyphCount: codePoints.size,
    supportsLatin: [...'AaZz09'].every(character => codePoints.has(character.codePointAt(0)!)),
    supportsCjk: [...'中文'].every(character => codePoints.has(character.codePointAt(0)!)), codePoints,
  }
}

/** A synthetic physical face, mirroring the shape listInstalledFonts returns. */
function installedFace(overrides: Partial<InstalledFontFace> & { family: string }): InstalledFontFace {
  return {
    subfamily: 'Regular', postscriptName: null, fullName: overrides.family, file: `/installed/${overrides.family}.ttf`,
    faceIndex: 0, format: 'truetype', weightClass: 400, isFixedPitch: false, fsType: 0, embeddable: true,
    panose: null, pitchFamily: 2, charset: 0, glyphCount: 0, supportsLatin: true, supportsCjk: false,
    sha256: 'b'.repeat(64), ...overrides,
  }
}

describe('cross-platform font governance', () => {
  it('registers portable, native, Linux-compatible, and custom layers with safe aliases', () => {
    expect(new Set(FONT_REGISTRY.map(font => font.layer))).toEqual(new Set(['portable', 'system', 'custom']))
    expect(registeredFont('ArialMT')?.name).toBe('Arial')
    expect(registeredFont('Microsoft YaHei UI')?.name).toBe('Microsoft YaHei')
    expect(registeredFont('NotoSansSC')?.name).toBe('Noto Sans SC')
  })

  it('uses deterministic CJK fallbacks for macOS, Windows, and Linux', () => {
    const text = '中文'
    expect(resolveRegisteredFont('MiSans', text, [discovered('PingFang SC', text)], 'darwin'))
      .toMatchObject({ fallback: true, resolved: { name: 'PingFang SC' } })
    expect(resolveRegisteredFont('MiSans', text, [discovered('Microsoft YaHei', text)], 'win32'))
      .toMatchObject({ fallback: true, resolved: { name: 'Microsoft YaHei' } })
    expect(resolveRegisteredFont('MiSans', text, [discovered('Noto Sans CJK SC', text)], 'linux'))
      .toMatchObject({ fallback: true, resolved: { name: 'Noto Sans CJK SC' } })
    expect(fontFallbackCandidates('MiSans', text, 'darwin')).toContain('PingFang SC')
  })

  it('reports only the approved registry subset and separates layers and roles', () => {
    const summary = summarizeFontAvailability([
      discovered('Arial', 'AaZz09'), discovered('PingFang SC', 'AaZz09中文'), discovered('Liter', 'AaZz09'),
    ], 'darwin')
    expect(summary).toMatchObject({ scope: 'approved_registry', platform: 'darwin', availableFamilies: 3, availableFaces: 3 })
    expect(summary.layers.portable.families).toContain('Arial')
    expect(summary.layers.system.families).toContain('PingFang SC')
    expect(summary.layers.custom.families).toContain('Liter')
    expect(summary.roles['cjk-sans']).toMatchObject({ available: true })
  })

  it('builds a bounded model catalog filtered by text, role, and installation state', () => {
    const catalog = buildFontCatalog([
      discovered('Arial', 'AaZz09'), discovered('PingFang SC', 'AaZz09中文'),
    ], { platform: 'darwin', text: '中文', role: 'cjk-sans' })
    expect(catalog).toMatchObject({
      scope: 'approved_registry', platform: 'darwin', available_families: 2, returned_families: 1,
      filters: { role: 'cjk-sans', layer: 'all', include_unavailable: false, text: '中文' },
    })
    expect(catalog.recommendations['cjk-sans']).toEqual(['PingFang SC'])
    expect(catalog.fonts).toEqual([
      expect.objectContaining({ name: 'PingFang SC', installed: true, covers_text: true, supports_cjk: true }),
    ])
    expect(JSON.stringify(catalog.fonts)).not.toContain('/fonts/')
    expect(JSON.stringify(catalog.fonts)).not.toContain('sha256')

    const unavailable = buildFontCatalog([], { platform: 'win32', layer: 'system', includeUnavailable: true })
    expect(unavailable.fonts).toEqual(expect.arrayContaining([
      expect.objectContaining({ name: 'Microsoft YaHei', installed: false }),
    ]))
  })
})

describe('installed font inventory bridge', () => {
  it('matches raw wanted family names through fontKey normalisation', () => {
    const faces = [
      installedFace({ family: 'Microsoft YaHei', postscriptName: 'MicrosoftYaHei' }),
      installedFace({ family: 'Consolas', postscriptName: 'Consolas' }),
    ]
    for (const wanted of ['Microsoft YaHei', 'microsoft yahei', 'MICROSOFT_YA-HEI', 'MicrosoftYaHei']) {
      expect(installedFontsAsDiscovered(faces, new Set([wanted])).map(font => font.name)).toEqual(['Microsoft YaHei'])
    }
    // The PostScript name and the registered alias of a face answer as well.
    expect(installedFontsAsDiscovered(faces, new Set(['microsoftyahei'])).map(font => font.name)).toEqual(['Microsoft YaHei'])
    expect(installedFontsAsDiscovered(faces, new Set(['CONSOLAS'])).map(font => font.name)).toEqual(['Consolas'])
    expect(installedFontsAsDiscovered(faces, new Set(['Ghost Family']))).toEqual([])
    expect(installedFontsAsDiscovered(faces)).toHaveLength(2)
  })

  it('rebuilds coverage over the unified CJK span 0x3400-0x9FFF', () => {
    const [cjk] = installedFontsAsDiscovered([installedFace({ family: 'Acme Han', supportsCjk: true })])
    expect(cjk!.supportsCjk).toBe(true)
    expect(cjk!.codePoints.has(0x3400)).toBe(true)
    expect(cjk!.codePoints.has(0x9fff)).toBe(true)
    expect(supportsText(cjk!, '㐀鿿')).toBe(true)
    const [latin] = installedFontsAsDiscovered([installedFace({ family: 'Acme Sans' })])
    expect(latin!.codePoints.has(0x3400)).toBe(false)
    expect(latin!.codePoints.has(0x9fff)).toBe(false)
  })

  it('resolves an installed family directly by name, text coverage, and weight', () => {
    const discoveredFaces = installedFontsAsDiscovered([
      installedFace({ family: 'Acme Display', subfamily: 'Bold', weightClass: 700, supportsCjk: true }),
      installedFace({ family: 'Acme Display', subfamily: 'Regular', weightClass: 400, supportsCjk: true }),
    ])
    const resolved = resolveRegisteredFont('acme display', '中文', discoveredFaces, 'win32')
    expect(resolved).toMatchObject({ requested: 'acme display', fallback: false, resolved: { name: 'Acme Display', weight: 'Regular' } })
    expect(resolved.warning).toBeUndefined()

    // A face that does not cover the requested text is skipped even when it has the preferred weight.
    const partial = installedFontsAsDiscovered([
      installedFace({ family: 'Acme Display', subfamily: 'Regular', supportsCjk: false }),
      installedFace({ family: 'Acme Display', subfamily: 'Heavy', weightClass: 900, supportsCjk: true }),
    ])
    expect(resolveRegisteredFont('Acme Display', '中文', partial, 'win32'))
      .toMatchObject({ fallback: false, resolved: { name: 'Acme Display', weight: 'Heavy' } })
  })

  it('lets a registered family resolve to its installed face instead of a fallback', () => {
    const installed = installedFontsAsDiscovered([
      installedFace({ family: 'MiSans', subfamily: 'Regular', supportsCjk: true }),
    ])
    expect(resolveRegisteredFont('MiSans', '中文', installed, 'win32'))
      .toMatchObject({ fallback: false, resolved: { name: 'MiSans' } })
  })

  it('matches a weight-suffixed request to the installed face of that weight', () => {
    const faces = [
      installedFace({ family: 'Acme Han', subfamily: 'Regular', weightClass: 400, supportsCjk: true }),
      installedFace({ family: 'Acme Han', subfamily: 'Heavy', weightClass: 900, supportsCjk: true }),
    ]
    expect(installedFontsAsDiscovered(faces, new Set(['Acme Han Heavy'])).map(font => font.weight))
      .toEqual(['Regular', 'Heavy'])
    expect(resolveRegisteredFont('Acme Han Heavy', '中文', installedFontsAsDiscovered(faces), 'win32'))
      .toMatchObject({ requested: 'Acme Han Heavy', fallback: false, resolved: { name: 'Acme Han', weight: 'Heavy' } })
  })
})

describe('shared font name keys and suffix matching', () => {
  it('normalises raw family names, registry aliases, and weight suffixes into name keys', () => {
    expect(fontNameKeys('思源黑体 CN Heavy')).toEqual(['思源黑体cnheavy'])
    expect(fontNameKeys('Arial Bold')).toEqual(['arialbold', 'arial'])
    expect(fontNameKeys('MicrosoftYaHei')).toEqual(['microsoftyahei'])
    expect(fontNameKeys(null, undefined, '')).toEqual([])
  })

  it('matches exact names, PostScript names, and weight/style suffixes against one key pool', () => {
    const pool = ['思源黑体cn', 'sourcehansanscnheavy']
    expect(matchFontName(pool, '思源黑体 CN')).toBe('思源黑体cn')
    expect(matchFontName(pool, '思源黑体 CN Heavy')).toBe('思源黑体cn')
    expect(matchFontName(pool, 'SourceHanSansCN-Heavy')).toBe('sourcehansanscnheavy')
    expect(matchFontName(pool, 'SourceHanSansCN-Heavy Foo')).toBeUndefined()
    expect(fontNameMatches(pool, '思源黑体 CN Heavy')).toBe(true)
    expect(fontNameMatches(pool, 'DefinitelyNotInstalledFont')).toBe(false)
  })

  it('prefers an exact family match over a shorter suffixed prefix', () => {
    const pool = ['acme', 'acmeheavy']
    expect(matchFontName(pool, 'Acme Heavy')).toBe('acmeheavy')
    expect(matchFontName(pool, 'Acme')).toBe('acme')
  })

  it('accepts registry aliases and family-plus-weight names in the same pool', () => {
    const registryKeys = fontNameKeys(...FONT_REGISTRY.flatMap(font => [font.name, ...(font.aliases ?? [])]))
    expect(fontNameMatches(registryKeys, 'ArialMT')).toBe(true)
    expect(fontNameMatches(registryKeys, 'Arial Bold')).toBe(true)
    expect(fontNameMatches(registryKeys, 'Microsoft YaHei UI')).toBe(true)
    expect(fontNameMatches(registryKeys, 'Source Han Serif SC')).toBe(true)
    expect(fontNameMatches(registryKeys, 'DefinitelyNotInstalledFont')).toBe(false)
  })
})

describe('font discovery cache', () => {
  it('reuses a scan until the directory set or a directory mtime changes', async () => {
    clearFontDiscoveryCache()
    const root = await mkdtemp(join(tmpdir(), 'dsh-ppt-fonts-'))
    try {
      // A missing system directory keeps the test off the host's real fonts.
      const first = await discoverRegisteredFonts([], 'linux', { systemDirs: [root] })
      expect(first).toEqual([])
      expect(fontDiscoveryCacheStats()).toEqual({ hits: 0, misses: 1, entries: 1 })

      const second = await discoverRegisteredFonts([], 'linux', { systemDirs: [root] })
      expect(second).toBe(first)
      expect(fontDiscoveryCacheStats()).toEqual({ hits: 1, misses: 1, entries: 1 })

      // Adding a file changes the directory mtime, which invalidates the entry.
      await writeFile(join(root, 'notes.txt'), 'x')
      const bumped = new Date(Date.now() + 5_000)
      await utimes(root, bumped, bumped)
      const third = await discoverRegisteredFonts([], 'linux', { systemDirs: [root] })
      expect(third).toEqual([])
      expect(fontDiscoveryCacheStats()).toEqual({ hits: 1, misses: 2, entries: 1 })

      // A different directory set is a different cache entry.
      const extra = await mkdtemp(join(tmpdir(), 'dsh-ppt-fonts-'))
      try {
        await discoverRegisteredFonts([extra], 'linux', { systemDirs: [root] })
        expect(fontDiscoveryCacheStats()).toEqual({ hits: 1, misses: 3, entries: 2 })
      } finally {
        await rm(extra, { recursive: true, force: true })
      }

      clearFontDiscoveryCache()
      expect(fontDiscoveryCacheStats()).toEqual({ hits: 0, misses: 0, entries: 0 })
    } finally {
      await rm(root, { recursive: true, force: true })
      clearFontDiscoveryCache()
    }
  })
})
