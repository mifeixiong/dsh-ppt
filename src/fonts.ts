import { createHash } from 'node:crypto'
import { opendir, readFile, stat } from 'node:fs/promises'
import { extname, join } from 'node:path'
import * as fontkit from 'fontkit'
import { PptError } from './errors.ts'
import { CJK_FIRST, CJK_LAST, type InstalledFontFace } from './font-files.ts'
import { systemFontDirectories } from './platform.ts'

export interface FontDescriptor {
  name: string
  aliases?: readonly string[]
  language: string
  style: string
  characteristics: string
  layer: FontLayer
  platforms: readonly SupportedFontPlatform[]
  roles: readonly FontRole[]
}

export type FontLayer = 'portable' | 'system' | 'custom'
export type SupportedFontPlatform = 'darwin' | 'win32' | 'linux'
export type FontRole = 'latin-sans' | 'latin-serif' | 'cjk-sans' | 'cjk-serif' | 'display' | 'code'
export const FONT_LAYERS: readonly FontLayer[] = ['portable', 'system', 'custom']
export const FONT_ROLES: readonly FontRole[] = ['latin-sans', 'latin-serif', 'cjk-sans', 'cjk-serif', 'display', 'code']

const ALL_PLATFORMS: readonly SupportedFontPlatform[] = ['darwin', 'win32', 'linux']

export const FONT_REGISTRY: readonly FontDescriptor[] = Object.freeze([
  { name: 'Arial', aliases: ['ArialMT'], language: 'Multi-language', style: 'Sans-serif', characteristics: 'Portable Office-safe sans-serif', layer: 'portable', platforms: ALL_PLATFORMS, roles: ['latin-sans'] },
  { name: 'Times New Roman', aliases: ['TimesNewRomanPSMT'], language: 'Multi-language', style: 'Serif', characteristics: 'Portable Office-safe serif', layer: 'portable', platforms: ALL_PLATFORMS, roles: ['latin-serif'] },
  { name: 'Segoe UI', aliases: ['SegoeUI'], language: 'Western', style: 'Sans-serif', characteristics: 'Windows interface sans-serif', layer: 'system', platforms: ['win32'], roles: ['latin-sans'] },
  { name: 'Microsoft YaHei', aliases: ['Microsoft YaHei UI', 'MicrosoftYaHei', 'MicrosoftYaHeiUI'], language: 'Chinese + Western', style: 'Sans-serif', characteristics: 'Windows ClearType Chinese sans-serif', layer: 'system', platforms: ['win32'], roles: ['cjk-sans', 'latin-sans'] },
  { name: 'DengXian', aliases: ['Deng'], language: 'Chinese + Western', style: 'Sans-serif', characteristics: 'Windows modern Chinese sans-serif', layer: 'system', platforms: ['win32'], roles: ['cjk-sans', 'latin-sans'] },
  { name: 'SimSun', aliases: ['NSimSun'], language: 'Chinese + Western', style: 'Serif', characteristics: 'Windows Song-style Chinese serif', layer: 'system', platforms: ['win32'], roles: ['cjk-serif', 'latin-serif'] },
  { name: 'Helvetica Neue', aliases: ['HelveticaNeue'], language: 'Western', style: 'Sans-serif', characteristics: 'macOS system sans-serif', layer: 'system', platforms: ['darwin'], roles: ['latin-sans'] },
  { name: 'PingFang SC', aliases: ['PingFangSC'], language: 'Chinese + Western', style: 'Sans-serif', characteristics: 'macOS Simplified Chinese system sans-serif', layer: 'system', platforms: ['darwin'], roles: ['cjk-sans', 'latin-sans'] },
  { name: 'Hiragino Sans GB', aliases: ['HiraginoSansGB'], language: 'Chinese + Western', style: 'Sans-serif', characteristics: 'macOS Simplified Chinese humanist sans-serif', layer: 'system', platforms: ['darwin'], roles: ['cjk-sans', 'latin-sans'] },
  { name: 'Songti SC', aliases: ['SongtiSC'], language: 'Chinese + Western', style: 'Serif', characteristics: 'macOS Simplified Chinese Song serif', layer: 'system', platforms: ['darwin'], roles: ['cjk-serif', 'latin-serif'] },
  { name: 'Liberation Sans', aliases: ['LiberationSans'], language: 'Western', style: 'Sans-serif', characteristics: 'Linux metric-compatible Arial alternative', layer: 'system', platforms: ['linux'], roles: ['latin-sans'] },
  { name: 'Liberation Serif', aliases: ['LiberationSerif'], language: 'Western', style: 'Serif', characteristics: 'Linux metric-compatible Times alternative', layer: 'system', platforms: ['linux'], roles: ['latin-serif'] },
  { name: 'DejaVu Sans', aliases: ['DejaVuSans'], language: 'Multi-language', style: 'Sans-serif', characteristics: 'Widely available Linux sans-serif with broad glyph coverage', layer: 'system', platforms: ['linux'], roles: ['latin-sans', 'code'] },
  { name: 'DejaVu Serif', aliases: ['DejaVuSerif'], language: 'Multi-language', style: 'Serif', characteristics: 'Widely available Linux serif', layer: 'system', platforms: ['linux'], roles: ['latin-serif'] },
  { name: 'Noto Sans CJK SC', aliases: ['NotoSansCJKsc'], language: 'Chinese + Multi-language', style: 'Sans-serif', characteristics: 'Linux-oriented open CJK sans-serif', layer: 'system', platforms: ['linux'], roles: ['cjk-sans', 'latin-sans'] },
  { name: 'Noto Serif CJK SC', aliases: ['NotoSerifCJKsc'], language: 'Chinese + Multi-language', style: 'Serif', characteristics: 'Linux-oriented open CJK serif', layer: 'system', platforms: ['linux'], roles: ['cjk-serif', 'latin-serif'] },
  { name: 'Liter', language: 'English', style: 'Sans-serif', characteristics: 'Modern geometric, low contrast, balanced and rational', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['latin-sans', 'display'] },
  { name: 'HedvigLettersSans', aliases: ['Hedvig Letters Sans'], language: 'English', style: 'Sans-serif', characteristics: 'Slightly irregular with a distinctive brand character', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['latin-sans', 'display'] },
  { name: 'Oranienbaum', language: 'English', style: 'High-contrast serif', characteristics: 'Geometric, elegant and classical', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['latin-serif', 'display'] },
  { name: 'QuattrocentoSans', aliases: ['Quattrocento Sans'], language: 'English', style: 'Classical sans-serif', characteristics: 'Gentle, readable and sharp at small sizes', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['latin-sans'] },
  { name: 'SortsMillGoudy', aliases: ['Sorts Mill Goudy'], language: 'English', style: 'Serif', characteristics: 'Goudy Old Style revival with soft, legible serifs', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['latin-serif'] },
  { name: 'Unna', language: 'English', style: 'Neoclassical serif', characteristics: 'Pronounced vertical rhythm and elegant power', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['latin-serif', 'display'] },
  { name: 'Coda', language: 'English', style: 'Sans-serif', characteristics: 'Round, friendly and open', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['latin-sans', 'display'] },
  { name: 'Jersey15', aliases: ['Jersey 15'], language: 'English + Numbers', style: 'Pixel', characteristics: 'Sports jersey geometry with a strong grid', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['display'] },
  { name: 'Jersey20Charted', aliases: ['Jersey 20 Charted'], language: 'English + Numbers', style: 'Pixel', characteristics: 'Grid-textured sports number style', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['display'] },
  { name: 'MiSans', aliases: ['Mi Sans'], language: 'Chinese + Multi-language', style: 'Sans-serif', characteristics: 'Clean modern variable system font', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-sans', 'latin-sans', 'display'] },
  { name: 'Noto Sans SC', aliases: ['NotoSansSC'], language: 'Chinese + Multi-language', style: 'Sans-serif', characteristics: 'Neutral standardized Source Han Sans structure', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-sans', 'latin-sans'] },
  { name: 'siyuanSongti', aliases: ['Source Han Serif SC', 'Source Han Serif CN'], language: 'Chinese + Multi-language', style: 'Serif', characteristics: 'Refined Song structure with contrasting strokes', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-serif', 'latin-serif'] },
  { name: 'alimamadaoliti', language: 'Chinese', style: 'Clerical', characteristics: 'Knife-edge strokes with power and antiquity', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-serif', 'display'] },
  { name: 'alimamashuheiti', language: 'Chinese', style: 'Geometric sans-serif', characteristics: 'Orderly commercial geometry', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-sans', 'display'] },
  { name: 'zhankuwenyiti', language: 'Chinese', style: 'Handwritten', characteristics: 'Simple, fresh and lightly artistic', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-sans', 'display'] },
  { name: 'feibozhengdianti', language: 'Chinese', style: 'Brush', characteristics: 'Thick and powerful brush strokes', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-serif', 'display'] },
  { name: 'deyihei', language: 'Chinese', style: 'Sans-serif', characteristics: 'Thin slanted humanist geometry', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-sans', 'display'] },
  { name: 'jingpindianzhenTi', language: 'Chinese + Western', style: 'Pixel', characteristics: '9x9 retro-electronic bitmap style', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['display', 'code'] },
  { name: 'LXGW Bright', language: 'Chinese + Western', style: 'Song/Kai', characteristics: 'Gentle, clear and legible', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-serif', 'latin-serif', 'display'] },
  { name: 'ZCOOL KuaiLe', language: 'Chinese + Western', style: 'Display', characteristics: 'Lively, playful and youthful', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['display'] },
  { name: 'xiawuxinzhisong', language: 'Chinese', style: 'Serif', characteristics: 'Bright and elegant Mincho-derived structure', layer: 'custom', platforms: ALL_PLATFORMS, roles: ['cjk-serif', 'display'] },
])

const REGISTERED_BY_KEY = new Map<string, FontDescriptor>()
for (const font of FONT_REGISTRY) {
  for (const name of [font.name, ...(font.aliases ?? [])]) REGISTERED_BY_KEY.set(fontKey(name), font)
}
const REGISTERED_ALIASES = [...REGISTERED_BY_KEY.entries()].sort((a, b) => b[0].length - a[0].length)

export interface DiscoveredFont {
  name: string
  file: string
  sha256: string
  familyName: string
  postscriptName: string | null
  weight: string
  glyphCount: number
  supportsLatin: boolean
  supportsCjk: boolean
  codePoints: ReadonlySet<number>
}

interface FontFaceLike {
  familyName?: unknown
  postscriptName?: unknown
  subfamilyName?: unknown
  characterSet?: unknown
}

interface FontCollectionLike {
  fonts?: FontFaceLike[]
}

/** Normalises a family or PostScript name for comparison: case, spaces, underscores, and hyphens are ignored. */
export function fontKey(value: string): string {
  return value.toLocaleLowerCase().replace(/[\s_-]+/g, '')
}

function registeredFace(value: string): FontDescriptor | undefined {
  const key = fontKey(value)
  const exact = REGISTERED_BY_KEY.get(key)
  if (exact !== undefined) return exact
  for (const [alias, font] of REGISTERED_ALIASES) {
    if (!key.startsWith(alias)) continue
    const suffix = key.slice(alias.length)
    if (/^(?:(?:extra|ultra|semi|demi)?(?:light|bold)|thin|regular|book|medium|heavy|black|italic|oblique|w\d+)+$/u.test(suffix)) return font
  }
  return undefined
}

/** Weight/style suffix that may follow a family name, e.g. the "Heavy" in "思源黑体 CN Heavy". */
const FACE_SUFFIX = /^(?:(?:extra|ultra|semi|demi)?(?:light|bold)|thin|regular|book|medium|heavy|black|italic|oblique|w\d+)+$/u

/**
 * Normalised keys a family or face answers to: every raw name (family,
 * PostScript name, registry alias) plus the canonical registry name it maps to.
 */
export function fontNameKeys(...names: ReadonlyArray<string | null | undefined>): string[] {
  const keys = new Set<string>()
  for (const name of names) {
    if (name === null || name === undefined || name.length === 0) continue
    keys.add(fontKey(name))
    const registered = registeredFace(name)
    if (registered !== undefined) keys.add(fontKey(registered.name))
  }
  return [...keys]
}

function faceNameMatchesKey(faceKey: string, requestedKey: string): boolean {
  return faceKey === requestedKey
    || (requestedKey.length > faceKey.length && requestedKey.startsWith(faceKey) && FACE_SUFFIX.test(requestedKey.slice(faceKey.length)))
}

/**
 * Resolves a raw font name against a pool of accepted name keys. Exact matches
 * win over a match that only adds a trailing weight/style suffix; `undefined`
 * means nothing in the pool names it. This is the single matcher shared by
 * outline resolution and the HTML font whitelist.
 */
export function matchFontName(keys: Iterable<string>, name: string): string | undefined {
  const pool = [...keys]
  const requestedKeys = fontNameKeys(name)
  for (const requestedKey of requestedKeys) {
    if (pool.includes(requestedKey)) return requestedKey
  }
  let best: { key: string; suffixLength: number } | undefined
  for (const requestedKey of requestedKeys) {
    for (const key of pool) {
      if (requestedKey.length <= key.length || !requestedKey.startsWith(key)) continue
      const tail = requestedKey.slice(key.length)
      if (!FACE_SUFFIX.test(tail)) continue
      if (best === undefined || tail.length < best.suffixLength) best = { key, suffixLength: tail.length }
    }
  }
  return best?.key
}

/** True when any key in `keys` names `name` directly, by alias, or by weight/style suffix. */
export function fontNameMatches(keys: Iterable<string>, name: string): boolean {
  return matchFontName(keys, name) !== undefined
}

interface FontDirectoryScan {
  files: string[]
  /** Directory paths paired with their mtimes, so adding or removing a font invalidates the cache. */
  signature: string
}

async function scanFontDirectories(roots: readonly string[], maxFiles = 10_000): Promise<FontDirectoryScan> {
  const files: string[] = []
  const directories: string[] = []
  const queue = [...new Set(roots)]
  const visited = new Set<string>()
  while (queue.length > 0 && files.length < maxFiles) {
    const directory = queue.shift()!
    if (visited.has(directory)) continue
    visited.add(directory)
    let info
    try {
      info = await stat(directory)
    } catch {
      directories.push(`${directory}\tmissing`)
      continue
    }
    if (!info.isDirectory()) {
      directories.push(`${directory}\tnot-a-directory`)
      continue
    }
    directories.push(`${directory}\t${info.mtimeMs}`)
    let handle
    try {
      handle = await opendir(directory)
    } catch {
      continue
    }
    for await (const entry of handle) {
      const path = join(directory, entry.name)
      if (entry.isDirectory()) queue.push(path)
      else if (entry.isFile() && /^\.(?:ttf|otf|ttc)$/i.test(extname(entry.name))) files.push(path)
      if (files.length >= maxFiles) break
    }
  }
  directories.sort()
  return { files: files.sort(), signature: directories.join('\n') }
}

function faces(value: FontFaceLike | FontCollectionLike): FontFaceLike[] {
  return Array.isArray((value as FontCollectionLike).fonts) ? (value as FontCollectionLike).fonts! : [value as FontFaceLike]
}

interface FontDiscoveryCacheEntry {
  signature: string
  fonts: DiscoveredFont[]
}

/**
 * Directory mtimes change when a font is added to or removed from a folder, so
 * the scan signature is cheap to recompute and still notices a font change.
 * The cache keeps the expensive part — opening every file with fontkit and
 * hashing the registered faces — off repeated ppt_outline calls.
 */
const FONT_DISCOVERY_CACHE = new Map<string, FontDiscoveryCacheEntry>()
const FONT_DISCOVERY_CACHE_LIMIT = 8
let fontDiscoveryHits = 0
let fontDiscoveryMisses = 0

/** Drops every cached discovery result; tests and long-lived hosts call this to isolate scans. */
export function clearFontDiscoveryCache(): void {
  FONT_DISCOVERY_CACHE.clear()
  fontDiscoveryHits = 0
  fontDiscoveryMisses = 0
}

/** Cache counters, used by tests and diagnostics to prove a scan was reused or invalidated. */
export function fontDiscoveryCacheStats(): { hits: number; misses: number; entries: number } {
  return { hits: fontDiscoveryHits, misses: fontDiscoveryMisses, entries: FONT_DISCOVERY_CACHE.size }
}

export interface FontDiscoveryOptions {
  /** Replaces the platform's system font directories; tests use it to isolate the scan. */
  systemDirs?: readonly string[]
}

async function readRegisteredFonts(files: readonly string[]): Promise<DiscoveredFont[]> {
  const discovered: DiscoveredFont[] = []
  for (const file of files) {
    let opened: FontFaceLike | FontCollectionLike
    try {
      opened = await fontkit.open(file) as FontFaceLike | FontCollectionLike
    } catch {
      continue
    }
    let hash: string | undefined
    for (const face of faces(opened)) {
      const familyName = typeof face.familyName === 'string' ? face.familyName : ''
      const postscriptName = typeof face.postscriptName === 'string' ? face.postscriptName : null
      const registered = registeredFace(familyName)
        ?? (postscriptName === null ? undefined : registeredFace(postscriptName))
      if (registered === undefined) continue
      hash ??= createHash('sha256').update(await readFile(file)).digest('hex')
      const points = new Set(Array.isArray(face.characterSet) ? face.characterSet.filter((value): value is number => Number.isInteger(value)) : [])
      discovered.push({
        name: registered.name,
        file,
        sha256: hash,
        familyName,
        postscriptName,
        weight: typeof face.subfamilyName === 'string' ? face.subfamilyName : 'Regular',
        glyphCount: points.size,
        supportsLatin: [...'AaZz09'].every(character => points.has(character.codePointAt(0)!)),
        supportsCjk: points.has('中'.codePointAt(0)!) && points.has('文'.codePointAt(0)!),
        codePoints: points,
      })
    }
  }
  return discovered.sort((a, b) => a.name.localeCompare(b.name) || a.weight.localeCompare(b.weight) || a.file.localeCompare(b.file))
}

export async function discoverRegisteredFonts(
  extraDirs: readonly string[] = [],
  platform: SupportedFontPlatform = process.platform as SupportedFontPlatform,
  options: FontDiscoveryOptions = {},
): Promise<DiscoveredFont[]> {
  const roots = [...new Set([...(options.systemDirs ?? systemFontDirectories(platform)), ...extraDirs])]
  const scan = await scanFontDirectories(roots)
  const cacheKey = `${platform}\u0000${roots.join('\u0000')}`
  const cached = FONT_DISCOVERY_CACHE.get(cacheKey)
  if (cached !== undefined && cached.signature === scan.signature) {
    fontDiscoveryHits += 1
    return cached.fonts
  }
  fontDiscoveryMisses += 1
  const fonts = await readRegisteredFonts(scan.files)
  FONT_DISCOVERY_CACHE.set(cacheKey, { signature: scan.signature, fonts })
  if (FONT_DISCOVERY_CACHE.size > FONT_DISCOVERY_CACHE_LIMIT) {
    const oldest = FONT_DISCOVERY_CACHE.keys().next().value
    if (oldest !== undefined) FONT_DISCOVERY_CACHE.delete(oldest)
  }
  return fonts
}

export const FONT_FALLBACKS: Readonly<Record<string, readonly string[]>> = Object.freeze({
  Liter: ['HedvigLettersSans', 'QuattrocentoSans', 'Arial'],
  HedvigLettersSans: ['Liter', 'QuattrocentoSans', 'Arial'],
  MiSans: ['alimamashuheiti', 'Noto Sans SC'],
  'Noto Sans SC': ['MiSans', 'alimamashuheiti'],
  siyuanSongti: ['xiawuxinzhisong', 'LXGW Bright'],
  xiawuxinzhisong: ['siyuanSongti', 'LXGW Bright'],
})

const PLATFORM_ROLE_FALLBACKS: Readonly<Record<SupportedFontPlatform, Readonly<Record<FontRole, readonly string[]>>>> = Object.freeze({
  darwin: Object.freeze({
    'latin-sans': ['Arial', 'Helvetica Neue', 'PingFang SC', 'Liter', 'Noto Sans SC'],
    'latin-serif': ['Times New Roman', 'Songti SC', 'siyuanSongti'],
    'cjk-sans': ['PingFang SC', 'Hiragino Sans GB', 'Noto Sans SC', 'MiSans'],
    'cjk-serif': ['Songti SC', 'siyuanSongti', 'LXGW Bright'],
    display: ['Liter', 'PingFang SC', 'Arial', 'Noto Sans SC'],
    code: ['Arial', 'Helvetica Neue', 'PingFang SC', 'Noto Sans SC'],
  }),
  win32: Object.freeze({
    'latin-sans': ['Arial', 'Segoe UI', 'Microsoft YaHei', 'Liter', 'Noto Sans SC'],
    'latin-serif': ['Times New Roman', 'SimSun', 'siyuanSongti'],
    'cjk-sans': ['Microsoft YaHei', 'DengXian', 'Noto Sans SC', 'MiSans'],
    'cjk-serif': ['SimSun', 'siyuanSongti', 'LXGW Bright'],
    display: ['Liter', 'Microsoft YaHei', 'Arial', 'Noto Sans SC'],
    code: ['Arial', 'Segoe UI', 'Microsoft YaHei', 'Noto Sans SC'],
  }),
  linux: Object.freeze({
    'latin-sans': ['Liberation Sans', 'DejaVu Sans', 'Arial', 'Liter', 'Noto Sans SC'],
    'latin-serif': ['Liberation Serif', 'DejaVu Serif', 'Times New Roman', 'Noto Serif CJK SC'],
    'cjk-sans': ['Noto Sans CJK SC', 'Noto Sans SC', 'MiSans'],
    'cjk-serif': ['Noto Serif CJK SC', 'siyuanSongti', 'LXGW Bright'],
    display: ['Liberation Sans', 'DejaVu Sans', 'Noto Sans CJK SC', 'Noto Sans SC'],
    code: ['DejaVu Sans', 'Liberation Sans', 'Noto Sans CJK SC'],
  }),
})

function supportedPlatform(platform: NodeJS.Platform): SupportedFontPlatform {
  return platform === 'win32' || platform === 'linux' ? platform : 'darwin'
}

function containsCjk(text: string): boolean {
  for (const character of text) {
    const point = character.codePointAt(0)!
    if ((point >= CJK_FIRST && point <= CJK_LAST) || (point >= 0xf900 && point <= 0xfaff)) return true
  }
  return false
}

function semanticRole(font: FontDescriptor, text: string): FontRole {
  const serif = font.roles.includes('latin-serif') || font.roles.includes('cjk-serif')
  if (containsCjk(text)) return serif ? 'cjk-serif' : 'cjk-sans'
  if (font.roles.includes('code')) return 'code'
  if (font.roles.includes('display') && !font.roles.includes('latin-sans') && !font.roles.includes('latin-serif')) return 'display'
  return serif ? 'latin-serif' : 'latin-sans'
}

/**
 * Adapts the machine-wide font inventory onto the shape the outline resolver
 * already understands, so a deck may name any font that is actually installed
 * instead of only the families in the built-in registry. Coverage is rebuilt
 * from the face flags: a code point enters the set only when the face claims the
 * script covering it, which keeps `supportsText` meaningful without re-reading
 * every glyph table of every installed font. Pass `wanted` to restrict the
 * conversion to the families a deck actually names; the wanted names are raw
 * family names as authored, so both sides go through `fontKey` before they are
 * compared (the family, PostScript name, and registered alias of each face).
 */
export function installedFontsAsDiscovered(
  faces: readonly InstalledFontFace[],
  wanted?: ReadonlySet<string>,
): DiscoveredFont[] {
  const wantedNames = wanted === undefined ? undefined : [...wanted]
  const discovered: DiscoveredFont[] = []
  for (const face of faces) {
    if (wantedNames !== undefined) {
      const faceKeys = fontNameKeys(face.family, face.postscriptName)
      if (!wantedNames.some(name => fontNameMatches(faceKeys, name))) continue
    }
    const codePoints = new Set<number>()
    if (face.supportsLatin) for (let point = 0x20; point <= 0x7e; point += 1) codePoints.add(point)
    if (face.supportsCjk) for (let point = CJK_FIRST; point <= CJK_LAST; point += 1) codePoints.add(point)
    discovered.push({
      name: face.family,
      file: face.file,
      sha256: face.sha256,
      familyName: face.family,
      postscriptName: face.postscriptName,
      weight: face.subfamily,
      glyphCount: face.glyphCount,
      supportsLatin: face.supportsLatin,
      supportsCjk: face.supportsCjk,
      codePoints,
    })
  }
  return discovered
}

export function registeredFont(name: string): FontDescriptor | undefined {
  return REGISTERED_BY_KEY.get(fontKey(name))
}

export function fontFallbackCandidates(
  name: string,
  text: string,
  platform: NodeJS.Platform = process.platform,
): readonly string[] {
  const requested = registeredFont(name)
  if (requested === undefined) throw new PptError('PPT_OUTLINE_INVALID', `font is not registered: ${name}`)
  const role = semanticRole(requested, text)
  return [...new Set([requested.name, ...(FONT_FALLBACKS[requested.name] ?? []), ...PLATFORM_ROLE_FALLBACKS[supportedPlatform(platform)][role]])]
}

export function supportsText(font: DiscoveredFont, text: string): boolean {
  for (const character of text) {
    const point = character.codePointAt(0)!
    if (!/\s/u.test(character) && !font.codePoints.has(point)) return false
  }
  return true
}

export interface ResolvedFont {
  requested: string
  resolved: DiscoveredFont
  fallback: boolean
  warning?: string
}

const WEIGHT_LABELS: ReadonlyArray<readonly [string, number]> = [
  ['extralight', 200], ['ultralight', 200], ['semibold', 600], ['demibold', 600],
  ['extrabold', 800], ['ultrabold', 800], ['hairline', 100], ['regular', 400],
  ['normal', 400], ['medium', 500], ['roman', 400], ['black', 900], ['heavy', 900],
  ['light', 300], ['book', 400], ['thin', 100], ['bold', 700],
]

/**
 * Approximates the OS/2 weight of a subfamily label such as "SemiBold Italic" so
 * faces of one installed family can be ranked without re-reading their files.
 * Unknown labels are treated as Regular, matching the font-file default.
 */
function subfamilyWeight(weight: string): { weight: number; italic: boolean } {
  const compact = weight.toLocaleLowerCase().replace(/[\s_-]+/gu, '')
  const italic = /italic|oblique/u.test(compact)
  const upright = compact.replace(/italic|oblique/gu, '')
  const found = WEIGHT_LABELS.find(([label]) => upright.includes(label))
  const numeric = /w(\d{3})/u.exec(upright)?.[1]
  return { weight: found?.[1] ?? (numeric === undefined ? 400 : Number(numeric)), italic }
}

interface DiscoveredNameMatch {
  font: DiscoveredFont
  /** Empty for a direct family match; otherwise the weight/style suffix the request appended. */
  suffix: string
}

/**
 * Picks the face that covers the text and sits closest to the requested weight.
 * A plain family request prefers Regular (400); a request such as "Acme Heavy"
 * prefers the Heavy face. Italic mismatches lose to upright faces.
 */
function selectDiscoveredFont(matches: readonly DiscoveredNameMatch[], text: string): DiscoveredFont | undefined {
  const wanted = (suffix: string): { weight: number; italic: boolean } =>
    suffix === '' ? { weight: 400, italic: false } : subfamilyWeight(suffix)
  const distance = (font: DiscoveredFont, target: { weight: number; italic: boolean }): number => {
    const parsed = subfamilyWeight(font.weight)
    return Math.abs(parsed.weight - target.weight) + (parsed.italic === target.italic ? 0 : 500)
  }
  return [...matches]
    .filter(match => supportsText(match.font, text))
    .sort((a, b) => distance(a.font, wanted(a.suffix)) - distance(b.font, wanted(b.suffix))
      || (a.suffix === '' ? 0 : 1) - (b.suffix === '' ? 0 : 1)
      || subfamilyWeight(a.font.weight).weight - subfamilyWeight(b.font.weight).weight
      || a.font.weight.localeCompare(b.font.weight)
      || a.font.file.localeCompare(b.font.file))[0]?.font
}

/** Normalised names a discovered face answers to, including its registered alias. */
function discoveredFontKeys(font: DiscoveredFont): string[] {
  return fontNameKeys(font.name, font.familyName, font.postscriptName)
}

function discoveredFontsNamed(discovered: readonly DiscoveredFont[], name: string): DiscoveredNameMatch[] {
  const requestedKeys = new Set(fontNameKeys(name))
  const exact: DiscoveredNameMatch[] = []
  const suffixed: DiscoveredNameMatch[] = []
  for (const font of discovered) {
    const fontKeys = discoveredFontKeys(font)
    if ([...requestedKeys].some(key => fontKeys.includes(key))) {
      exact.push({ font, suffix: '' })
      continue
    }
    let suffix: string | undefined
    for (const key of requestedKeys) {
      for (const fontName of fontKeys) {
        if (key.length <= fontName.length || !key.startsWith(fontName)) continue
        const tail = key.slice(fontName.length)
        if (FACE_SUFFIX.test(tail) && (suffix === undefined || tail.length < suffix.length)) suffix = tail
      }
    }
    if (suffix !== undefined) suffixed.push({ font, suffix })
  }
  return exact.length > 0 ? exact : suffixed
}

/**
 * A font name this build does not know about — for example a deck authored
 * against a newer registry than the one the running host has loaded — must not
 * abort the whole pipeline. Fall back in registry order so the outcome stays
 * deterministic, and leave a warning the caller can surface.
 */
function resolveUnregisteredFont(
  name: string,
  text: string,
  discovered: readonly DiscoveredFont[],
  platform: NodeJS.Platform,
): ResolvedFont {
  // A deck may name any family installed on this machine. When the inventory
  // already holds the requested family, use it directly instead of treating the
  // name as a stale registry entry and replacing it with a fallback.
  const installed = selectDiscoveredFont(discoveredFontsNamed(discovered, name), text)
  if (installed !== undefined) {
    return { requested: name, resolved: installed, fallback: false }
  }
  const supported = supportedPlatform(platform)
  for (const candidate of FONT_REGISTRY) {
    if (!candidate.platforms.includes(supported)) continue
    const font = selectDiscoveredFont(discoveredFontsNamed(discovered, candidate.name), text)
    if (font !== undefined) {
      return {
        requested: name,
        resolved: font,
        fallback: true,
        warning: `font ${name} is not registered in this build; replaced with ${supported} fallback ${candidate.name}`,
      }
    }
  }
  throw new PptError('PPT_DEPENDENCY_MISSING', `no installed approved font covers the requested text for ${name}`, {
    details: { requested: name, platform: supported },
  })
}

export function resolveRegisteredFont(
  name: string,
  text: string,
  discovered: readonly DiscoveredFont[],
  platform: NodeJS.Platform = process.platform,
): ResolvedFont {
  const requested = registeredFont(name)
  if (requested === undefined) return resolveUnregisteredFont(name, text, discovered, platform)
  const candidates = fontFallbackCandidates(requested.name, text, platform)
  for (const candidate of candidates) {
    const font = selectDiscoveredFont(discoveredFontsNamed(discovered, candidate), text)
    if (font !== undefined) {
      return {
        requested: name,
        resolved: font,
        fallback: candidate !== requested.name,
        ...(candidate === requested.name ? {} : { warning: `font ${requested.name} was replaced with installed ${supportedPlatform(platform)} fallback ${candidate}` }),
      }
    }
  }
  throw new PptError('PPT_DEPENDENCY_MISSING', `no installed approved font covers the requested text for ${requested.name}`, {
    details: { requested: requested.name, platform: supportedPlatform(platform), candidates },
  })
}

export interface FontAvailabilitySummary {
  scope: 'approved_registry'
  platform: SupportedFontPlatform
  registryFamilies: number
  availableFamilies: number
  availableFaces: number
  layers: Record<FontLayer, { registered: number; available: number; families: string[] }>
  roles: Record<FontRole, { available: boolean; families: string[] }>
}

export function summarizeFontAvailability(
  discovered: readonly DiscoveredFont[],
  platform: NodeJS.Platform = process.platform,
): FontAvailabilitySummary {
  const currentPlatform = supportedPlatform(platform)
  const availableNames = new Set(discovered.map(font => font.name))
  const layers = Object.fromEntries(FONT_LAYERS.map(layer => {
    const registered = FONT_REGISTRY.filter(font => font.layer === layer)
    const families = registered.filter(font => availableNames.has(font.name)).map(font => font.name).sort()
    return [layer, { registered: registered.length, available: families.length, families }]
  })) as FontAvailabilitySummary['layers']
  const roles = Object.fromEntries(FONT_ROLES.map(role => {
    const candidates = new Set([
      ...PLATFORM_ROLE_FALLBACKS[currentPlatform][role],
      ...FONT_REGISTRY.filter(font => font.roles.includes(role)).map(font => font.name),
    ])
    const families = [...candidates].filter(name => availableNames.has(name)).sort()
    return [role, { available: families.length > 0, families }]
  })) as FontAvailabilitySummary['roles']
  return {
    scope: 'approved_registry', platform: currentPlatform, registryFamilies: FONT_REGISTRY.length,
    availableFamilies: availableNames.size, availableFaces: discovered.length, layers, roles,
  }
}

export interface FontCatalogOptions {
  text?: string
  role?: FontRole | 'all'
  layer?: FontLayer | 'all'
  includeUnavailable?: boolean
  platform?: NodeJS.Platform
}

export interface FontCatalogEntry {
  name: string
  layer: FontLayer
  platforms: SupportedFontPlatform[]
  roles: FontRole[]
  recommended_for: FontRole[]
  language: string
  style: string
  characteristics: string
  installed: boolean
  weights: string[]
  supports_latin: boolean
  supports_cjk: boolean
  covers_text?: boolean
}

export interface FontCatalog {
  scope: 'approved_registry'
  scope_note: string
  platform: SupportedFontPlatform
  registry_families: number
  available_families: number
  available_faces: number
  returned_families: number
  filters: {
    role: FontRole | 'all'
    layer: FontLayer | 'all'
    include_unavailable: boolean
    text?: string
  }
  recommendations: Record<FontRole, string[]>
  fonts: FontCatalogEntry[]
  warnings: string[]
}

export function fontRecommendations(
  discovered: readonly DiscoveredFont[],
  platform: NodeJS.Platform = process.platform,
  text?: string,
): Record<FontRole, string[]> {
  const currentPlatform = supportedPlatform(platform)
  const available = new Set(discovered.map(font => font.name))
  return Object.fromEntries(FONT_ROLES.map(role => {
    const candidates = [...new Set([
      ...PLATFORM_ROLE_FALLBACKS[currentPlatform][role],
      ...FONT_REGISTRY.filter(font => font.roles.includes(role)).map(font => font.name),
    ])]
    const matching = candidates.filter(name => available.has(name) && (
      text === undefined || discovered.some(font => font.name === name && supportsText(font, text))
    ))
    return [role, matching]
  })) as Record<FontRole, string[]>
}

export function buildFontCatalog(
  discovered: readonly DiscoveredFont[],
  options: FontCatalogOptions = {},
): FontCatalog {
  const platform = supportedPlatform(options.platform ?? process.platform)
  const role = options.role ?? 'all'
  const layer = options.layer ?? 'all'
  const includeUnavailable = options.includeUnavailable ?? false
  const text = options.text
  const availability = summarizeFontAvailability(discovered, platform)
  const recommendations = fontRecommendations(discovered, platform, text)
  const entries = FONT_REGISTRY.map((descriptor): FontCatalogEntry => {
    const faces = discovered.filter(font => font.name === descriptor.name)
    const installed = faces.length > 0
    const coversText = text === undefined ? undefined : faces.some(font => supportsText(font, text))
    const recommendedFor = FONT_ROLES.filter(candidate => recommendations[candidate].includes(descriptor.name))
    return {
      name: descriptor.name, layer: descriptor.layer, platforms: [...descriptor.platforms], roles: [...descriptor.roles],
      recommended_for: recommendedFor, language: descriptor.language, style: descriptor.style,
      characteristics: descriptor.characteristics, installed,
      weights: [...new Set(faces.map(font => font.weight))].sort(),
      supports_latin: faces.some(font => font.supportsLatin), supports_cjk: faces.some(font => font.supportsCjk),
      ...(coversText === undefined ? {} : { covers_text: coversText }),
    }
  }).filter(font => {
    if (!includeUnavailable && !font.installed) return false
    if (!includeUnavailable && text !== undefined && font.covers_text !== true) return false
    if (layer !== 'all' && font.layer !== layer) return false
    if (role !== 'all' && !font.roles.includes(role) && !font.recommended_for.includes(role)) return false
    return true
  })
  const warnings: string[] = []
  if (entries.length === 0) warnings.push('No approved font matches the requested filters on this host.')
  if (role !== 'all' && recommendations[role].length === 0) warnings.push(`No installed approved ${role} font covers the requested text.`)
  return {
    scope: 'approved_registry',
    scope_note: 'This is the installed subset of the plugin approved registry, not the host-wide font inventory.',
    platform, registry_families: availability.registryFamilies, available_families: availability.availableFamilies,
    available_faces: availability.availableFaces, returned_families: entries.length,
    filters: { role, layer, include_unavailable: includeUnavailable, ...(text === undefined ? {} : { text }) },
    recommendations, fonts: entries, warnings,
  }
}
