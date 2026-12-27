import { randomUUID } from 'node:crypto'
import { readFile, rm } from 'node:fs/promises'
import { dirname, isAbsolute, join } from 'node:path'
import { atomicWriteJson, atomicWriteText } from './atomic.ts'
import { ART_ROLES, artDirectionFindings, type ArtDirection, type DesignFinding, validateArtDirection } from './art-direction.ts'
import type { BrowserRuntime } from './browser.ts'
import { designRuleFindings } from './design-rules.ts'
import { describeIssues, PptError, throwIfAborted } from './errors.ts'
import { listInstalledFontFamilies } from './font-files.ts'
import { FONT_REGISTRY, fontKey, fontNameKeys, fontNameMatches, matchFontName, registeredFont } from './fonts.ts'
import { validatePptOutline } from './outline.ts'
import { isPathInside, resolveWorkspacePath, workspaceRelative } from './paths.ts'
import type { SessionOwner } from './session-resources.ts'

const LEAF_KINDS = new Set(['text', 'image', 'shape', 'svg', 'table'])
/** `NodeFilter.SHOW_TEXT`, inlined so the walker call does not depend on the DOM library's globals. */
const SHOW_TEXT = 4
const BLOCKED_ELEMENTS = new Set(['SCRIPT', 'IFRAME', 'OBJECT', 'EMBED', 'FORM', 'INPUT', 'TEXTAREA', 'SELECT', 'VIDEO', 'AUDIO', 'CANVAS', 'FOREIGNOBJECT'])
const ALLOWED_CSS_PREFIXES = [
  'width', 'height', 'min-', 'max-', 'box-sizing', 'position', 'top', 'right', 'bottom', 'left', 'display',
  'flex', 'grid', 'gap', 'row-gap', 'column-gap', 'align-', 'justify-', 'place-', 'order', 'margin', 'padding',
  'font', 'line-height', 'letter-spacing', 'text-', 'white-space', 'word-break', 'overflow', 'color', 'background',
  'border', 'border-radius', 'opacity', 'z-index', 'object-fit', 'object-position', 'list-style', 'vertical-align',
  'transform', 'transform-origin',
]
// `transform` is deliberately not blocked: a pure rotate on a text leaf is a
// supported poster move. The browser pass rejects scale, skew, translate and
// ancestor transforms, because only pure leaf rotation survives into PPTX.
const BLOCKED_CSS = /(?:^|[;{])\s*(?:filter|animation|transition|clip-path|mask|mix-blend-mode|perspective|backdrop-filter|box-shadow)\s*:/imu
const REMOTE_RESOURCE = /(?:url\s*\(\s*['"]?\s*(?:https?:|data:|javascript:|file:)|@import\b)/iu

export interface HtmlCreateResult {
  html_path: string
  page_count: number
  preview_paths: string[]
  fonts: string[]
  external_resources: 'none'
  warnings: string[]
  unsupported_css: string[]
  design_status: 'directed' | 'legacy'
  design_findings: DesignFinding[]
  design_validation_path: string
}

function cssProperties(css: string): string[] {
  const result = new Set<string>()
  for (const match of css.matchAll(/(?:^|[;{])\s*([a-z-]+)\s*:/gimu)) result.add(match[1]!.toLowerCase())
  return [...result]
}

function localReference(value: string): boolean {
  if (value.trim().length === 0 || value.includes('\0') || value.includes('\\') || isAbsolute(value)) return false
  try { new URL(value); return false } catch { /* Relative reference. */ }
  return value.split('/').every(segment => segment !== '..' && segment !== '.')
}

export const PPT_HTML_MAX_BYTES = 5 * 1024 * 1024

export interface DeckHtmlValidation {
  fonts: string[]
  primaryFonts: string[]
  unsupported: string[]
  designFindings: DesignFinding[]
  /** Approved registry families plus every installed family the validator accepts. */
  allowedFonts: string[]
  /** Families actually installed on this machine, including canonical registry names. */
  installedFonts: string[]
  /** Normalised keys of every installed face name (family, PostScript, alias) the primary-font check accepts. */
  installedFontKeys: string[]
  /** Normalised name key to canonical family key lookup covering the registry and installed inventory. */
  fontFamilyIndex: ReadonlyMap<string, string>
}

export async function validateDeckHtmlSource(
  workspace: string,
  artifactRoot: string,
  html: string,
  outlineLength: number,
  designPlan?: ArtDirection,
  strictDesign = false,
  fontDirs?: readonly string[],
): Promise<DeckHtmlValidation> {
  if (Buffer.byteLength(html) > PPT_HTML_MAX_BYTES) throw new PptError('PPT_RESOURCE_LIMIT', 'HTML source exceeds 5 MiB')
  // Loaded on demand: the DOM implementation is a large module graph and this is
  // the only consumer, so the plugin entry must not pull it during host startup.
  const { Window } = await import('happy-dom')
  const domWindow = new Window()
  domWindow.document.write(html)
  // happy-dom types its element queries by tag-name map and rejects the standard
  // `querySelectorAll<HTMLElement>` generics; the runtime document is a standard DOM.
  const document = domWindow.document as unknown as Document
  const issues: string[] = []
  const unsupported = new Set<string>()
  // Registry families answer to their canonical names, aliases, and weight/style
  // suffixes; every key maps back to one canonical family key so the HTML
  // whitelist and the outline/design-plan comparisons share one normalisation.
  const registryIndex = new Map<string, string>()
  for (const font of FONT_REGISTRY) {
    const canonical = fontKey(font.name)
    for (const key of fontNameKeys(font.name, ...(font.aliases ?? []))) registryIndex.set(key, canonical)
  }
  const registryFontKeys = [...registryIndex.keys()]
  const usedFonts = new Set<string>()
  const primaryFonts = new Set<string>()
  const designFindings = designPlan === undefined ? [] : artDirectionFindings(designPlan)
  for (const element of document.querySelectorAll('*')) {
    if (BLOCKED_ELEMENTS.has(element.tagName)) issues.push(`blocked element: ${element.tagName.toLowerCase()}`)
    for (const attribute of [...element.attributes]) {
      if (/^on/iu.test(attribute.name)) issues.push(`event handler attribute is blocked: ${attribute.name}`)
      if (['src', 'href', 'xlink:href'].includes(attribute.name) && attribute.value.trim().length > 0) {
        if (!localReference(attribute.value)) issues.push(`non-local resource is blocked: ${attribute.value.slice(0, 120)}`)
      }
    }
  }
  // Each block is terminated before the join: an inline `style` attribute may
  // end without a semicolon, and a `font-family` there would otherwise swallow
  // the first declaration of the next attribute when the CSS is concatenated.
  const css = [
    ...[...document.querySelectorAll('style')].map(style => style.textContent ?? ''),
    ...[...document.querySelectorAll<HTMLElement>('[style]')].map(element => element.getAttribute('style') ?? ''),
  ].map(block => `${block};`).join('\n')
  if (REMOTE_RESOURCE.test(css)) issues.push('CSS contains a remote, data, script, or file resource')
  if (BLOCKED_CSS.test(css)) issues.push('CSS contains an unsupported effects or animation property')
  for (const property of cssProperties(css)) {
    if (!ALLOWED_CSS_PREFIXES.some(prefix => prefix.endsWith('-') ? property.startsWith(prefix) : property === prefix || property.startsWith(`${prefix}-`))) unsupported.add(property)
  }
  if (unsupported.size > 0) issues.push(`unsupported CSS properties: ${[...unsupported].sort().join(', ')}`)
  for (const match of css.matchAll(/font-family\s*:\s*([^;}{]+)/gimu)) {
    const families = match[1]!.split(',').map(value => value.trim().replace(/^['"]|['"]$/g, '')).filter(Boolean)
    if (families[0] !== undefined) primaryFonts.add(families[0])
    for (const family of families) usedFonts.add(family)
  }
  // Installed families are allowed alongside the approved registry. The
  // machine-wide inventory is only scanned when a declared family is outside the
  // registry, or when the caller needs the installed set for the primary-font
  // check; registry-only decks never pay for a host font scan.
  const needsInventory = fontDirs !== undefined || [...usedFonts].some(family => !fontNameMatches(registryFontKeys, family))
  const installed = needsInventory ? await listInstalledFontFamilies(fontDirs ?? []) : []
  const installedKeys = fontNameKeys(...installed.flatMap(entry => [entry.family, entry.postscriptName]))
  const fontFamilyIndex = new Map(registryIndex)
  for (const entry of installed) {
    const registeredKey = matchFontName(registryIndex.keys(), entry.family)
      ?? (entry.postscriptName === null ? undefined : matchFontName(registryIndex.keys(), entry.postscriptName))
    const canonical = registeredKey === undefined ? fontKey(entry.family) : registryIndex.get(registeredKey)!
    for (const key of fontNameKeys(entry.family, entry.postscriptName)) {
      if (!fontFamilyIndex.has(key)) fontFamilyIndex.set(key, canonical)
    }
  }
  const canonicalFamilyKey = (name: string): string => {
    const key = matchFontName(fontFamilyIndex.keys(), name)
    return key === undefined ? fontKey(name) : fontFamilyIndex.get(key)!
  }
  const installedNames = new Set<string>()
  for (const entry of installed) {
    installedNames.add(entry.family)
    for (const name of [entry.family, entry.postscriptName]) {
      if (name === null) continue
      const registered = registeredFont(name)
      if (registered !== undefined) installedNames.add(registered.name)
    }
  }
  const allowedFontKeys = [...new Set([...registryFontKeys, ...installedKeys])]
  for (const family of usedFonts) {
    if (!fontNameMatches(allowedFontKeys, family)) issues.push(`unauthorized font: ${family}`)
  }

  const slides = [...document.querySelectorAll<HTMLElement>('.ppt-slide[data-page]')]
  if (slides.length !== outlineLength) issues.push(`expected ${outlineLength} .ppt-slide elements, found ${slides.length}`)
  const ids = new Set<string>()
  slides.forEach((slide, index) => {
    if (slide.dataset.page !== String(index + 1)) issues.push(`slide ${index + 1} has non-contiguous data-page`)
    const planned = designPlan?.slides[index]
    if (planned !== undefined) {
      if (slide.dataset.artComposition !== planned.composition) issues.push(`page ${index + 1} data-art-composition must be ${planned.composition}`)
      if (slide.dataset.artDensity !== planned.density) issues.push(`page ${index + 1} data-art-density must be ${planned.density}`)
      if (slide.dataset.artBackground !== planned.background_role) issues.push(`page ${index + 1} data-art-background must be ${planned.background_role}`)
      const roleElements = [...slide.querySelectorAll<HTMLElement>('[data-art-role]')]
      for (const element of roleElements) {
        if (!(ART_ROLES as readonly string[]).includes(element.dataset.artRole ?? '')) issues.push(`page ${index + 1} has invalid data-art-role: ${element.dataset.artRole ?? ''}`)
      }
      const anchors = roleElements.filter(element => element.dataset.artRole === 'visual-anchor')
      if (planned.visual_anchor.kind === 'none' && anchors.length !== 0) issues.push(`page ${index + 1} declares no visual anchor but HTML contains ${anchors.length}`)
      if (planned.visual_anchor.kind !== 'none' && anchors.length !== 1) issues.push(`page ${index + 1} requires exactly one visual-anchor, found ${anchors.length}`)
      const frames = roleElements.filter(element => element.dataset.artRole === 'frame').length
      if (planned.frame_policy === 'none' && frames > 0) issues.push(`page ${index + 1} frame_policy=none but HTML contains frames`)
      if (planned.frame_policy === 'single' && frames > 1) issues.push(`page ${index + 1} frame_policy=single but HTML contains ${frames} frames`)
      if (planned.frame_policy === 'grouped' && frames < 2) {
        designFindings.push({ code: 'ART_GROUPED_FRAMES_NOT_REALIZED', severity: 'warning', message: 'grouped frame policy is not visibly realized', page: index + 1 })
      }
    }
    const walker = document.createTreeWalker(slide, SHOW_TEXT)
    for (let node = walker.nextNode(); node !== null; node = walker.nextNode()) {
      if ((node.textContent ?? '').trim().length > 0 && node.parentElement?.closest('[data-ppt-id][data-ppt-kind]') === null) {
        issues.push(`page ${index + 1} contains visible text outside a convertible leaf`)
        break
      }
    }
    for (const leaf of slide.querySelectorAll<HTMLElement>('[data-ppt-id], [data-ppt-kind]')) {
      const id = leaf.dataset.pptId
      const kind = leaf.dataset.pptKind
      if (id === undefined || !/^[A-Za-z][A-Za-z0-9_.-]{0,79}$/u.test(id)) issues.push(`page ${index + 1} has invalid or missing data-ppt-id`)
      else if (ids.has(id)) issues.push(`duplicate data-ppt-id: ${id}`)
      else ids.add(id)
      if (kind === undefined || !LEAF_KINDS.has(kind)) issues.push(`page ${index + 1} has invalid or missing data-ppt-kind`)
      if (leaf.querySelector('[data-ppt-id][data-ppt-kind]') !== null) issues.push(`${id ?? 'unknown'} is not a leaf`)
      if (kind === 'image' && leaf.tagName !== 'IMG') issues.push(`${id ?? 'unknown'} kind=image must be an img`)
      if (kind === 'svg' && leaf.tagName !== 'svg') issues.push(`${id ?? 'unknown'} kind=svg must be an svg`)
      if (kind === 'table' && leaf.tagName !== 'TABLE') issues.push(`${id ?? 'unknown'} kind=table must be a table`)
      const z = leaf.dataset.pptZ
      if (z !== undefined && (!/^-?\d+$/u.test(z) || Math.abs(Number(z)) > 10_000)) issues.push(`${id ?? 'unknown'} has invalid data-ppt-z`)
    }
  })
  if (designPlan !== undefined) {
    const plannedFonts = new Set(Object.values(designPlan.typography).map(role => role.family))
    const usedFamilyKeys = new Set([...usedFonts].map(canonicalFamilyKey))
    for (const family of plannedFonts) {
      if (!usedFamilyKeys.has(canonicalFamilyKey(family))) designFindings.push({ code: 'ART_FONT_ROLE_UNUSED', severity: 'warning', message: `planned font family ${family} is not declared in HTML CSS` })
    }
    if (strictDesign) {
      for (const finding of designFindings) if (finding.severity === 'warning') issues.push(`${finding.code}${finding.page === undefined ? '' : ` page ${finding.page}`}: ${finding.message}`)
    }
  }
  const assetReferences = new Set<string>()
  for (const element of document.querySelectorAll<HTMLElement>('img[src], svg image[href], svg image[xlink\\:href]')) {
    assetReferences.add(element.getAttribute('src') ?? element.getAttribute('href') ?? element.getAttribute('xlink:href') ?? '')
  }
  for (const match of css.matchAll(/url\s*\(\s*['"]?([^'")]+)['"]?\s*\)/gimu)) assetReferences.add(match[1]!.trim())
  for (const ref of assetReferences) {
    if (!localReference(ref)) continue
    try {
      const path = await resolveWorkspacePath(workspace, join(artifactRoot, ref), { mustExist: true, kind: 'file' })
      if (!isPathInside(artifactRoot, path)) issues.push(`asset leaves artifact directory: ${ref}`)
    } catch {
      issues.push(`missing or invalid local asset: ${ref}`)
    }
  }
  domWindow.close()
  if (issues.length > 0) {
    throw new PptError('HTML_CREATE_VALIDATION_FAILED', `HTML static validation failed: ${describeIssues(issues)}`, { details: { issues } })
  }
  return {
    fonts: [...usedFonts].sort(), primaryFonts: [...primaryFonts].sort(), unsupported: [...unsupported].sort(), designFindings,
    allowedFonts: [...new Set([...FONT_REGISTRY.map(font => font.name), ...installed.map(entry => entry.family)])].sort(),
    installedFonts: [...installedNames].sort(),
    installedFontKeys: [...new Set(installedKeys)].sort(),
    fontFamilyIndex,
  }
}

export async function createHtmlDeck(
  browser: BrowserRuntime,
  owner: SessionOwner,
  workspace: string,
  outlinePathInput: string,
  html: string,
  signal?: AbortSignal,
  designPlanPathInput?: string,
  strictDesign = false,
  fontDirs?: readonly string[],
): Promise<HtmlCreateResult> {
  throwIfAborted(signal)
  const outlinePath = await resolveWorkspacePath(workspace, outlinePathInput, { mustExist: true, kind: 'file' })
  const artifactRoot = dirname(outlinePath)
  const outline = validatePptOutline(JSON.parse(await readFile(outlinePath, 'utf8')))
  let designPlan: ArtDirection | undefined
  const planInput = designPlanPathInput ?? join(artifactRoot, 'design-plan.json')
  const planPath = await resolveWorkspacePath(workspace, planInput)
  if (dirname(planPath) !== artifactRoot) throw new PptError('HTML_CREATE_INPUT_INVALID', 'design plan must be in the same artifact directory as outline.json')
  try {
    designPlan = validateArtDirection(JSON.parse(await readFile(planPath, 'utf8')), outline.length)
  } catch (error) {
    if (designPlanPathInput !== undefined || (error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
  }
  if (outline.some(slide => slide.content.some(item => item.kind === 'chart' && item.data_ref === undefined && !slide.content.some(other => other.kind === 'data')))) {
    throw new PptError('HTML_CREATE_INPUT_INVALID', 'outline still contains a chart with explicitly pending data')
  }
  // deck.html is this function's own deterministic output, so a repeated call
  // replaces it instead of refusing. Iterating on a deck otherwise needs a
  // manual delete between every HTML edit. The PPTX side keeps its guard
  // because that artifact can be hand-edited after it is written.
  const output = join(artifactRoot, 'deck.html')
  const validation = await validateDeckHtmlSource(workspace, artifactRoot, html, outline.length, designPlan, strictDesign, fontDirs)
  if (fontDirs !== undefined) {
    const unavailable = validation.primaryFonts.filter(font => !fontNameMatches(validation.installedFontKeys, font))
    if (unavailable.length > 0) {
      throw new PptError('PPT_DEPENDENCY_MISSING', 'HTML declares a primary font that is not installed on this machine', {
        details: { unavailable, available: [...validation.installedFonts].sort(), scope: 'installed' },
      })
    }
  }
  const temporary = join(artifactRoot, `.deck.${process.pid}.${randomUUID()}.html`)
  const previewDirectory = join(artifactRoot, 'preview')
  try {
    await atomicWriteText(temporary, html, { signal })
    const rendered = await browser.renderHtmlPreview(
      owner, workspace, temporary, previewDirectory, outline.length,
      [...new Set([...validation.allowedFonts, ...validation.fonts])], signal,
    )
    // The rendered measurements feed the Refactoring UI audit in every mode:
    // design laws apply to legacy decks too, only the Art Direction evidence is
    // directed-only. The pure rules live in `design-rules.ts`.
    validation.designFindings.push(...designRuleFindings(rendered.designPages.map(page => page.sample)))
    if (designPlan !== undefined) {
      for (const page of rendered.designPages) {
        const planned = designPlan.slides[page.page - 1]!
        const typographyRole = (role: string): keyof ArtDirection['typography'] | undefined => {
          if (role === 'title' || role === 'subtitle') return 'display'
          if (role === 'body' || role === 'supporting' || role === 'frame' || role === 'diagram') return 'body'
          if (role === 'metric') return 'latin'
          if (role === 'code') return 'code'
          if (role === 'visual-anchor') {
            if (planned.visual_anchor.kind === 'typography') return 'display'
            if (planned.visual_anchor.kind === 'code') return 'code'
            if (planned.visual_anchor.kind === 'data') return 'latin'
          }
          return undefined
        }
        for (const roleStyle of page.roleStyles) {
          const role = typographyRole(roleStyle.role)
          if (role === undefined) continue
          const expected = designPlan.typography[role]
          const declaredFamily = matchFontName(validation.fontFamilyIndex.keys(), roleStyle.fontFamily)
          const expectedFamily = matchFontName(validation.fontFamilyIndex.keys(), expected.family)
          const sameFamily = (declaredFamily === undefined ? fontKey(roleStyle.fontFamily) : validation.fontFamilyIndex.get(declaredFamily))
            === (expectedFamily === undefined ? fontKey(expected.family) : validation.fontFamilyIndex.get(expectedFamily))
          if (!sameFamily || roleStyle.fontWeight !== expected.weight) {
            validation.designFindings.push({
              code: 'ART_TYPOGRAPHY_ROLE_MISMATCH', severity: 'warning', page: page.page,
              message: `${roleStyle.role} uses ${roleStyle.fontFamily} ${roleStyle.fontWeight}, expected ${expected.family} ${expected.weight}`,
            })
          }
        }
        const minimum = planned.visual_anchor.min_area_ratio
        if (minimum !== undefined && (page.anchorAreaRatio ?? 0) < minimum) {
          validation.designFindings.push({
            code: 'ART_VISUAL_ANCHOR_TOO_SMALL', severity: 'warning', page: page.page,
            message: `visual anchor covers ${((page.anchorAreaRatio ?? 0) * 100).toFixed(1)}% of the slide, below the planned ${(minimum * 100).toFixed(1)}%`,
          })
        }
        if (page.page > 1 && !planned.allow_intentional_repeat) {
          const previous = rendered.designPages[page.page - 2]!
          const intersection = page.occupancy.filter((value, index) => value === 1 && previous.occupancy[index] === 1).length
          const union = page.occupancy.filter((value, index) => value === 1 || previous.occupancy[index] === 1).length
          if (union > 0 && intersection / union > 0.88) {
            validation.designFindings.push({ code: 'ART_SILHOUETTE_REPEATED', severity: 'warning', page: page.page, message: 'adjacent slide occupancy silhouettes are highly similar' })
          }
        }
      }
    }
    // strict_design promotes every deterministic design warning to a failure,
    // including the Refactoring UI findings: those apply to legacy decks too,
    // so the escalation lives outside the Art Direction block.
    if (strictDesign && validation.designFindings.some(finding => finding.severity === 'warning')) {
      throw new PptError('HTML_CREATE_VALIDATION_FAILED', 'HTML design fidelity validation failed in strict mode', {
        details: { issues: validation.designFindings.map(finding => ({ code: finding.code, page: finding.page, message: finding.message })) },
      })
    }
    await atomicWriteText(output, html, { signal, overwrite: true })
    const designValidation = join(artifactRoot, 'design-validation.json')
    await atomicWriteJson(designValidation, {
      version: 1,
      mode: designPlan === undefined ? 'legacy' : 'directed',
      checks: [
        ...(designPlan === undefined ? [] : ['html-art-attributes', 'art-roles', 'visual-anchor-area', 'frame-policy', 'occupancy-silhouette', 'font-declarations', 'computed-typography-roles']),
        'refactoring-ui-laws',
      ],
      // Browser samples are internal evidence: persisting them would bloat the
      // artifact and churn on every reflow, so only the measured summary lands.
      pages: rendered.designPages.map(({ sample: _sample, ...evidence }) => evidence),
      findings: validation.designFindings,
    }, { signal, overwrite: true })
    return {
      html_path: workspaceRelative(workspace, output), page_count: outline.length,
      preview_paths: rendered.previews, fonts: [...new Set([...validation.fonts, ...rendered.fonts])].sort(),
      external_resources: 'none',
      warnings: [
        ...(designPlan === undefined ? ['ART_DIRECTION_MISSING: HTML validated in legacy design mode'] : []),
        ...validation.designFindings.map(finding => `${finding.code}${finding.page === undefined ? '' : ` (page ${finding.page})`}: ${finding.message}`),
        ...rendered.warnings,
      ],
      unsupported_css: validation.unsupported,
      design_status: designPlan === undefined ? 'legacy' : 'directed',
      design_findings: validation.designFindings,
      design_validation_path: workspaceRelative(workspace, designValidation),
    }
  } finally {
    await rm(temporary, { force: true })
  }
}
