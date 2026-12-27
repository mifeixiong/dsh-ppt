import { mkdir } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import type { Browser, BrowserContext, Page } from 'playwright-core'
import { chromium } from 'playwright-core'
import { discoverBrowserExecutable } from './browser-discovery.ts'
import { validatePublicHttpUrl } from './browser-security.ts'
import { DEFAULT_LIMITS } from './limits.ts'
import { describeIssues, PptError, throwIfAborted } from './errors.ts'
import { isLocalFilesystemPath, isPathInside, resolveWorkspacePath, workspaceRelative } from './paths.ts'
import type { SessionOwner } from './session-resources.ts'
import { SessionResourceRegistry } from './session-resources.ts'
import type { DeckIR, ElementIR } from './ir.ts'
import type { DesignPageSample, DesignTextSample } from './design-rules.ts'

export interface BrowserElementRef {
  ref: string
  tag: string
  text: string
  href?: string
  clickable: boolean
}

export interface BrowserPageResult {
  url: string
  title: string
  text: string
  page_version: number
  content_is_untrusted: true
  elements?: BrowserElementRef[]
}

export interface HtmlPreviewResult {
  previews: string[]
  fonts: string[]
  warnings: string[]
  designPages: Array<{
    page: number
    anchorAreaRatio?: number
    frameCount: number
    occupancy: number[]
    roleStyles: Array<{ role: string; fontFamily: string; fontWeight: number }>
    /** Rendered text measurements for the pure Refactoring UI audit in `design-rules.ts`. */
    sample: DesignPageSample
  }>
}

interface BrowserState {
  owner: SessionOwner
  workspace: string
  context: BrowserContext
  page: Page
  version: number
  observedMutation: number
  refs: Map<string, { version: number; selector: string; clickable: boolean }>
  refSequence: number
  scrollCount: number
}

function keyOf(owner: SessionOwner): string {
  return `${owner.agentId}\0${owner.sessionId}`
}

/** A leaf rectangle expressed relative to the slide origin. */
export interface SlideLeafBox {
  left: number
  top: number
  right: number
  bottom: number
  /** Computed element opacity, 0..1. Omitted leaves are treated as fully opaque. */
  opacity?: number
  /** `data-art-role`, when the deck declares one. */
  role?: string
  /** True when the leaf paints a CSS background image (gradient, repeating grid, url). */
  backgroundImage?: boolean
  /** `data-ppt-kind`, so full-page SVG motifs can be recognised as pattern layers. */
  kind?: string
}

export interface SlideSize {
  width: number
  height: number
}

const SLIDE_SIZE: SlideSize = { width: 1280, height: 720 }
/** Only a leaf covering the slide on all four sides counts as a full-bleed layer. */
const FULL_BLEED_TOLERANCE_PX = 1
/** Decorative layers fainter than this are ghosting, not layout. */
const GHOST_LAYER_OPACITY = 0.2
/** A background image or SVG motif covering this share of the slide is page furniture. */
const PATTERN_COVERAGE_RATIO = 0.9

function coversWholeSlide(box: SlideLeafBox, slide: SlideSize): boolean {
  return box.left <= FULL_BLEED_TOLERANCE_PX && box.top <= FULL_BLEED_TOLERANCE_PX
    && box.right >= slide.width - FULL_BLEED_TOLERANCE_PX && box.bottom >= slide.height - FULL_BLEED_TOLERANCE_PX
}

/** Share of the slide area the leaf overlaps, clipped to the slide bounds. */
function coverageRatio(box: SlideLeafBox, slide: SlideSize): number {
  const width = Math.min(box.right, slide.width) - Math.max(box.left, 0)
  const height = Math.min(box.bottom, slide.height) - Math.max(box.top, 0)
  if (width <= 0 || height <= 0) return 0
  return (width * height) / Math.max(1, slide.width * slide.height)
}

/**
 * 4x4 occupancy silhouette of one slide, used to detect adjacent pages with the same layout.
 * Full-bleed layers are skipped: a page background leaf is identical on every page and would
 * light all sixteen cells everywhere, so every adjacent pair would look repeated.
 */
export function occupancySilhouette(leafBoxes: readonly SlideLeafBox[], slide: SlideSize = SLIDE_SIZE): number[] {
  const occupancy = Array.from({ length: 16 }, () => 0)
  const cellWidth = slide.width / 4
  const cellHeight = slide.height / 4
  for (const box of leafBoxes) {
    // Ghost decorations, frames and full-page backgrounds/grids/patterns are
    // page furniture shared by every slide. Counting them lights all sixteen
    // cells everywhere and makes distinct layouts look like a repeated one.
    if ((box.opacity ?? 1) < GHOST_LAYER_OPACITY) continue
    if (box.role === 'frame') continue
    if (coversWholeSlide(box, slide)) continue
    if ((box.backgroundImage === true || box.kind === 'svg') && coverageRatio(box, slide) >= PATTERN_COVERAGE_RATIO) continue
    for (let row = 0; row < 4; row += 1) for (let column = 0; column < 4; column += 1) {
      const left = column * cellWidth
      const top = row * cellHeight
      if (box.right > left && box.left < left + cellWidth && box.bottom > top && box.top < top + cellHeight) occupancy[row * 4 + column] = 1
    }
  }
  return occupancy
}

export class BrowserRuntime {
  private browser?: Browser
  private launching?: Promise<Browser>
  private readonly states = new Map<string, BrowserState>()

  constructor(
    private readonly resources: SessionResourceRegistry,
    private readonly configuredExecutable?: string,
    private readonly outputRoot = 'ppt-output',
  ) {}

  async visit(owner: SessionOwner, workspace: string, input: string, signal?: AbortSignal): Promise<BrowserPageResult> {
    await this.abortOwnerIfRequested(owner, signal)
    const state = await this.requireState(owner, workspace, signal)
    const url = await this.resolveVisitUrl(workspace, input)
    const response = await this.cancellable(owner, state.page.goto(url.href, { waitUntil: 'domcontentloaded', timeout: 30_000 }), signal)
    throwIfAborted(signal)
    if (response !== null) {
      let redirects = 0
      let request = response.request().redirectedFrom()
      while (request !== null) { redirects += 1; request = request.redirectedFrom() }
      if (redirects > DEFAULT_LIMITS.maxRedirects) throw new PptError('BROWSER_LIMIT_EXCEEDED', 'redirect limit exceeded')
      const length = Number(response.headers()['content-length'] ?? 0)
      if (Number.isFinite(length) && length > DEFAULT_LIMITS.maxResponseBytes) {
        throw new PptError('BROWSER_LIMIT_EXCEEDED', `response exceeds ${DEFAULT_LIMITS.maxResponseBytes} bytes`)
      }
    }
    await this.validateCurrentUrl(state)
    await this.bumpVersion(state)
    return this.pageResult(state)
  }

  async find(owner: SessionOwner, query: string, signal?: AbortSignal): Promise<BrowserPageResult> {
    await this.abortOwnerIfRequested(owner, signal)
    const state = this.requireExisting(owner)
    if (query.trim().length === 0 || query.length > 200) throw new PptError('BROWSER_LIMIT_EXCEEDED', 'find query must contain 1..200 characters')
    await this.refreshMutationVersion(state)
    const refs = await state.page.evaluate(({ query, version, start }) => {
      const normalized = query.toLocaleLowerCase()
      const candidates = [...document.querySelectorAll('a,button,[role="button"],[role="link"],summary,h1,h2,h3,p,li')]
      const visible = (element: Element) => {
        const style = getComputedStyle(element)
        const box = element.getBoundingClientRect()
        return style.visibility !== 'hidden' && style.display !== 'none' && box.width > 0 && box.height > 0
      }
      const output: Array<{ ref: string; tag: string; text: string; href?: string; clickable: boolean }> = []
      let sequence = start
      for (const element of candidates) {
        const text = (element.textContent ?? '').replace(/\s+/g, ' ').trim()
        if (!visible(element) || !text.toLocaleLowerCase().includes(normalized)) continue
        const ref = `v${version}-e${sequence++}`
        element.setAttribute('data-dsh-ppt-ref', ref)
        const anchor = element instanceof HTMLAnchorElement ? element : undefined
        output.push({
          ref,
          tag: element.tagName.toLocaleLowerCase(),
          text: text.slice(0, 240),
          ...(anchor?.href === undefined ? {} : { href: anchor.href }),
          clickable: anchor !== undefined || element instanceof HTMLButtonElement || element.getAttribute('role') === 'button' || element.getAttribute('role') === 'link' || element.tagName === 'SUMMARY',
        })
        if (output.length >= 20) break
      }
      return { output, next: sequence, mutation: Number((window as unknown as { __dshPptMutationVersion?: number }).__dshPptMutationVersion ?? 0) }
    }, { query: query.trim(), version: state.version, start: state.refSequence })
    state.refSequence = refs.next
    state.observedMutation = refs.mutation
    state.refs.clear()
    for (const item of refs.output) state.refs.set(item.ref, { version: state.version, selector: `[data-dsh-ppt-ref="${item.ref}"]`, clickable: item.clickable })
    return this.pageResult(state, refs.output)
  }

  async click(owner: SessionOwner, ref: string, signal?: AbortSignal): Promise<BrowserPageResult> {
    await this.abortOwnerIfRequested(owner, signal)
    const state = this.requireExisting(owner)
    await this.refreshMutationVersion(state)
    const target = state.refs.get(ref)
    if (target === undefined || target.version !== state.version) throw new PptError('BROWSER_REF_STALE', `element reference is stale: ${ref}`)
    if (!target.clickable) throw new PptError('BROWSER_REF_STALE', `element is not clickable: ${ref}`)
    const locator = state.page.locator(target.selector)
    if (await locator.count() !== 1 || !(await locator.isVisible())) throw new PptError('BROWSER_REF_STALE', `element reference no longer resolves: ${ref}`)
    await this.cancellable(owner, locator.click({ timeout: 10_000 }), signal)
    await state.page.waitForTimeout(250)
    throwIfAborted(signal)
    await this.validateCurrentUrl(state)
    await this.bumpVersion(state)
    return this.pageResult(state)
  }

  async scroll(owner: SessionOwner, direction: 'up' | 'down', amount = 640, signal?: AbortSignal): Promise<BrowserPageResult> {
    await this.abortOwnerIfRequested(owner, signal)
    const state = this.requireExisting(owner)
    if (!Number.isInteger(amount) || amount < 100 || amount > 2_000) throw new PptError('BROWSER_LIMIT_EXCEEDED', 'scroll amount must be an integer between 100 and 2000')
    state.scrollCount += 1
    if (state.scrollCount > 100) throw new PptError('BROWSER_LIMIT_EXCEEDED', 'scroll call limit exceeded')
    await state.page.evaluate(delta => window.scrollBy({ top: delta, behavior: 'instant' }), direction === 'down' ? amount : -amount)
    await state.page.waitForTimeout(150)
    await this.bumpVersion(state)
    return this.pageResult(state)
  }

  async renderHtmlPreview(
    owner: SessionOwner,
    workspace: string,
    htmlPath: string,
    previewDirectory: string,
    pageCount: number,
    allowedFonts: readonly string[],
    signal?: AbortSignal,
  ): Promise<HtmlPreviewResult> {
    await this.visit(owner, workspace, htmlPath, signal)
    const state = this.requireExisting(owner)
    const preview = await resolveWorkspacePath(workspace, previewDirectory)
    await mkdir(preview, { recursive: true })
    await state.page.addStyleTag({ content: '*,*::before,*::after{animation:none!important;transition:none!important;caret-color:transparent!important}' })
    await state.page.evaluate(async () => { await document.fonts.ready })
    const inspection = await state.page.evaluate(({ count, fonts }) => {
      const slides = [...document.querySelectorAll<HTMLElement>('.ppt-slide[data-page]')]
      const errors: string[] = []
      const warnings: string[] = []
      const usedFonts = new Set<string>()
      if (slides.length !== count) errors.push(`expected ${count} slides but found ${slides.length}`)
      const designPages: Array<{
        page: number
        anchorAreaRatio?: number
        frameCount: number
        leafBoxes: SlideLeafBox[]
        roleStyles: Array<{ role: string; fontFamily: string; fontWeight: number }>
        sample: DesignPageSample
      }> = []
      // One style, geometry and document-order snapshot per render pass. Field
      // detection walks every text leaf up its ancestor chain; re-reading
      // computed styles or rebuilding the order table per leaf and per ancestor
      // turns a 60-page deck quadratic.
      const styleCache = new Map<HTMLElement, CSSStyleDeclaration>()
      const styleOf = (element: HTMLElement): CSSStyleDeclaration => {
        let style = styleCache.get(element)
        if (style === undefined) {
          style = getComputedStyle(element)
          styleCache.set(element, style)
        }
        return style
      }
      const rectCache = new Map<HTMLElement, DOMRect>()
      const rectOf = (element: HTMLElement): DOMRect => {
        let rect = rectCache.get(element)
        if (rect === undefined) {
          rect = element.getBoundingClientRect()
          rectCache.set(element, rect)
        }
        return rect
      }
      const documentOrder = new Map<Element, number>()
      for (const [index, element] of [...document.querySelectorAll('*')].entries()) documentOrder.set(element, index)
      const childrenCache = new Map<HTMLElement, HTMLElement[]>()
      const childrenOf = (parent: HTMLElement): HTMLElement[] => {
        let children = childrenCache.get(parent)
        if (children === undefined) {
          children = [...parent.children] as HTMLElement[]
          childrenCache.set(parent, children)
        }
        return children
      }
      const subtreeCache = new Map<HTMLElement, HTMLElement[]>()
      const subtreeOf = (element: HTMLElement): HTMLElement[] => {
        let subtree = subtreeCache.get(element)
        if (subtree === undefined) {
          subtree = [element, ...element.querySelectorAll<HTMLElement>('*')]
          subtreeCache.set(element, subtree)
        }
        return subtree
      }
      const opacityCache = new Map<HTMLElement, number>()
      /** Product of the element's opacity and every ancestor's, up to the slide. */
      const effectiveOpacity = (element: HTMLElement, slide: HTMLElement): number => {
        const cached = opacityCache.get(element)
        if (cached !== undefined) return cached
        const own = Number.parseFloat(styleOf(element).opacity)
        const base = Number.isFinite(own) ? Math.max(0, Math.min(1, own)) : 1
        const parent = element.parentElement
        const value = parent === null || element === slide ? base : base * effectiveOpacity(parent, slide)
        opacityCache.set(element, value)
        return value
      }
      const parseRotation = (value: string): number | undefined => {
        if (value === 'none') return 0
        const match = /^matrix\(([^)]*)\)$/u.exec(value)
        if (match === null) return undefined
        const parts = match[1]!.split(',').map(Number)
        if (parts.length !== 6 || parts.some(part => !Number.isFinite(part))) return undefined
        const [a, b, c, d, e, f] = parts as [number, number, number, number, number, number]
        if (Math.abs(e) > 0.001 || Math.abs(f) > 0.001) return undefined
        if (Math.abs(Math.hypot(a, b) - 1) > 0.001 || Math.abs(a - d) > 0.001 || Math.abs(b + c) > 0.001) return undefined
        return Math.round(Math.atan2(b, a) * 18000 / Math.PI) / 100
      }
      const originCentered = (leaf: HTMLElement, style: CSSStyleDeclaration): boolean => {
        const parts = style.transformOrigin.split(' ').filter(Boolean)
        const length = (value: string | undefined, size: number): number => value === undefined ? size / 2
          : value.endsWith('%') ? Number.parseFloat(value) / 100 * size : Number.parseFloat(value)
        const x = length(parts[0], leaf.offsetWidth)
        const y = length(parts[1] ?? '50%', leaf.offsetHeight)
        return Math.abs(x - leaf.offsetWidth / 2) < 0.5 && Math.abs(y - leaf.offsetHeight / 2) < 0.5
      }
      const ancestorTransformed = (leaf: HTMLElement, slide: HTMLElement): boolean => {
        for (let parent = leaf.parentElement; parent !== null && parent !== slide; parent = parent.parentElement) {
          if (styleOf(parent).transform !== 'none') return true
        }
        return false
      }
      /** Layout box before rotation; a rotated leaf's AABB is useless for PPTX placement. */
      const geometry = (leaf: HTMLElement, slideBox: DOMRect) => {
        const style = styleOf(leaf)
        const rotation = parseRotation(style.transform)
        if (rotation === undefined) return undefined
        const box = rectOf(leaf)
        if (rotation === 0) {
          return { rotation, left: box.left - slideBox.left, top: box.top - slideBox.top, right: box.right - slideBox.left, bottom: box.bottom - slideBox.top }
        }
        const centerX = (box.left + box.right) / 2 - slideBox.left
        const centerY = (box.top + box.bottom) / 2 - slideBox.top
        const width = leaf.offsetWidth
        const height = leaf.offsetHeight
        return {
          rotation,
          left: centerX - width / 2, top: centerY - height / 2,
          right: centerX + width / 2, bottom: centerY + height / 2,
        }
      }
      /** A computed colour with its alpha, before it is composited onto a field. */
      type MeasuredColor = { r: number; g: number; b: number; a: number }

      /** Computed `rgb()`/`rgba()` as channels; other colour spaces are left unaudited. */
      const measureColor = (value: string): MeasuredColor | undefined => {
        const match = /^rgba?\(([^)]*)\)$/u.exec(value)
        if (match === null) return undefined
        const parts = match[1]!.trim().split(/[\s,]+/u).map(part => Number.parseFloat(part))
        const r = parts[0]
        const g = parts[1]
        const b = parts[2]
        const a = parts[3] ?? 1
        if (r === undefined || g === undefined || b === undefined) return undefined
        if (![r, g, b, a].every(part => Number.isFinite(part))) return undefined
        return { r, g, b, a }
      }
      const compositeColor = (top: MeasuredColor, bottom: MeasuredColor): MeasuredColor => ({
        r: top.r * top.a + bottom.r * (1 - top.a),
        g: top.g * top.a + bottom.g * (1 - top.a),
        b: top.b * top.a + bottom.b * (1 - top.a),
        a: top.a + bottom.a * (1 - top.a),
      })
      /** Layers fainter than this are decorative ghosting, not a field behind text. */
      const FIELD_GHOST_OPACITY = 0.2
      const parseHexColor = (value: string): MeasuredColor | undefined => {
        const match = /^#([0-9a-f]{3}|[0-9a-f]{6})$/iu.exec(value.trim())
        if (match === null) return undefined
        const digits = match[1]!.length === 3 ? [...match[1]!].map(character => character + character).join('') : match[1]!
        return {
          r: Number.parseInt(digits.slice(0, 2), 16),
          g: Number.parseInt(digits.slice(2, 4), 16),
          b: Number.parseInt(digits.slice(4, 6), 16),
          a: 1,
        }
      }
      /** Paint order inside one parent: z-index, then positioned over in-flow, then DOM order. */
      const paintRank = (element: HTMLElement, index: number): [number, number, number] => {
        const style = styleOf(element)
        const zIndex = style.zIndex === 'auto' ? 0 : Number.parseInt(style.zIndex, 10) || 0
        return [zIndex, style.position === 'static' ? 0 : 1, index]
      }
      const paintsBelow = (left: [number, number, number], right: [number, number, number]): boolean => {
        if (left[0] !== right[0]) return left[0] < right[0]
        if (left[1] !== right[1]) return left[1] < right[1]
        return left[2] < right[2]
      }
      /** True when the candidate covers the leaf's centre or most of its area. */
      const coversLeaf = (candidate: HTMLElement, leaf: HTMLElement): boolean => {
        const box = rectOf(candidate)
        if (box.width <= 0 || box.height <= 0) return false
        const leafBox = rectOf(leaf)
        const centerX = (leafBox.left + leafBox.right) / 2
        const centerY = (leafBox.top + leafBox.bottom) / 2
        if (centerX >= box.left && centerX <= box.right && centerY >= box.top && centerY <= box.bottom) return true
        const width = Math.min(box.right, leafBox.right) - Math.max(box.left, leafBox.left)
        const height = Math.min(box.bottom, leafBox.bottom) - Math.max(box.top, leafBox.top)
        const leafArea = leafBox.width * leafBox.height
        return width > 0 && height > 0 && leafArea > 0 && (width * height) / leafArea > 0.5
      }
      /** A layer in the field stack; `null` marks an image or pattern whose colour is unknown. */
      type FieldLayer = MeasuredColor | null
      /**
       * One sibling-subtree candidate as a field layer. Low-opacity decorations
       * (including ancestor opacity) are skipped; a solid fill is dimmed by the
       * effective opacity; a covering background image is an unknown layer.
       */
      const siblingLayerOf = (candidate: HTMLElement, leaf: HTMLElement, slide: HTMLElement): FieldLayer | undefined => {
        const style = styleOf(candidate)
        if (style.display === 'none' || style.visibility === 'hidden') return undefined
        const opacity = effectiveOpacity(candidate, slide)
        if (opacity < FIELD_GHOST_OPACITY) return undefined
        if (!coversLeaf(candidate, leaf)) return undefined
        if (style.backgroundImage !== 'none') return null
        const color = measureColor(style.backgroundColor)
        if (color === undefined || color.a * opacity < FIELD_GHOST_OPACITY) return undefined
        return { ...color, a: color.a * opacity }
      }
      /**
       * Sibling-subtree layers painted below `node` inside `parent`, topmost
       * first. Only layers that can stand in for the field are kept: solid
       * fills and covering background images (reported as unknown so lower
       * solids are never mistaken for the field). A sibling painted after
       * `node` would sit on top of the text, so it is not a field.
       */
      const siblingLayersBelow = (node: HTMLElement, parent: HTMLElement, leaf: HTMLElement, slide: HTMLElement): FieldLayer[] => {
        const children = childrenOf(parent)
        const nodeIndex = children.indexOf(node)
        if (nodeIndex < 0) return []
        const nodeRank = paintRank(node, nodeIndex)
        const below: Array<{ rank: [number, number, number]; layer: FieldLayer }> = []
        children.forEach((sibling, index) => {
          if (sibling === node) return
          if (!paintsBelow(paintRank(sibling, index), nodeRank)) return
          // A panel often puts its fill on an inner layer below a wrapper, so
          // the whole subtree contributes layers ranked in document order.
          for (const candidate of subtreeOf(sibling)) {
            const layer = siblingLayerOf(candidate, leaf, slide)
            if (layer === undefined) continue
            below.push({ rank: paintRank(candidate, documentOrder.get(candidate) ?? 0), layer })
          }
        })
        below.sort((left, right) => right.rank[0] - left.rank[0] || right.rank[1] - left.rank[1] || right.rank[2] - left.rank[2])
        return below.map(item => item.layer)
      }
      /**
       * Composite a top-to-bottom stack. An image layer makes the field unknown
       * unless an opaque solid above it already covers the text; the stack
       * needs an opaque base to produce a colour.
       */
      const compositeLayers = (layers: FieldLayer[]): MeasuredColor | undefined => {
        const stack: MeasuredColor[] = []
        for (const layer of layers) {
          if (layer === null) return undefined
          stack.push(layer)
          if (layer.a >= 1) {
            let field = stack[stack.length - 1]!
            for (let index = stack.length - 2; index >= 0; index -= 1) field = compositeColor(stack[index]!, field)
            return field
          }
        }
        return undefined
      }
      /** True once a layer settles the field: an unknown image, or an opaque solid base. */
      const fieldSettled = (layers: FieldLayer[]): boolean => {
        if (layers.length === 0) return false
        const last = layers[layers.length - 1]!
        return layers.some(layer => layer === null) || (last !== null && last.a >= 1)
      }
      /** Solid background of an element and its ancestors, used for explicit `data-art-on` targets. */
      const ancestorField = (element: HTMLElement, slide: HTMLElement): MeasuredColor | undefined => {
        const layers: FieldLayer[] = []
        for (let node: HTMLElement | null = element; node !== null; node = node.parentElement) {
          const style = styleOf(node)
          if (style.backgroundImage !== 'none') return undefined
          const layer = measureColor(style.backgroundColor)
          if (layer !== undefined && layer.a > 0) {
            layers.push(layer)
            if (layer.a >= 1) break
          }
          if (node === slide) break
        }
        return compositeLayers(layers)
      }
      /**
       * The solid colour behind a text leaf. The stack is read top to bottom:
       * the leaf's own fill, then at each ancestor level the sibling-subtree
       * layers painted below the leaf's branch, then that ancestor's fill, up
       * to the slide. Siblings let a coloured block sitting behind the text
       * (yellow panels, ink slabs) act as its field instead of the page
       * background. A covering background image in that stack is an unknown
       * layer, so lower solids are never mistaken for the field; an ancestor's
       * own image still leaves the field unknown too. `data-art-on` on the
       * leaf overrides the search: a `#RRGGBB`/`#RGB` colour, or the
       * `data-ppt-id` of the element whose field is behind the text.
       */
      const fieldBehind = (leaf: HTMLElement, slide: HTMLElement): MeasuredColor | undefined => {
        const declared = leaf.dataset.artOn?.trim()
        if (declared !== undefined && declared.length > 0) {
          const declaredColor = parseHexColor(declared)
          if (declaredColor !== undefined) return declaredColor
          const target = [...slide.querySelectorAll<HTMLElement>('[data-ppt-id]')]
            .find(element => element !== leaf && element.dataset.pptId === declared)
          if (target !== undefined) return ancestorField(target, slide)
        }
        const layers: FieldLayer[] = []
        for (let node: HTMLElement = leaf; ; ) {
          const style = styleOf(node)
          if (style.backgroundImage !== 'none') return undefined
          const layer = measureColor(style.backgroundColor)
          if (layer !== undefined && layer.a > 0) layers.push(layer)
          if (fieldSettled(layers) || node === slide) break
          const parent = node.parentElement
          if (parent === null) break
          layers.push(...siblingLayersBelow(node, parent, leaf, slide))
          if (fieldSettled(layers)) break
          node = parent
        }
        return compositeLayers(layers)
      }
      /**
       * Distinct line boxes of the leaf's contents. Inline runs of different
       * font sizes on one visual line sit at slightly different centres, so
       * centres within ~0.6em are clustered into one line; wrapped lines are a
       * full line-height apart and stay separate.
       */
      const lineCount = (leaf: HTMLElement, fontSize: number): number => {
        const range = document.createRange()
        range.selectNodeContents(leaf)
        const rects = range.getClientRects()
        const centres: number[] = []
        for (let index = 0; index < rects.length; index += 1) {
          const rect = rects[index]!
          if (rect.width <= 0.5) continue
          centres.push((rect.top + rect.bottom) / 2)
        }
        if (centres.length === 0) return 0
        centres.sort((a, b) => a - b)
        const tolerance = Math.max(4, (Number.isFinite(fontSize) ? fontSize : 16) * 0.6)
        let lines = 1
        let last = centres[0]!
        for (const centre of centres) {
          if (centre - last > tolerance) {
            lines += 1
            last = centre
          }
        }
        return lines
      }
      const measureTextLeaf = (leaf: HTMLElement, slide: HTMLElement): DesignTextSample | undefined => {
        const style = styleOf(leaf)
        const field = fieldBehind(leaf, slide)
        const measured = measureColor(style.color)
        // A fully transparent run is decorative; the rules cannot see it anyway.
        if (measured === undefined || measured.a <= 0) return undefined
        const opacity = Number.parseFloat(style.opacity)
        const elementOpacity = Number.isFinite(opacity) ? Math.max(0, Math.min(1, opacity)) : 1
        // Element opacity multiplies the colour's own alpha. Compositing them
        // here means contrast and grey-vs-coloured are judged on what the slide
        // actually renders, not on the declared colour — an opacity-dimmed
        // heading is exactly the washed-out treatment the rules exist to catch.
        // Ghost layers (opacity < 0.2) are filtered by the audit before it reads
        // the sample, so their composited colour never reaches a colour rule.
        const alpha = measured.a * elementOpacity
        if (alpha <= 0) return undefined
        let color = measured
        if (alpha < 1) {
          // Translucent text only has a resolvable colour when the field is solid.
          if (field === undefined) return undefined
          color = compositeColor({ ...measured, a: alpha }, field)
        }
        const lineHeightPx = style.lineHeight === 'normal' ? undefined : Number.parseFloat(style.lineHeight)
        const fontSize = Number.parseFloat(style.fontSize)
        const rotation = parseRotation(style.transform)
        return {
          id: leaf.dataset.pptId ?? '',
          ...(leaf.dataset.artRole === undefined ? {} : { role: leaf.dataset.artRole }),
          text: (leaf.textContent ?? '').normalize('NFC').trim().slice(0, 2000),
          fontFamily: style.fontFamily.split(',')[0]!.trim().replace(/^['"]|['"]$/g, ''),
          fontSize,
          fontWeight: Number.parseInt(style.fontWeight, 10) || 400,
          color: { r: color.r, g: color.g, b: color.b },
          opacity: elementOpacity,
          ...(lineHeightPx === undefined || !Number.isFinite(lineHeightPx) ? {} : { lineHeightPx }),
          letterSpacingPx: style.letterSpacing === 'normal' ? 0 : Number.parseFloat(style.letterSpacing),
          textTransform: style.textTransform,
          lines: lineCount(leaf, fontSize),
          rotated: rotation !== undefined && Number.isFinite(rotation) && rotation !== 0,
          ...(field === undefined ? {} : { background: { r: field.r, g: field.g, b: field.b } }),
        }
      }
      const measureDesignPage = (slide: HTMLElement, page: number): DesignPageSample => {
        const texts: DesignTextSample[] = []
        for (const leaf of slide.querySelectorAll<HTMLElement>('[data-ppt-kind="text"]')) {
          const sample = measureTextLeaf(leaf, slide)
          if (sample !== undefined) texts.push(sample)
        }
        return { page, texts }
      }
      slides.forEach((slide, slideIndex) => {
        const slideBox = slide.getBoundingClientRect()
        const leafBoxes: SlideLeafBox[] = []
        if (Math.abs(slideBox.width - 1280) > 0.5 || Math.abs(slideBox.height - 720) > 0.5) {
          errors.push(`page ${slideIndex + 1}: slide box is ${slideBox.width}x${slideBox.height}, expected 1280x720`)
        }
        for (const leaf of slide.querySelectorAll<HTMLElement>('[data-ppt-id][data-ppt-kind]')) {
          const style = styleOf(leaf)
          const box = geometry(leaf, slideBox)
          if (box === undefined) {
            errors.push(`page ${slideIndex + 1}: ${leaf.dataset.pptId} uses an unsupported transform; only pure rotate on a text leaf is allowed`)
            continue
          }
          if (box.rotation !== 0 && (
            leaf.dataset.pptKind !== 'text' || !originCentered(leaf, style)
          )) {
            errors.push(`page ${slideIndex + 1}: ${leaf.dataset.pptId} rotation must be a pure rotate on a centered text leaf`)
          }
          if (ancestorTransformed(leaf, slide)) {
            errors.push(`page ${slideIndex + 1}: ${leaf.dataset.pptId} has a transformed ancestor; put the rotation on the leaf itself`)
          }
          const leafOpacity = Number.parseFloat(style.opacity)
          leafBoxes.push({
            left: box.left, top: box.top, right: box.right, bottom: box.bottom,
            ...(Number.isFinite(leafOpacity) ? { opacity: Math.max(0, Math.min(1, leafOpacity)) } : {}),
            ...(leaf.dataset.artRole === undefined ? {} : { role: leaf.dataset.artRole }),
            ...(style.backgroundImage === 'none' ? {} : { backgroundImage: true }),
            ...(leaf.dataset.pptKind === undefined ? {} : { kind: leaf.dataset.pptKind }),
          })
          if (box.left < -1 || box.top < -1 || box.right > 1280 + 1 || box.bottom > 720 + 1) {
            errors.push(`page ${slideIndex + 1}: ${leaf.dataset.pptId} exceeds slide bounds`)
          }
          const family = style.fontFamily.split(',')[0]!.trim().replace(/^['"]|['"]$/g, '')
          if (family.length > 0) {
            usedFonts.add(family)
            if (!fonts.includes(family)) errors.push(`page ${slideIndex + 1}: ${leaf.dataset.pptId} uses unauthorized font ${family}`)
          }
          if (leaf.dataset.pptKind === 'text' && (leaf.scrollWidth > leaf.clientWidth + 1 || leaf.scrollHeight > leaf.clientHeight + 1)) {
            errors.push(`page ${slideIndex + 1}: ${leaf.dataset.pptId} has text overflow`)
          }
          if (leaf.offsetWidth < 1 || leaf.offsetHeight < 1) warnings.push(`page ${slideIndex + 1}: ${leaf.dataset.pptId} has near-zero bounds`)
        }
        const anchor = slide.querySelector<HTMLElement>('[data-art-role="visual-anchor"]')?.getBoundingClientRect()
        designPages.push({
          page: slideIndex + 1,
          ...(anchor === undefined ? {} : { anchorAreaRatio: Math.max(0, anchor.width * anchor.height) / Math.max(1, slideBox.width * slideBox.height) }),
          frameCount: slide.querySelectorAll('[data-art-role="frame"]').length,
          leafBoxes,
          sample: measureDesignPage(slide, slideIndex + 1),
          roleStyles: [...slide.querySelectorAll<HTMLElement>('[data-art-role]')].map(element => {
            const style = styleOf(element)
            return {
              role: element.dataset.artRole ?? '',
              fontFamily: style.fontFamily.split(',')[0]!.trim().replace(/^['"]|['"]$/g, ''),
              fontWeight: Number.parseInt(style.fontWeight, 10) || 400,
            }
          }),
        })
      })
      return { errors, warnings, fonts: [...usedFonts].sort(), designPages }
    }, { count: pageCount, fonts: [...allowedFonts] })
    if (inspection.errors.length > 0) {
      throw new PptError('HTML_CREATE_VALIDATION_FAILED', `HTML browser validation failed: ${describeIssues(inspection.errors)}`, { details: { issues: inspection.errors } })
    }
    const designPages: HtmlPreviewResult['designPages'] = inspection.designPages.map(page => ({
      page: page.page,
      ...(page.anchorAreaRatio === undefined ? {} : { anchorAreaRatio: page.anchorAreaRatio }),
      frameCount: page.frameCount,
      occupancy: occupancySilhouette(page.leafBoxes),
      roleStyles: page.roleStyles,
      sample: page.sample,
    }))
    const previews: string[] = []
    for (let index = 0; index < pageCount; index += 1) {
      throwIfAborted(signal)
      const target = join(preview, `page-${String(index + 1).padStart(3, '0')}.png`)
      await this.cancellable(owner, state.page.locator('.ppt-slide[data-page]').nth(index).screenshot({ path: target, type: 'png', animations: 'disabled' }), signal)
      previews.push(workspaceRelative(workspace, target))
    }
    return { previews, fonts: inspection.fonts, warnings: inspection.warnings, designPages }
  }

  async extractDeckIr(owner: SessionOwner, workspace: string, htmlPath: string, pageCount: number, signal?: AbortSignal): Promise<DeckIR> {
    await this.visit(owner, workspace, htmlPath, signal)
    const state = this.requireExisting(owner)
    const slides = await state.page.evaluate((expected) => {
      const px = (value: string, fallback = 0) => {
        const parsed = Number.parseFloat(value)
        return Number.isFinite(parsed) ? parsed : fallback
      }
      // CSS casing is a visual change: the extracted IR is what PowerPoint
      // receives, so an uppercase label has to become uppercase text.
      const cased = (value: string, transform: string) => transform === 'uppercase'
        ? value.toUpperCase()
        : transform === 'lowercase' ? value.toLowerCase() : value
      const textRuns = (element: HTMLElement) => {
        const runs: Array<{ text: string; fontFamily: string; fontSizePx: number; fontWeight: number; fontStyle: string; color: string; textDecoration: string }> = []
        const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT)
        for (let node = walker.nextNode(); node !== null; node = walker.nextNode()) {
          const value = node.textContent ?? ''
          if (value.length === 0) continue
          const parent = node.parentElement ?? element
          const style = getComputedStyle(parent)
          runs.push({
            text: cased(value, style.textTransform), fontFamily: style.fontFamily.split(',')[0]!.trim().replace(/^['"]|['"]$/g, ''),
            fontSizePx: px(style.fontSize), fontWeight: Number.parseInt(style.fontWeight, 10) || 400,
            fontStyle: style.fontStyle, color: style.color, textDecoration: style.textDecorationLine,
          })
        }
        return runs
      }
      const pages = [...document.querySelectorAll<HTMLElement>('.ppt-slide[data-page]')]
      if (pages.length !== expected) throw new Error(`expected ${expected} slides, found ${pages.length}`)
      const parseRotation = (value: string): number | undefined => {
        if (value === 'none') return 0
        const match = /^matrix\(([^)]*)\)$/u.exec(value)
        if (match === null) return undefined
        const parts = match[1]!.split(',').map(Number)
        if (parts.length !== 6 || parts.some(part => !Number.isFinite(part))) return undefined
        const [a, b, c, d, e, f] = parts as [number, number, number, number, number, number]
        if (Math.abs(e) > 0.001 || Math.abs(f) > 0.001) return undefined
        if (Math.abs(Math.hypot(a, b) - 1) > 0.001 || Math.abs(a - d) > 0.001 || Math.abs(b + c) > 0.001) return undefined
        return Math.round(Math.atan2(b, a) * 18000 / Math.PI) / 100
      }
      const originCentered = (leaf: HTMLElement, style: CSSStyleDeclaration): boolean => {
        const parts = style.transformOrigin.split(' ').filter(Boolean)
        const length = (value: string | undefined, size: number): number => value === undefined ? size / 2
          : value.endsWith('%') ? Number.parseFloat(value) / 100 * size : Number.parseFloat(value)
        const x = length(parts[0], leaf.offsetWidth)
        const y = length(parts[1] ?? '50%', leaf.offsetHeight)
        return Math.abs(x - leaf.offsetWidth / 2) < 0.5 && Math.abs(y - leaf.offsetHeight / 2) < 0.5
      }
      const ancestorTransformed = (leaf: HTMLElement, slide: HTMLElement): boolean => {
        for (let parent = leaf.parentElement; parent !== null && parent !== slide; parent = parent.parentElement) {
          if (getComputedStyle(parent).transform !== 'none') return true
        }
        return false
      }
      const geometry = (leaf: HTMLElement, slideBox: DOMRect) => {
        const style = getComputedStyle(leaf)
        const rotation = parseRotation(style.transform)
        if (rotation === undefined) return undefined
        const rect = leaf.getBoundingClientRect()
        if (rotation === 0) {
          return { rotation, left: rect.left - slideBox.left, top: rect.top - slideBox.top, right: rect.right - slideBox.left, bottom: rect.bottom - slideBox.top }
        }
        const centerX = (rect.left + rect.right) / 2 - slideBox.left
        const centerY = (rect.top + rect.bottom) / 2 - slideBox.top
        const width = leaf.offsetWidth
        const height = leaf.offsetHeight
        return {
          rotation,
          left: centerX - width / 2, top: centerY - height / 2,
          right: centerX + width / 2, bottom: centerY + height / 2,
        }
      }
      return pages.map((slide, slideIndex) => {
        const slideBox = slide.getBoundingClientRect()
        const slideStyle = getComputedStyle(slide)
        const elements = [...slide.querySelectorAll<HTMLElement>('[data-ppt-id][data-ppt-kind]')].map((element, domOrder) => {
          const style = getComputedStyle(element)
          const box = geometry(element, slideBox)
          if (box === undefined) throw new Error(`${element.dataset.pptId} uses an unsupported transform; only pure rotate on a text leaf is allowed`)
          const kind = element.dataset.pptKind as ElementIR['kind']
          if (box.rotation !== 0 && (kind !== 'text' || !originCentered(element, style))) {
            throw new Error(`${element.dataset.pptId} rotation must be a pure rotate on a centered text leaf`)
          }
          if (ancestorTransformed(element, slide)) {
            throw new Error(`${element.dataset.pptId} has a transformed ancestor; put the rotation on the leaf itself`)
          }
          const item: ElementIR = {
            id: element.dataset.pptId!, kind, z: Number.parseInt(element.dataset.pptZ ?? '0', 10), domOrder,
            box: { x: box.left, y: box.top, w: box.right - box.left, h: box.bottom - box.top },
            style: {
              fontFamily: style.fontFamily.split(',')[0]!.trim().replace(/^['"]|['"]$/g, ''),
              fontSizePx: px(style.fontSize), fontWeight: Number.parseInt(style.fontWeight, 10) || 400,
              fontStyle: style.fontStyle, color: style.color, backgroundColor: style.backgroundColor,
              backgroundImage: style.backgroundImage, borderColor: style.borderTopColor,
              borderWidthPx: px(style.borderTopWidth), borderStyle: style.borderTopStyle,
              borderRadius: style.borderRadius, textAlign: style.textAlign, verticalAlign: style.verticalAlign,
              lineHeightPx: style.lineHeight === 'normal' ? px(style.fontSize) * 1.2 : px(style.lineHeight),
              letterSpacingPx: style.letterSpacing === 'normal' ? 0 : px(style.letterSpacing),
              textTransform: style.textTransform,
              rotationDeg: box.rotation,
              opacity: px(style.opacity, 1), objectFit: style.objectFit, objectPosition: style.objectPosition,
            },
          }
          if (kind === 'text') {
            item.text = cased(element.innerText, style.textTransform)
            item.runs = textRuns(element)
            if (style.backgroundImage !== 'none') item.unsupportedReason = 'gradient or background image on text'
          } else if (kind === 'image') {
            const image = element as HTMLImageElement
            item.imagePath = image.currentSrc || image.src
            if (!image.complete || image.naturalWidth === 0 || image.naturalHeight === 0) item.unsupportedReason = 'image failed to load'
          } else if (kind === 'svg') {
            item.svg = element.outerHTML
            if (element.querySelector('filter,mask,pattern,foreignObject,script') !== null) item.unsupportedReason = 'complex SVG feature'
          } else if (kind === 'table') {
            const table = element as HTMLTableElement
            item.table = [...table.rows].map(row => [...row.cells].map(cell => cell.innerText))
            if ([...table.rows].some(row => [...row.cells].some(cell => cell.rowSpan !== 1 || cell.colSpan !== 1))) item.unsupportedReason = 'merged table cells'
          } else if (kind === 'shape' && style.backgroundImage !== 'none') {
            item.unsupportedReason = 'gradient or background image on shape'
          }
          return item
        }).sort((a, b) => a.z - b.z || a.domOrder - b.domOrder)
        return {
          page: slideIndex + 1,
          elements,
          speakerNotes: [],
          background: { color: slideStyle.backgroundColor, image: slideStyle.backgroundImage },
        }
      })
    }, pageCount)
    return { widthPx: 1280, heightPx: 720, slides }
  }

  async rasterizeElement(
    owner: SessionOwner,
    workspace: string,
    htmlPath: string,
    elementId: string,
    targetInput: string,
    signal?: AbortSignal,
  ): Promise<string> {
    await this.visit(owner, workspace, htmlPath, signal)
    const state = this.requireExisting(owner)
    const target = await resolveWorkspacePath(workspace, targetInput, { createParent: true })
    const locator = state.page.locator(`[data-ppt-id="${elementId}"]`)
    if (await locator.count() !== 1) throw new PptError('PPT_CREATE_UNSUPPORTED_ELEMENT', `cannot rasterize missing or duplicate element: ${elementId}`)
    await this.cancellable(owner, locator.screenshot({ path: target, type: 'png', animations: 'disabled' }), signal)
    return workspaceRelative(workspace, target)
  }

  async dispose(): Promise<void> {
    const states = [...this.states.values()]
    this.states.clear()
    await Promise.allSettled(states.map(state => state.context.close()))
    const browser = this.browser
    this.browser = undefined
    if (browser !== undefined) await browser.close()
  }

  private async launch(signal?: AbortSignal): Promise<Browser> {
    if (this.browser !== undefined) return this.browser
    if (this.launching !== undefined) return this.launching
    this.launching = (async () => {
      const found = await discoverBrowserExecutable(this.configuredExecutable)
      if (found.executable === undefined) throw new PptError('BROWSER_NOT_READY', 'no compatible Chromium/Chrome executable found')
      throwIfAborted(signal)
      const browser = await chromium.launch({ executablePath: found.executable, headless: true, args: ['--disable-dev-shm-usage'] })
      this.browser = browser
      return browser
    })().finally(() => { this.launching = undefined })
    return this.launching
  }

  private async requireState(owner: SessionOwner, workspace: string, signal?: AbortSignal): Promise<BrowserState> {
    const current = this.states.get(keyOf(owner))
    if (current !== undefined) {
      if (current.workspace !== workspace) throw new PptError('BROWSER_URL_BLOCKED', 'browser workspace cannot change within a session')
      return current
    }
    const hadSession = this.resources.state(owner) !== undefined
    this.resources.open(owner, workspace)
    let context: BrowserContext | undefined
    try {
      const browser = await this.launch(signal)
      const created = await browser.newContext({ acceptDownloads: false, serviceWorkers: 'block', viewport: { width: 1280, height: 720 } })
      context = created
      await created.addInitScript(() => {
        const target = window as unknown as { __dshPptMutationVersion?: number }
        target.__dshPptMutationVersion = 0
        new MutationObserver((records) => {
          if (records.some(record => record.type !== 'attributes' || record.attributeName !== 'data-dsh-ppt-ref')) {
            target.__dshPptMutationVersion = (target.__dshPptMutationVersion ?? 0) + 1
          }
        })
          .observe(document, { childList: true, subtree: true, attributes: true, characterData: true })
      })
      await created.route('**/*', async (route) => {
        const requestUrl = new URL(route.request().url())
        try {
          if (requestUrl.protocol === 'file:') {
            const path = fileURLToPath(requestUrl)
            const outputRoot = await resolveWorkspacePath(workspace, this.outputRoot)
            if (!isPathInside(outputRoot, path)) throw new PptError('BROWSER_URL_BLOCKED', 'local browser path is outside plugin output')
          } else {
            await validatePublicHttpUrl(requestUrl.href)
          }
          await route.continue()
        } catch {
          await route.abort('blockedbyclient')
        }
      })
      // Playwright request routing does not cover WebSockets. Block every WebSocket
      // before any page exists so a visited page cannot reach internal services through
      // ws:// or wss:// while the browser is meant to render static local HTML.
      await created.routeWebSocket(() => true, (websocket) => {
        void websocket.close({ code: 1008, reason: 'WebSocket connections are blocked in the isolated PPT browser' })
      })
      const page = await created.newPage()
      page.on('dialog', dialog => { void dialog.dismiss() })
      page.on('download', download => { void download.cancel() })
      page.on('popup', popup => { void popup.close() })
      const state: BrowserState = {
        owner: { ...owner }, workspace, context: created, page, version: 0, observedMutation: 0,
        refs: new Map(), refSequence: 1, scrollCount: 0,
      }
      this.states.set(keyOf(owner), state)
      this.resources.track(owner, {
        label: 'browser-context',
        dispose: async () => {
          this.states.delete(keyOf(owner))
          await created.close().catch(() => undefined)
        },
      })
      return state
    } catch (error) {
      // Roll back a half-created context and the session opened for this attempt so a
      // failed launch does not leak an orphaned browser context or an empty session.
      await context?.close().catch(() => undefined)
      if (!hadSession) await this.resources.release(owner).catch(() => undefined)
      throw error
    }
  }

  private requireExisting(owner: SessionOwner): BrowserState {
    const state = this.states.get(keyOf(owner))
    if (state === undefined) throw new PptError('BROWSER_NOT_READY', 'call browser_visit before using this browser tool')
    return state
  }

  private async resolveVisitUrl(workspace: string, input: string): Promise<URL> {
    if (isLocalFilesystemPath(input)) return this.resolveLocalFileUrl(workspace, input)
    try {
      const parsed = new URL(input)
      if (parsed.protocol === 'file:') return await this.resolveLocalFileUrl(workspace, fileURLToPath(parsed))
      return await validatePublicHttpUrl(parsed.href)
    } catch (error) {
      if (error instanceof PptError) throw error
      return this.resolveLocalFileUrl(workspace, input)
    }
  }

  private async resolveLocalFileUrl(workspace: string, input: string): Promise<URL> {
    const path = await resolveWorkspacePath(workspace, input, { mustExist: true, kind: 'file' })
    const outputRoot = await resolveWorkspacePath(workspace, this.outputRoot)
    if (!isPathInside(outputRoot, path)) throw new PptError('BROWSER_URL_BLOCKED', 'local HTML is outside plugin output')
    return pathToFileURL(path)
  }

  private async validateCurrentUrl(state: BrowserState): Promise<void> {
    const current = new URL(state.page.url())
    if (current.protocol === 'file:') {
      const outputRoot = await resolveWorkspacePath(state.workspace, this.outputRoot)
      if (!isPathInside(outputRoot, fileURLToPath(current))) throw new PptError('BROWSER_URL_BLOCKED', 'navigation left plugin output')
    } else {
      await validatePublicHttpUrl(current.href)
    }
  }

  private async bumpVersion(state: BrowserState): Promise<void> {
    state.version += 1
    state.refs.clear()
    state.observedMutation = await state.page.evaluate(() => Number((window as unknown as { __dshPptMutationVersion?: number }).__dshPptMutationVersion ?? 0))
  }

  private async refreshMutationVersion(state: BrowserState): Promise<void> {
    const mutation = await state.page.evaluate(() => Number((window as unknown as { __dshPptMutationVersion?: number }).__dshPptMutationVersion ?? 0))
    if (mutation !== state.observedMutation) {
      state.version += 1
      state.refs.clear()
      state.observedMutation = mutation
    }
  }

  private async pageResult(state: BrowserState, elements?: BrowserElementRef[]): Promise<BrowserPageResult> {
    const [title, text] = await Promise.all([
      state.page.title(),
      state.page.locator('body').innerText({ timeout: 5_000 }).catch(() => ''),
    ])
    return {
      url: state.page.url(),
      title: title.slice(0, 500),
      text: text.replace(/\u0000/g, '').slice(0, DEFAULT_LIMITS.maxBrowserTextChars),
      page_version: state.version,
      content_is_untrusted: true,
      ...(elements === undefined ? {} : { elements }),
    }
  }

  private async cancellable<T>(owner: SessionOwner, operation: Promise<T>, signal?: AbortSignal): Promise<T> {
    throwIfAborted(signal)
    if (signal === undefined) return operation
    return new Promise<T>((resolve, reject) => {
      let settled = false
      const finish = (callback: () => void) => {
        if (settled) return
        settled = true
        signal.removeEventListener('abort', abort)
        callback()
      }
      const abort = () => {
        if (settled) return
        settled = true
        signal.removeEventListener('abort', abort)
        void this.resources.release(owner).then(
          () => reject(new PptError('PPT_ABORTED', 'browser operation aborted and its isolated page was released')),
          error => reject(new PptError('PPT_ABORTED', 'browser operation aborted but page cleanup failed', { cause: error })),
        )
      }
      signal.addEventListener('abort', abort, { once: true })
      operation.then(
        value => finish(() => resolve(value)),
        error => finish(() => reject(error)),
      )
    })
  }

  private async abortOwnerIfRequested(owner: SessionOwner, signal?: AbortSignal): Promise<void> {
    if (!signal?.aborted) return
    await this.resources.release(owner)
    throwIfAborted(signal)
  }
}
