import { createHash } from 'node:crypto'
import { mkdir, readFile, stat } from 'node:fs/promises'
import { basename, dirname, extname, join, relative } from 'node:path'
import { atomicWriteJson } from './atomic.ts'
import { PptError } from './errors.ts'
import { isPathInside, resolveWorkspacePath, workspaceRelative } from './paths.ts'

export interface ArtifactPaths {
  root: string
  outline: string
  designPlan: string
  html: string
  pptx: string
  assets: string
  images: string
  sourceManifest: string
  preview: string
  report: string
  visualReview: string
}

export function slugify(value: string): string {
  const slug = value.normalize('NFKC').toLowerCase()
    .replace(/[^\p{Letter}\p{Number}]+/gu, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 80)
  return slug || 'presentation'
}

/** Fixed file layout inside one artifact directory, independent of how it was allocated. */
export function artifactPathsForRoot(root: string): ArtifactPaths {
  const assets = join(root, 'assets')
  const images = join(assets, 'images')
  const preview = join(root, 'preview')
  return {
    root,
    outline: join(root, 'outline.json'),
    designPlan: join(root, 'design-plan.json'),
    html: join(root, 'deck.html'),
    pptx: join(root, 'deck.pptx'),
    assets,
    images,
    sourceManifest: join(assets, 'source-manifest.json'),
    preview,
    report: join(root, 'report.json'),
    visualReview: join(root, 'visual-review.json'),
  }
}

export async function allocateArtifactDirectory(
  workspace: string,
  title: string,
  outputRoot = 'ppt-output',
): Promise<ArtifactPaths> {
  const resolvedOutputRoot = await resolveWorkspacePath(workspace, outputRoot, { createParent: true })
  await mkdir(resolvedOutputRoot, { recursive: true })
  const base = slugify(title)
  let root: string | undefined
  for (let suffix = 1; suffix <= 10_000; suffix += 1) {
    const candidate = join(resolvedOutputRoot, suffix === 1 ? base : `${base}-${suffix}`)
    try {
      await mkdir(candidate, { recursive: false })
      root = candidate
      break
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error
    }
  }
  if (root === undefined) throw new PptError('PPT_OUTPUT_EXISTS', `could not allocate artifact directory for ${base}`)
  const paths = artifactPathsForRoot(root)
  await Promise.all([mkdir(paths.images, { recursive: true }), mkdir(paths.preview, { recursive: true })])
  await atomicWriteJson(paths.sourceManifest, { version: 1, assets: [] })
  return paths
}

/**
 * Resolve one fixed path inside an existing artifact directory through the
 * workspace path guard, then require the result to stay under the artifact
 * root. `resolveWorkspacePath` alone only proves workspace containment; a
 * symlink could still point at a sibling directory (or an unrelated file)
 * inside the workspace and redirect writes or deletions there.
 */
async function resolveArtifactSubpath(
  workspace: string,
  root: string,
  candidate: string,
  options: { mustExist?: boolean; kind?: 'file' | 'directory' } = {},
): Promise<string> {
  const resolved = await resolveWorkspacePath(workspace, workspaceRelative(workspace, candidate), options)
  if (!isPathInside(root, resolved)) {
    throw new PptError('PPT_PATH_OUTSIDE_WORKSPACE', `artifact path resolves outside the artifact directory: ${basename(candidate)}`)
  }
  return resolved
}

async function artifactFilePresent(workspace: string, root: string, candidate: string): Promise<boolean> {
  try {
    await resolveArtifactSubpath(workspace, root, candidate, { mustExist: true, kind: 'file' })
    return true
  } catch (error) {
    // An escaping symlink is a boundary violation, not a missing marker.
    if (error instanceof PptError && error.code === 'PPT_PATH_OUTSIDE_WORKSPACE') throw error
    return false
  }
}

/**
 * Reopen an artifact directory a previous call already allocated, so a retried
 * `ppt_outline` updates the same outline.json / design-plan.json instead of
 * leaving `-2`, `-3` orphan directories behind. The existing source manifest is
 * kept; the directory layout is repaired when a subdirectory is missing.
 *
 * Reuse is deliberately narrow: the directory must live strictly below the
 * configured output root, must already carry an artifact marker (outline.json
 * or assets/source-manifest.json), and every fixed subpath must resolve back
 * inside that directory so symlinks cannot redirect writes or the stale-plan
 * cleanup outside it.
 */
export async function prepareExistingArtifactDirectory(
  workspace: string,
  artifactDir: string,
  outputRoot = 'ppt-output',
): Promise<ArtifactPaths> {
  const root = await resolveWorkspacePath(workspace, artifactDir, { mustExist: true, kind: 'directory' })
  const resolvedOutputRoot = await resolveWorkspacePath(workspace, outputRoot, { mustExist: true, kind: 'directory' })
  if (root === resolvedOutputRoot || !isPathInside(resolvedOutputRoot, root)) {
    throw new PptError('PPT_PATH_INVALID', `artifact_dir must be a subdirectory of the configured output root (${outputRoot}): ${artifactDir}`)
  }
  const paths = artifactPathsForRoot(root)
  // Validate every fixed subpath before touching the directory. This covers
  // assets/images/preview/source-manifest plus the sibling files a later tool
  // may write, so one unsafe symlink cannot survive the reuse boundary.
  const [outline, , assets, images, sourceManifest, preview] = await Promise.all([
    resolveArtifactSubpath(workspace, root, paths.outline),
    resolveArtifactSubpath(workspace, root, paths.designPlan),
    resolveArtifactSubpath(workspace, root, paths.assets),
    resolveArtifactSubpath(workspace, root, paths.images),
    resolveArtifactSubpath(workspace, root, paths.sourceManifest),
    resolveArtifactSubpath(workspace, root, paths.preview),
  ])
  await Promise.all([
    resolveArtifactSubpath(workspace, root, paths.html),
    resolveArtifactSubpath(workspace, root, paths.pptx),
    resolveArtifactSubpath(workspace, root, paths.report),
    resolveArtifactSubpath(workspace, root, paths.visualReview),
  ])
  const [hasOutline, hasManifest] = await Promise.all([
    artifactFilePresent(workspace, root, outline),
    artifactFilePresent(workspace, root, sourceManifest),
  ])
  if (!hasOutline && !hasManifest) {
    throw new PptError('PPT_PATH_INVALID', `artifact_dir does not look like a PPT artifact directory (missing outline.json and assets/source-manifest.json): ${artifactDir}`)
  }
  await Promise.all([mkdir(images, { recursive: true }), mkdir(preview, { recursive: true })])
  // Re-check after creating directories: a link swapped in while mkdir ran must
  // not redirect the manifest write or later outline/plan writes.
  await Promise.all([
    resolveArtifactSubpath(workspace, root, assets, { mustExist: true, kind: 'directory' }),
    resolveArtifactSubpath(workspace, root, images, { mustExist: true, kind: 'directory' }),
    resolveArtifactSubpath(workspace, root, preview, { mustExist: true, kind: 'directory' }),
  ])
  if (!hasManifest) await atomicWriteJson(sourceManifest, { version: 1, assets: [] })
  return paths
}

export interface SourceAssetRecord {
  original_url: string
  source_page: string
  fetched_at: string
  author: string | null
  license: string
  license_url: string | null
  local_path: string
  sha256: string
}

interface SourceManifestDocument {
  version: 1
  assets: SourceAssetRecord[]
}

export class SourceManifest {
  private queue: Promise<void> = Promise.resolve()

  constructor(private readonly workspace: string, readonly path: string) {}

  append(record: Omit<SourceAssetRecord, 'local_path' | 'sha256'> & { localFile: string }): Promise<SourceAssetRecord> {
    let resolveResult!: (value: SourceAssetRecord) => void
    let rejectResult!: (reason: unknown) => void
    const result = new Promise<SourceAssetRecord>((resolve, reject) => { resolveResult = resolve; rejectResult = reject })
    this.queue = this.queue.then(async () => {
      const localFile = await resolveWorkspacePath(this.workspace, record.localFile, { mustExist: true, kind: 'file' })
      const digest = createHash('sha256').update(await readFile(localFile)).digest('hex')
      const item: SourceAssetRecord = {
        original_url: record.original_url,
        source_page: record.source_page,
        fetched_at: record.fetched_at,
        author: record.author,
        license: record.license || 'unknown',
        license_url: record.license_url,
        local_path: workspaceRelative(dirname(this.path), localFile),
        sha256: digest,
      }
      let document: SourceManifestDocument = { version: 1, assets: [] }
      try {
        document = JSON.parse(await readFile(this.path, 'utf8')) as SourceManifestDocument
      } catch {
        // A new manifest is created below.
      }
      document.assets.push(item)
      await atomicWriteJson(this.path, document, { overwrite: true })
      resolveResult(item)
    }).catch(rejectResult)
    return result
  }
}

export async function assertFileLimit(path: string, maxBytes: number): Promise<void> {
  const file = await stat(path)
  if (!file.isFile()) throw new PptError('PPT_PATH_INVALID', `not a regular file: ${basename(path)}`)
  if (file.size > maxBytes) throw new PptError('PPT_RESOURCE_LIMIT', `${basename(path)} exceeds ${maxBytes} bytes`)
}

export function safeAssetFilename(title: string, url: URL, fallback = 'image'): string {
  const requested = basename(url.pathname)
  const extension = extname(requested).toLowerCase()
  const safeExtension = /^\.(?:png|jpe?g|webp|gif|svg)$/.test(extension) ? extension : '.img'
  return `${slugify(title || fallback).slice(0, 60)}${safeExtension}`
}
