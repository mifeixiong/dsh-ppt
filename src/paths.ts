import { realpathSync } from 'node:fs'
import { lstat, mkdir, readlink, realpath } from 'node:fs/promises'
import { basename, dirname, isAbsolute, join, relative, resolve, sep } from 'node:path'
import { PptError } from './errors.ts'

export interface ResolveWorkspacePathOptions {
  mustExist?: boolean
  kind?: 'file' | 'directory' | 'either'
  createParent?: boolean
}

// A Windows drive rooted path (`E:\dir\file`, `c:/dir/file`) or any rooted path
// (`/dir/file`, `\\server\share\file`, `//server/share/file`). Platform independent on
// purpose: on Windows a drive path would otherwise be parsed by `new URL` as an `e:`
// scheme and rejected as a non-HTTP URL before the filesystem branch is reached.
const DRIVE_ROOTED_PATH = /^[A-Za-z]:[\\/]/
const ROOTED_PATH = /^[\\/]/

export function isLocalFilesystemPath(input: string): boolean {
  return DRIVE_ROOTED_PATH.test(input) || ROOTED_PATH.test(input)
}

/**
 * Resolve the canonical form of a path even when its leaf does not exist yet: the
 * longest existing prefix goes through `realpath`, and the missing suffix is appended.
 * This is what makes a symlinked workspace root (for example a temp directory reached
 * through a junction) compare equal to the real paths `resolveWorkspacePath` returns.
 */
function canonicalizeExistingPrefix(input: string): string {
  let cursor = resolve(input)
  const suffix: string[] = []
  for (;;) {
    try {
      const real = realpathSync.native(cursor)
      return suffix.length === 0 ? real : join(real, ...suffix.reverse())
    } catch {
      const parent = dirname(cursor)
      if (parent === cursor) return resolve(input)
      suffix.push(basename(cursor))
      cursor = parent
    }
  }
}

function isContainedRelative(rel: string): boolean {
  return rel === '' || (!rel.startsWith(`..${sep}`) && rel !== '..' && !isAbsolute(rel))
}

/** Pure check for already-canonical paths: does `target` live under `root`? */
function isResolvedPathInside(root: string, target: string): boolean {
  return isContainedRelative(relative(root, target))
}

export function isPathInside(root: string, target: string): boolean {
  return isResolvedPathInside(canonicalizeExistingPrefix(root), canonicalizeExistingPrefix(target))
}

export function workspaceRelative(root: string, target: string): string {
  const canonicalRoot = canonicalizeExistingPrefix(root)
  const rel = relative(canonicalRoot, canonicalizeExistingPrefix(target))
  if (!isContainedRelative(rel)) {
    throw new PptError('PPT_PATH_OUTSIDE_WORKSPACE', `path is outside workspace: ${target}`)
  }
  return rel.split(sep).join('/') || '.'
}

async function nearestExistingParent(path: string): Promise<string> {
  let cursor = resolve(path)
  for (;;) {
    try {
      return await realpath(cursor)
    } catch {
      const parent = dirname(cursor)
      if (parent === cursor) throw new PptError('PPT_PATH_INVALID', `cannot resolve path parent: ${path}`)
      cursor = parent
    }
  }
}

/**
 * Walk every component of `candidate` below the canonical `root` and reject symbolic
 * links that cannot be resolved (dangling links, loops) or that resolve outside the
 * workspace. `realpath` alone is not enough: it fails on a dangling link, and a
 * nearest-existing-parent fallback would silently step over the link, letting a later
 * write follow it and create files outside the workspace. `lstat` sees the link itself,
 * and `readlink`/`realpath` decide whether it is safe to traverse.
 */
async function assertSafeSymlinks(root: string, candidate: string, input: string): Promise<void> {
  const rel = relative(root, candidate)
  if (rel === '') return
  const segments = rel.split(sep)
  let cursor = root
  for (let index = 0; index < segments.length; index += 1) {
    cursor = join(cursor, segments[index]!)
    let info
    try {
      info = await lstat(cursor)
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code
      // The component (and therefore everything below it) does not exist yet.
      if (code === 'ENOENT' || code === 'ENOTDIR') return
      throw new PptError('PPT_PATH_INVALID', `cannot inspect path component: ${input}`, { cause: error })
    }
    if (!info.isSymbolicLink()) continue
    try {
      await readlink(cursor)
    } catch (error) {
      throw new PptError('PPT_PATH_INVALID', `cannot read symbolic link: ${input}`, { cause: error })
    }
    let real: string
    try {
      real = await realpath(cursor)
    } catch (error) {
      throw new PptError('PPT_PATH_OUTSIDE_WORKSPACE', `path traverses a dangling symbolic link: ${input}`, { cause: error })
    }
    if (!isResolvedPathInside(root, real)) {
      throw new PptError('PPT_PATH_OUTSIDE_WORKSPACE', `path resolves outside workspace through a symlink: ${input}`)
    }
    // Continue below the resolved link target so a safe inner link followed by an
    // unsafe link (or a dangling one) is still caught component by component.
    const remaining = segments.slice(index + 1)
    if (remaining.length === 0) return
    await assertSafeSymlinks(root, join(real, ...remaining), input)
    return
  }
}

export async function resolveWorkspacePath(
  workspaceRoot: string,
  input: string,
  options: ResolveWorkspacePathOptions = {},
): Promise<string> {
  if (typeof input !== 'string' || input.trim().length === 0 || input.includes('\0')) {
    throw new PptError('PPT_PATH_INVALID', 'path must be a non-empty string without NUL bytes')
  }
  let root: string
  try {
    root = await realpath(resolve(workspaceRoot))
  } catch (error) {
    throw new PptError('PPT_PATH_INVALID', `cannot resolve workspace root: ${workspaceRoot}`, { cause: error })
  }
  const candidate = resolve(root, input)
  if (!isResolvedPathInside(root, candidate)) {
    throw new PptError('PPT_PATH_OUTSIDE_WORKSPACE', `path is outside workspace: ${input}`)
  }
  await assertSafeSymlinks(root, candidate, input)

  const existingParent = await nearestExistingParent(candidate)
  if (!isPathInside(root, existingParent)) {
    throw new PptError('PPT_PATH_OUTSIDE_WORKSPACE', `path resolves outside workspace through a symlink: ${input}`)
  }

  if (options.createParent) {
    await mkdir(dirname(candidate), { recursive: true })
    // Re-verify after the parent directory is created (written): a link swapped in
    // while mkdir ran must not let later writes leave the workspace.
    await assertSafeSymlinks(root, candidate, input)
    const verifiedParent = await nearestExistingParent(candidate)
    if (!isPathInside(root, verifiedParent)) {
      throw new PptError('PPT_PATH_OUTSIDE_WORKSPACE', `path resolves outside workspace after directory creation: ${input}`)
    }
  }

  if (options.mustExist) {
    let stat
    try {
      stat = await lstat(candidate)
    } catch (error) {
      throw new PptError('PPT_PATH_INVALID', `path does not exist: ${input}`, { cause: error })
    }
    const kind = options.kind ?? 'either'
    if (kind === 'file' && !stat.isFile()) {
      throw new PptError('PPT_PATH_INVALID', `path is not a regular file: ${input}`)
    }
    if (kind === 'directory' && !stat.isDirectory()) {
      throw new PptError('PPT_PATH_INVALID', `path is not a directory: ${input}`)
    }
    const resolvedExisting = await realpath(candidate)
    if (!isResolvedPathInside(root, resolvedExisting)) {
      throw new PptError('PPT_PATH_OUTSIDE_WORKSPACE', `path resolves outside workspace: ${input}`)
    }
    return resolvedExisting
  }
  // Return the canonical form of the longest existing prefix so callers compare and
  // report paths consistently even when the workspace root itself is a symlink.
  return canonicalizeExistingPrefix(candidate)
}
