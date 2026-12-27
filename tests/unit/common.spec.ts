import { lstat, mkdir, readFile, rm, symlink, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { atomicWriteText } from '../../src/atomic.ts'
import { PptError } from '../../src/errors.ts'
import { isPathInside, resolveWorkspacePath, workspaceRelative } from '../../src/paths.ts'
import { redactText, redactValue } from '../../src/security.ts'
import { createTestWorkspace } from '../helpers/workspace.ts'

async function symlinksSupported(kind: 'file' | 'dir'): Promise<boolean> {
  const probe = await createTestWorkspace('dsh-ppt-symlink-probe-')
  try {
    if (kind === 'file') {
      await writeFile(join(probe.root, 'target.txt'), 'x')
      await symlink(join(probe.root, 'target.txt'), join(probe.root, 'link.txt'), 'file')
    } else {
      // Directory junctions work on Windows without elevation; POSIX uses dir symlinks.
      await mkdir(join(probe.root, 'target-dir'))
      await symlink(join(probe.root, 'target-dir'), join(probe.root, 'link-dir'), process.platform === 'win32' ? 'junction' : 'dir')
    }
    return true
  } catch {
    return false
  } finally {
    await probe.cleanup()
  }
}

// Windows only allows file symlinks for elevated or developer-mode users; directory
// junctions are available everywhere. Each symlink case runs where its link type works.
const canSymlinkFile = await symlinksSupported('file')
const canSymlinkDir = await symlinksSupported('dir')

describe('shared implementation boundaries', () => {
  it('writes a new file atomically and refuses overwrite by default', async () => {
    const workspace = await createTestWorkspace()
    try {
      const target = join(workspace.root, 'output.json')
      await atomicWriteText(target, 'first')
      await expect(atomicWriteText(target, 'second')).rejects.toMatchObject({ code: 'PPT_OUTPUT_EXISTS' })
      expect(await readFile(target, 'utf8')).toBe('first')
      await atomicWriteText(target, 'second', { overwrite: true })
      expect(await readFile(target, 'utf8')).toBe('second')
    } finally {
      await workspace.cleanup()
    }
  })

  it('rejects traversal and symlink escapes', async () => {
    const workspace = await createTestWorkspace()
    try {
      await expect(resolveWorkspacePath(workspace.root, '../escape.txt')).rejects.toBeInstanceOf(PptError)
      await writeFile(join(workspace.root, 'inside.txt'), 'ok')
      await expect(resolveWorkspacePath(workspace.root, 'inside.txt', { mustExist: true, kind: 'file' }))
        .resolves.toBe(join(workspace.root, 'inside.txt'))
    } finally {
      await workspace.cleanup()
    }
  })

  it.runIf(canSymlinkDir)('rejects dangling and outside directory symlinks before anything is written', async () => {
    const workspace = await createTestWorkspace()
    const outside = join(workspace.root, '..', `dsh-ppt-outside-${process.pid}-${Date.now()}`)
    await mkdir(outside, { recursive: true })
    const linkType = process.platform === 'win32' ? 'junction' : 'dir'
    try {
      // A dangling directory symlink: realpath fails, but mkdir -p below it would
      // create directories outside the workspace.
      await symlink(join(outside, 'missing'), join(workspace.root, 'dangling-dir'), linkType)
      await expect(resolveWorkspacePath(workspace.root, 'dangling-dir')).rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
      await expect(resolveWorkspacePath(workspace.root, 'dangling-dir/nested/out.txt', { createParent: true }))
        .rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
      await expect(lstat(join(outside, 'missing'))).rejects.toMatchObject({ code: 'ENOENT' })

      // A directory symlink to an existing outside directory.
      await symlink(outside, join(workspace.root, 'linked-out'), linkType)
      await expect(resolveWorkspacePath(workspace.root, 'linked-out/out.txt', { createParent: true }))
        .rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
      await expect(lstat(join(outside, 'out.txt'))).rejects.toMatchObject({ code: 'ENOENT' })
    } finally {
      await rm(outside, { recursive: true, force: true })
      await workspace.cleanup()
    }
  })

  it.runIf(canSymlinkFile)('rejects dangling and outside-pointing file symlinks before anything is written', async () => {
    const workspace = await createTestWorkspace()
    const outside = join(workspace.root, '..', `dsh-ppt-outside-${process.pid}-${Date.now()}`)
    await mkdir(outside, { recursive: true })
    try {
      // A dangling file symlink: realpath fails, but a write through it would create
      // the target outside the workspace.
      await symlink(join(outside, 'escaped.txt'), join(workspace.root, 'dangling'), 'file')
      await expect(resolveWorkspacePath(workspace.root, 'dangling')).rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
      await expect(resolveWorkspacePath(workspace.root, 'dangling/file.txt', { createParent: true }))
        .rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
      await expect(lstat(join(outside, 'escaped.txt'))).rejects.toMatchObject({ code: 'ENOENT' })
      await expect(lstat(join(outside, 'file.txt'))).rejects.toMatchObject({ code: 'ENOENT' })

      // An existing symlink pointing at a file outside the workspace.
      const outsideFile = join(outside, 'outside.txt')
      await writeFile(outsideFile, 'outside')
      await symlink(outsideFile, join(workspace.root, 'escape-link'), 'file')
      await expect(resolveWorkspacePath(workspace.root, 'escape-link', { mustExist: true, kind: 'file' }))
        .rejects.toMatchObject({ code: 'PPT_PATH_OUTSIDE_WORKSPACE' })
    } finally {
      await rm(outside, { recursive: true, force: true })
      await workspace.cleanup()
    }
  })

  it.runIf(canSymlinkDir)('normalizes a symlinked workspace root for resolution and relative paths', async () => {
    const workspace = await createTestWorkspace()
    const linkRoot = join(workspace.root, '..', `dsh-ppt-workspace-link-${process.pid}-${Date.now()}`)
    await symlink(workspace.root, linkRoot, process.platform === 'win32' ? 'junction' : 'dir')
    try {
      const inside = await resolveWorkspacePath(linkRoot, 'inside.txt', { createParent: true })
      expect(inside).toBe(join(workspace.root, 'inside.txt'))
      expect(workspaceRelative(linkRoot, inside)).toBe('inside.txt')
      expect(workspaceRelative(workspace.root, join(linkRoot, 'inside.txt'))).toBe('inside.txt')
      expect(isPathInside(linkRoot, inside)).toBe(true)
      await writeFile(inside, 'ok')
      await expect(resolveWorkspacePath(linkRoot, 'inside.txt', { mustExist: true, kind: 'file' })).resolves.toBe(inside)
    } finally {
      await rm(linkRoot, { force: true })
      await workspace.cleanup()
    }
  })

  it('redacts secrets in text and structured logs', () => {
    expect(redactText('Authorization: Bearer abc.def token=secret')).not.toContain('abc.def')
    expect(redactText('Authorization: Bearer abc.def token=secret')).not.toContain('secret')
    expect(redactValue({ apiKey: 'secret', nested: { url: 'https://x.test/?token=secret' } })).toEqual({
      apiKey: '[REDACTED]',
      nested: { url: 'https://x.test/?token=[REDACTED]' },
    })
    expect(redactText('https://user:hunter2@example.test/path')).toBe('https://[REDACTED]@example.test/path')
    expect(redactText('jwt eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.SflKxwRJSMeKKF2QT4fwpMeJf36POk6yJV_adQssw5c')).not.toContain('eyJ')
    expect(redactText('key AKIAIOSFODNN7EXAMPLE leaked')).not.toContain('AKIAIOSFODNN7EXAMPLE')
    expect(redactText('token ghp_abcdefghijklmnopqrstuvwxyz0123456789')).not.toContain('ghp_')
    expect(redactText('sk-proj-abcdefghijklmnopqrstuvwxyz012345')).not.toContain('sk-proj')
    expect(redactText('xoxb-1234567890-abcdefghij')).not.toContain('xoxb-')
    expect(redactText('password: hunter2')).not.toContain('hunter2')
    expect(redactText('-----BEGIN PRIVATE KEY-----\nMIIEvQIBADANBgkqhkiG9w0BAQEFAASC\n-----END PRIVATE KEY-----')).not.toContain('MIIEvQ')
    expect(redactValue({ refreshToken: 'secret', nested: { headers: { authorization: 'Bearer x' } } })).toEqual({
      refreshToken: '[REDACTED]',
      nested: { headers: { authorization: '[REDACTED]' } },
    })
  })
})
