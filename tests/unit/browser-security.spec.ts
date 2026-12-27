import { describe, expect, it } from 'vitest'
import { isBlockedIp, validatePublicHttpUrl } from '../../src/browser-security.ts'
import { PptError } from '../../src/errors.ts'

describe('browser network policy', () => {
  it('blocks private, link-local, metadata, mapped, and local targets', async () => {
    for (const address of ['127.0.0.1', '10.0.0.1', '172.16.1.1', '192.168.1.1', '169.254.169.254', '::1', 'fd00:ec2::254', '::ffff:7f00:1']) {
      expect(isBlockedIp(address), address).toBe(true)
    }
    await expect(validatePublicHttpUrl('http://169.254.169.254/latest/meta-data')).rejects.toMatchObject({ code: 'BROWSER_URL_BLOCKED' })
    await expect(validatePublicHttpUrl('http://localhost/test')).rejects.toMatchObject({ code: 'BROWSER_URL_BLOCKED' })
    await expect(validatePublicHttpUrl('https://user:secret@example.com/')).rejects.toMatchObject({ code: 'BROWSER_URL_BLOCKED' })
    await expect(validatePublicHttpUrl('https://example.com:8443/')).rejects.toMatchObject({ code: 'BROWSER_URL_BLOCKED' })
  })

  it('blocks reserved IPv4 ranges and embedded IPv6 forms', () => {
    for (const address of [
      '0.0.0.0', '100.64.0.1', '192.0.0.8', '192.0.2.1', '192.88.99.1', '198.18.0.1', '198.19.255.254',
      '198.51.100.1', '203.0.113.1', '224.0.0.1', '240.0.0.1', '255.255.255.255',
      '::', '[::1]', 'fe80::1', 'ff02::1', '64:ff9b::7f00:1', '2002:7f00:1::', '2001:db8::1',
      '2001::1', '::ffff:127.0.0.1', '::ffff:10.0.0.1', '::127.0.0.1',
    ]) {
      expect(isBlockedIp(address), address).toBe(true)
    }
    for (const address of ['93.184.216.34', '2606:2800:220:1:248:1893:25c8:1946', '::ffff:93.184.216.34']) {
      expect(isBlockedIp(address), address).toBe(false)
    }
  })

  it('rejects bracketed IPv6 loopback URLs and wraps DNS failures as PptError', async () => {
    await expect(validatePublicHttpUrl('http://[::1]/')).rejects.toMatchObject({ code: 'BROWSER_URL_BLOCKED' })
    await expect(validatePublicHttpUrl('http://[fe80::1]/')).rejects.toMatchObject({ code: 'BROWSER_URL_BLOCKED' })
    let failure: unknown
    try {
      await validatePublicHttpUrl('https://definitely-not-real.invalid/deck.html')
    } catch (error) {
      failure = error
    }
    expect(failure).toBeInstanceOf(PptError)
    expect(failure).toMatchObject({ code: 'BROWSER_URL_BLOCKED' })
    expect((failure as PptError).message).toContain('cannot resolve host')
    expect((failure as PptError).cause).toBeDefined()
  })

  it('accepts public HTTP(S) addresses on standard ports', async () => {
    await expect(validatePublicHttpUrl('https://93.184.216.34/research')).resolves.toMatchObject({ protocol: 'https:' })
  })
})
