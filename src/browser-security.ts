import { lookup } from 'node:dns/promises'
import { isIP } from 'node:net'
import { PptError } from './errors.ts'

function ipv4Parts(address: string): number[] | undefined {
  const parts = address.split('.').map(Number)
  return parts.length === 4 && parts.every(part => Number.isInteger(part) && part >= 0 && part <= 255) ? parts : undefined
}

function ipv6Hextets(address: string): number[] | undefined {
  const zoneIndex = address.indexOf('%')
  const bare = zoneIndex === -1 ? address : address.slice(0, zoneIndex)
  // An embedded dotted IPv4 tail (::ffff:127.0.0.1) becomes two hextets first.
  let normalized = bare
  const lastColon = bare.lastIndexOf(':')
  if (lastColon !== -1 && bare.includes('.', lastColon)) {
    const v4 = ipv4Parts(bare.slice(lastColon + 1))
    if (v4 === undefined) return undefined
    normalized = `${bare.slice(0, lastColon + 1)}${((v4[0]! << 8) | v4[1]!).toString(16)}:${((v4[2]! << 8) | v4[3]!).toString(16)}`
  }
  const halves = normalized.split('::')
  if (halves.length > 2) return undefined
  const parseGroups = (part: string): number[] | undefined => {
    if (part === '') return []
    const groups = part.split(':')
    if (groups.some(group => !/^[0-9a-f]{1,4}$/iu.test(group))) return undefined
    return groups.map(group => Number.parseInt(group, 16))
  }
  const left = parseGroups(halves[0]!)
  if (left === undefined) return undefined
  if (halves.length === 1) return left.length === 8 ? left : undefined
  const right = parseGroups(halves[1]!)
  if (right === undefined || left.length + right.length > 7) return undefined
  return [...left, ...Array.from({ length: 8 - left.length - right.length }, () => 0), ...right]
}

function embeddedIpv4(high: number, low: number): string {
  return `${high >> 8}.${high & 255}.${low >> 8}.${low & 255}`
}

function isBlockedIpv4(v4: readonly number[]): boolean {
  const [a, b, c] = v4 as [number, number, number, number]
  return a === 0 // "this" network 0.0.0.0/8
    || a === 10 // private 10.0.0.0/8
    || a === 100 && b >= 64 && b <= 127 // carrier-grade NAT 100.64.0.0/10
    || a === 127 // loopback 127.0.0.0/8
    || a === 169 && b === 254 // link-local 169.254.0.0/16
    || a === 172 && b >= 16 && b <= 31 // private 172.16.0.0/12
    || a === 192 && b === 0 && (c === 0 || c === 2) // IETF assignments 192.0.0.0/24 and TEST-NET-1 192.0.2.0/24
    || a === 192 && b === 88 && c === 99 // deprecated 6to4 relay anycast 192.88.99.0/24
    || a === 192 && b === 168 // private 192.168.0.0/16
    || a === 198 && (b === 18 || b === 19) // benchmarking 198.18.0.0/15
    || a === 198 && b === 51 && c === 100 // TEST-NET-2 198.51.100.0/24
    || a === 203 && b === 0 && c === 113 // TEST-NET-3 203.0.113.0/24
    || a >= 224 // multicast 224.0.0.0/4, reserved 240.0.0.0/4 and broadcast
}

export function isBlockedIp(address: string): boolean {
  let normalized = address.trim().toLowerCase()
  if (normalized.startsWith('[') && normalized.endsWith(']')) normalized = normalized.slice(1, -1)
  normalized = normalized.split('%')[0]!
  const v4 = ipv4Parts(normalized)
  if (v4 !== undefined) return isBlockedIpv4(v4)
  if (isIP(normalized) !== 6) return true
  const hextets = ipv6Hextets(normalized)
  if (hextets === undefined) return true
  // IPv4-mapped (::ffff:0:0/96) and IPv4-compatible (::/96) addresses carry an IPv4
  // destination in the low 32 bits; judge that address, not the wrapper.
  if (hextets.slice(0, 5).every(part => part === 0)
    && (hextets[5] === 0xffff || hextets[5] === 0 && hextets.slice(6).some(part => part !== 0))) {
    return isBlockedIp(embeddedIpv4(hextets[6]!, hextets[7]!))
  }
  if (hextets.every(part => part === 0)) return true // unspecified ::
  if (hextets.slice(0, 7).every(part => part === 0) && hextets[7] === 1) return true // loopback ::1
  const first = hextets[0]!
  if ((first & 0xfe00) === 0xfc00) return true // unique local fc00::/7
  if ((first & 0xffc0) === 0xfe80) return true // link local fe80::/10
  if ((first & 0xff00) === 0xff00) return true // multicast ff00::/8
  // NAT64 well-known prefix 64:ff9b::/96 embeds an IPv4 destination.
  if (hextets[0] === 0x64 && hextets[1] === 0xff9b && hextets.slice(2, 6).every(part => part === 0)) {
    return isBlockedIp(embeddedIpv4(hextets[6]!, hextets[7]!))
  }
  // 6to4 2002::/16 embeds the IPv4 address in hextets 1..2.
  if (hextets[0] === 0x2002) return isBlockedIp(embeddedIpv4(hextets[1]!, hextets[2]!))
  if (hextets[0] === 0x2001 && hextets[1] === 0x0db8) return true // documentation 2001:db8::/32
  if (hextets[0] === 0x2001 && hextets[1] === 0x0000) return true // Teredo 2001::/32
  if (hextets[0] === 0x2001 && (hextets[1]! & 0xfff0) === 0x0010) return true // ORCHID 2001:10::/28
  if (hextets[0] === 0x2001 && (hextets[1]! & 0xfff0) === 0x0020) return true // ORCHIDv2 2001:20::/28
  return false
}

export async function validatePublicHttpUrl(input: string): Promise<URL> {
  if (input.length > 2_048) throw new PptError('BROWSER_URL_BLOCKED', 'URL exceeds 2048 characters')
  let url: URL
  try {
    url = new URL(input)
  } catch (error) {
    throw new PptError('BROWSER_URL_BLOCKED', `invalid URL: ${input}`, { cause: error })
  }
  if (url.protocol !== 'http:' && url.protocol !== 'https:') {
    throw new PptError('BROWSER_URL_BLOCKED', `only public HTTP(S) URLs are allowed: ${url.protocol}`)
  }
  if (url.username !== '' || url.password !== '') throw new PptError('BROWSER_URL_BLOCKED', 'URLs containing credentials are blocked')
  if (url.port !== '' && url.port !== '80' && url.port !== '443') throw new PptError('BROWSER_URL_BLOCKED', `non-standard port is blocked: ${url.port}`)
  const hostname = url.hostname.toLowerCase().replace(/\.$/, '')
  // WHATWG URLs keep the brackets around IPv6 literals in `hostname`; strip them
  // before `isIP`/`lookup` so `[::1]` is judged as an address instead of a hostname.
  const host = hostname.startsWith('[') && hostname.endsWith(']') ? hostname.slice(1, -1) : hostname
  if (host === 'localhost' || host.endsWith('.localhost') || host.endsWith('.local') || host.endsWith('.internal')) {
    throw new PptError('BROWSER_URL_BLOCKED', `local hostname is blocked: ${host}`)
  }
  const literal = isIP(host)
  let addresses: Array<{ address: string }>
  if (literal !== 0) {
    addresses = [{ address: host }]
  } else {
    try {
      addresses = await lookup(host, { all: true, verbatim: true })
    } catch (error) {
      // A resolver failure is a blocked target, not an internal error: without this
      // wrapper callers would see a raw ENOTFOUND/EAI_AGAIN and misclassify it.
      throw new PptError('BROWSER_URL_BLOCKED', `cannot resolve host: ${host}`, { cause: error })
    }
  }
  if (addresses.length === 0 || addresses.some(entry => isBlockedIp(entry.address))) {
    throw new PptError('BROWSER_URL_BLOCKED', `URL resolves to a blocked or non-public address: ${host}`)
  }
  return url
}
