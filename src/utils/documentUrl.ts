import { DOCX_EXTENSION, MAX_FILE_SIZE } from '../constants/file'
import type { UploadErrorCode } from '../types/file'

export type ValidatedDocumentUrl =
  | { valid: true; url: string; fileName: string }
  | { valid: false; error: UploadErrorCode }

export class DocumentDownloadError extends Error {
  readonly code: UploadErrorCode

  constructor(code: UploadErrorCode) {
    super(`Document download failed: ${code}`)
    this.name = 'DocumentDownloadError'
    this.code = code
  }
}

const maximumRedirects = 5
const redirectStatusCodes = new Set([301, 302, 303, 307, 308])
const blockedHostSuffixes = [
  '.localhost',
  '.localhost.localdomain',
  '.local',
  '.localdomain',
  '.internal',
  '.home.arpa',
  '.lan',
  '.intranet',
]
const blockedHostNames = new Set([
  'localhost',
  'localhost.localdomain',
  'ip6-localhost',
  'ip6-loopback',
  'loopback',
])

function normalizeHostname(hostname: string): string {
  return hostname.toLowerCase().replace(/\.+$/, '')
}

function parseIPv4(value: string): number | null {
  const parts = value.split('.')
  if (parts.length !== 4) return null

  let result = 0
  for (const part of parts) {
    if (!/^(?:0|[1-9]\d{0,2})$/.test(part)) return null
    const byte = Number(part)
    if (byte > 255) return null
    result = ((result << 8) | byte) >>> 0
  }
  return result
}

function ipv4InPrefix(value: number, base: number, prefixLength: number): boolean {
  const mask = prefixLength === 0 ? 0 : (0xffffffff << (32 - prefixLength)) >>> 0
  return (value & mask) === (base & mask)
}

const blockedIPv4Ranges: ReadonlyArray<readonly [string, number]> = [
  ['0.0.0.0', 8], // Unspecified / current network
  ['10.0.0.0', 8], // Private
  ['100.64.0.0', 10], // Shared address space / CGNAT
  ['127.0.0.0', 8], // Loopback
  ['169.254.0.0', 16], // Link-local
  ['172.16.0.0', 12], // Private
  ['192.0.0.0', 24], // IETF protocol assignments
  ['192.0.2.0', 24], // Documentation TEST-NET-1
  ['192.88.99.0', 24], // Deprecated 6to4 relay
  ['192.168.0.0', 16], // Private
  ['198.18.0.0', 15], // Benchmarking
  ['198.51.100.0', 24], // Documentation TEST-NET-2
  ['203.0.113.0', 24], // Documentation TEST-NET-3
  ['224.0.0.0', 4], // Multicast
  ['240.0.0.0', 4], // Reserved / broadcast
].map(([address, prefixLength]) => [address as string, prefixLength as number] as const)

function isBlockedIPv4(value: number): boolean {
  return blockedIPv4Ranges.some(([base, prefixLength]) => {
    const parsedBase = parseIPv4(base)
    return parsedBase !== null && ipv4InPrefix(value, parsedBase, prefixLength)
  })
}

function parseIPv6(value: string): bigint | null {
  if (!value || value.includes('%')) return null

  const doubleColonParts = value.split('::')
  if (doubleColonParts.length > 2) return null

  const parseGroups = (input: string): number[] | null => {
    if (!input) return []
    const rawParts = input.split(':')
    const groups: number[] = []
    for (let index = 0; index < rawParts.length; index += 1) {
      const part = rawParts[index] ?? ''
      if (part.includes('.')) {
        if (index !== rawParts.length - 1) return null
        const ipv4 = parseIPv4(part)
        if (ipv4 === null) return null
        groups.push((ipv4 >>> 16) & 0xffff, ipv4 & 0xffff)
        continue
      }
      if (!/^[0-9a-f]{1,4}$/i.test(part)) return null
      groups.push(Number.parseInt(part, 16))
    }
    return groups
  }

  let groups: number[] | null
  if (doubleColonParts.length === 1) {
    groups = parseGroups(value)
    if (groups?.length !== 8) return null
  } else {
    const left = parseGroups(doubleColonParts[0] ?? '')
    const right = parseGroups(doubleColonParts[1] ?? '')
    if (!left || !right) return null
    const missing = 8 - left.length - right.length
    if (missing < 1) return null
    groups = [...left, ...Array.from({ length: missing }, () => 0), ...right]
  }

  let result = 0n
  for (const group of groups) result = (result << 16n) | BigInt(group)
  return result
}

function ipv6InPrefix(value: bigint, prefix: bigint, prefixLength: number): boolean {
  const shift = BigInt(128 - prefixLength)
  return (value >> shift) === (prefix >> shift)
}

const blockedIPv6Prefixes: ReadonlyArray<readonly [bigint, number]> = [
  [0x00000000000000000000000000000000n, 96], // ::/96 (unspecified, loopback, IPv4-compatible)
  [0x0064ff9b000100000000000000000000n, 48], // 64:ff9b:1::/48 (local-use NAT64)
  [0x01000000000000000000000000000000n, 64], // 100::/64 (discard-only)
  [0x20010000000000000000000000000000n, 23], // 2001::/23 (IETF assignments, Teredo, benchmarking)
  [0x20010db8000000000000000000000000n, 32], // 2001:db8::/32 (documentation)
  [0x20020000000000000000000000000000n, 16], // 2002::/16 (6to4)
  [0xfc000000000000000000000000000000n, 7], // fc00::/7 (unique local)
  [0xfe800000000000000000000000000000n, 10], // fe80::/10 (link-local)
  [0xfec00000000000000000000000000000n, 10], // fec0::/10 (deprecated site-local)
  [0xff000000000000000000000000000000n, 8], // ff00::/8 (multicast)
]

const ipv4MappedIPv6Prefix = 0x00000000000000000000ffff00000000n
const nat64WellKnownPrefix = 0x0064ff9b000000000000000000000000n

function isBlockedIPv6(value: bigint): boolean {
  if (ipv6InPrefix(value, ipv4MappedIPv6Prefix, 96)) {
    return isBlockedIPv4(Number(value & 0xffffffffn) >>> 0)
  }
  if (ipv6InPrefix(value, nat64WellKnownPrefix, 96)) {
    return isBlockedIPv4(Number(value & 0xffffffffn) >>> 0)
  }
  return blockedIPv6Prefixes.some(([prefix, prefixLength]) =>
    ipv6InPrefix(value, prefix, prefixLength))
}

function isBlockedHostname(hostname: string): boolean {
  if (hostname.startsWith('[') && hostname.endsWith(']')) {
    const parsed = parseIPv6(hostname.slice(1, -1))
    return parsed === null || isBlockedIPv6(parsed)
  }

  const normalized = normalizeHostname(hostname)
  if (!normalized || normalized.includes('%')) return true

  const ipv4 = parseIPv4(normalized)
  if (ipv4 !== null) return isBlockedIPv4(ipv4)

  // Numeric-looking hostnames that were not valid IPv4 literals are not accepted as domains.
  if (/^[0-9.]+$/.test(normalized)) return true

  if (blockedHostNames.has(normalized)) return true
  if (blockedHostSuffixes.some((suffix) => normalized.endsWith(suffix))) return true
  // Single-label hostnames depend on local search suffixes and are not valid public web hosts.
  if (!normalized.includes('.')) return true

  return false
}

function fileNameFromUrl(url: URL): string {
  const segments = url.pathname.split('/')
  const rawName = segments[segments.length - 1] ?? ''
  let decoded: string
  try {
    decoded = decodeURIComponent(rawName)
  } catch {
    decoded = rawName
  }

  let name = decoded.replace(/[\\/\u0000-\u001f\u007f]/g, '_').trim()
  if (!name || name === '.' || name === '..') name = 'remote-document'
  if (!name.toLowerCase().endsWith(DOCX_EXTENSION)) name = `${name}${DOCX_EXTENSION}`
  return name
}

export function validateDocumentUrl(value: string): ValidatedDocumentUrl {
  const trimmed = value.trim()
  if (!trimmed) return { valid: false, error: 'invalid-url' }

  let parsed: URL
  try {
    parsed = new URL(trimmed)
  } catch {
    return { valid: false, error: 'invalid-url' }
  }

  if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') {
    return { valid: false, error: 'unsupported-protocol' }
  }

  // Host validation uses parsed IP values and range checks, not raw substring matching.
  // DNS names that later resolve to private/loopback addresses cannot be resolved in the browser.
  if (isBlockedHostname(parsed.hostname)) {
    return { valid: false, error: 'blocked-host' }
  }

  return { valid: true, url: parsed.href, fileName: fileNameFromUrl(parsed) }
}

async function fetchWithSafeRedirects(initialUrl: string, fetchImpl: typeof fetch): Promise<Response> {
  let currentUrl = initialUrl
  const visited = new Set([currentUrl])
  let redirectCount = 0

  while (true) {
    let response: Response
    try {
      response = await fetchImpl(currentUrl, { method: 'GET', redirect: 'manual' })
    } catch {
      throw new DocumentDownloadError('download-failed')
    }

    // Browsers expose manual redirects as opaque responses without a readable Location header.
    // Rejecting them prevents automatic redirects to unvalidated destinations.
    if (response.type === 'opaqueredirect' || response.status === 0) {
      throw new DocumentDownloadError('redirect-blocked')
    }

    if (redirectStatusCodes.has(response.status)) {
      if (redirectCount >= maximumRedirects) {
        throw new DocumentDownloadError('too-many-redirects')
      }

      const location = response.headers.get('location')
      if (!location) throw new DocumentDownloadError('unsafe-redirect')

      let nextUrl: string
      try {
        nextUrl = new URL(location, currentUrl).href
      } catch {
        throw new DocumentDownloadError('unsafe-redirect')
      }

      const validation = validateDocumentUrl(nextUrl)
      if (!validation.valid) throw new DocumentDownloadError('unsafe-redirect')
      if (visited.has(validation.url)) throw new DocumentDownloadError('too-many-redirects')

      visited.add(validation.url)
      currentUrl = validation.url
      redirectCount += 1
      continue
    }

    if (response.url) {
      const finalValidation = validateDocumentUrl(response.url)
      if (!finalValidation.valid) throw new DocumentDownloadError('unsafe-redirect')
    }

    return response
  }
}

async function readResponseBytes(response: Response): Promise<Uint8Array<ArrayBuffer>> {
  const contentLength = response.headers.get('content-length')
  if (contentLength !== null) {
    const declaredSize = Number(contentLength)
    if (Number.isFinite(declaredSize) && declaredSize > MAX_FILE_SIZE) {
      throw new DocumentDownloadError('too-large')
    }
  }

  if (response.body) {
    const reader = response.body.getReader()
    const chunks: Uint8Array[] = []
    let total = 0
    try {
      while (true) {
        const { done, value } = await reader.read()
        if (done) break
        if (!value) continue
        total += value.byteLength
        if (total > MAX_FILE_SIZE) {
          await reader.cancel()
          throw new DocumentDownloadError('too-large')
        }
        chunks.push(value)
      }
    } catch (error: unknown) {
      if (error instanceof DocumentDownloadError) throw error
      throw new DocumentDownloadError('download-failed')
    }

    if (total === 0) throw new DocumentDownloadError('empty-file')
    const bytes = new Uint8Array(total)
    let offset = 0
    for (const chunk of chunks) {
      bytes.set(chunk, offset)
      offset += chunk.byteLength
    }
    return bytes
  }

  let buffer: ArrayBuffer
  try {
    buffer = await response.arrayBuffer()
  } catch {
    throw new DocumentDownloadError('download-failed')
  }
  if (buffer.byteLength > MAX_FILE_SIZE) throw new DocumentDownloadError('too-large')
  if (buffer.byteLength === 0) throw new DocumentDownloadError('empty-file')
  return new Uint8Array(buffer)
}

export async function downloadDocxFromUrl(
  value: string,
  fetchImpl: typeof fetch = fetch,
): Promise<File> {
  const validation = validateDocumentUrl(value)
  if (!validation.valid) {
    throw new DocumentDownloadError(validation.error)
  }

  const response = await fetchWithSafeRedirects(validation.url, fetchImpl)
  if (!response.ok) {
    throw new DocumentDownloadError('http-error')
  }

  const bytes = await readResponseBytes(response)
  // Ignore remote Content-Type and Content-Disposition; existing validation checks the DOCX signature.
  return new File([bytes], validation.fileName, { type: '' })
}
