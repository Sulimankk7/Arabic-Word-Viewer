const supportedImageTypes = new Set(['image/png', 'image/jpeg', 'image/gif', 'image/webp'])
const maximumImageDataUrlLength = 34_000_000

export function isSafeHyperlink(value: string): boolean {
  const href = value.trim()
  if (!href || /[\u0000-\u001f\u007f]/.test(href)) return false
  if (href.startsWith('#')) return href.length > 1

  try {
    const url = new URL(href)
    return ['https:', 'http:', 'mailto:'].includes(url.protocol)
  } catch {
    return false
  }
}

export function imageMimeTypeFromDataUrl(value: string): string | null {
  if (value.length > maximumImageDataUrlLength) return null
  const match = /^data:(image\/(?:png|jpeg|gif|webp));base64,([A-Za-z0-9+/]+={0,2})$/i.exec(value)
  if (!match?.[1] || !match[2] || !supportedImageTypes.has(match[1].toLowerCase())) return null
  const base64 = match[2]
  if (base64.length % 4 !== 0) return null
  try {
    const prefix = atob(base64.slice(0, 32))
    const bytes = Array.from(prefix, (character) => character.charCodeAt(0))
    const mimeType = match[1].toLowerCase()
    const validSignature = mimeType === 'image/png'
      ? bytes.slice(0, 8).join(',') === '137,80,78,71,13,10,26,10'
      : mimeType === 'image/jpeg'
        ? bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff
        : mimeType === 'image/gif'
          ? prefix.startsWith('GIF87a') || prefix.startsWith('GIF89a')
          : mimeType === 'image/webp'
            ? prefix.startsWith('RIFF') && prefix.slice(8, 12) === 'WEBP'
            : false
    return validSignature ? mimeType : null
  } catch {
    return null
  }
}
