import type JSZip from 'jszip'

export const wordNamespaces = new Set([
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/officeDocument/wordprocessingml/main',
])
export const defaultWordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
export const officeMathNamespaces = new Set([
  'http://schemas.openxmlformats.org/officeDocument/2006/math',
  'http://purl.oclc.org/ooxml/officeDocument/math',
])

export function localName(element: Element): string {
  const pieces = element.tagName.split(':')
  return element.localName || pieces[pieces.length - 1] || element.tagName
}

export function childElements(element: Element): Element[] {
  return Array.from(element.childNodes).filter((node): node is Element => node.nodeType === 1)
}

export function namespacedAttribute(
  element: Element | undefined,
  name: string,
  namespaces: readonly string[],
  prefix: string,
): string | undefined {
  if (!element) return undefined
  for (const namespace of namespaces) {
    const present = typeof element.hasAttributeNS === 'function'
      ? element.hasAttributeNS(namespace, name)
      : element.getAttributeNS(namespace, name) !== null
    if (!present) continue
    const value = element.getAttributeNS(namespace, name)
    if (value !== null) return value
  }
  const prefixed = element.getAttribute(`${prefix}:${name}`)
  if (prefixed !== null) return prefixed
  return element.getAttribute(name) ?? undefined
}

export function wordAttribute(element: Element | undefined, name: string): string | undefined {
  return namespacedAttribute(element, name, [...wordNamespaces], 'w')
}

export function wordNamespaceFor(documentNode: XMLDocument): string {
  const rootNamespace = documentNode.documentElement?.namespaceURI
  return rootNamespace && wordNamespaces.has(rootNamespace) ? rootNamespace : defaultWordNamespace
}

export function parseXmlDocument(xml: string): XMLDocument {
  const documentNode = new DOMParser().parseFromString(xml, 'application/xml')
  if (documentNode.getElementsByTagName('parsererror').length > 0) {
    throw new Error('The DOCX XML part could not be parsed.')
  }
  return documentNode
}

export function relationshipsPathFor(partPath: string): string {
  const slash = partPath.lastIndexOf('/')
  const directory = slash >= 0 ? partPath.slice(0, slash + 1) : ''
  const filename = partPath.slice(slash + 1)
  return `${directory}_rels/${filename}.rels`
}

function resolveTargetPath(baseDirectory: string, target: string): string {
  const raw = target.startsWith('/') ? target.slice(1) : `${baseDirectory}${target}`
  const segments: string[] = []
  for (const segment of raw.split('/')) {
    if (!segment || segment === '.') continue
    if (segment === '..') segments.pop()
    else segments.push(segment)
  }
  return segments.join('/')
}

export async function findRelatedPartPath(
  zip: JSZip,
  baseDirectory: string,
  relationshipTypeSuffix: string,
  fallbackPath: string,
): Promise<string> {
  const relationshipsFile = zip.file(`${baseDirectory}_rels/document.xml.rels`)
  if (!relationshipsFile) return fallbackPath
  try {
    const xml = await relationshipsFile.async('string')
    const documentNode = parseXmlDocument(xml)
    const relationships = Array.from(documentNode.getElementsByTagName('*'))
      .filter((element) => localName(element) === 'Relationship')
    for (const relationship of relationships) {
      const type = relationship.getAttribute('Type') ?? ''
      if (!type.endsWith(`/${relationshipTypeSuffix}`)) continue
      const target = relationship.getAttribute('Target')
      if (!target) continue
      const candidate = resolveTargetPath(baseDirectory, target)
      if (zip.file(candidate)) return candidate
    }
  } catch {
    return fallbackPath
  }
  return fallbackPath
}
