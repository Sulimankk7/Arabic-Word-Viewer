import JSZip from 'jszip'
import {
  defaultWordNamespace,
  findRelatedPartPath,
  localName,
  namespacedAttribute,
  parseXmlDocument,
  relationshipsPathFor,
  wordNamespaces,
  wordNamespaceFor,
} from './docxPackage'

const xmlNamespace = 'http://www.w3.org/XML/1998/namespace'
const officeRelationshipNamespaces = [
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  'http://purl.oclc.org/ooxml/officeDocument/relationships',
]
const missingImageMarkerPrefix = 'AWVMISSINGIMAGEFALLBACK'
const missingImageMarkerSuffix = 'END'
const missingImageMarkerPattern = new RegExp(`${missingImageMarkerPrefix}\\d+${missingImageMarkerSuffix}`, 'g')
const missingImageFallbackHtml = '<img data-awv-missing-image="true" alt="Image unavailable">'

interface DocxRelationship {
  target?: string
  targetMode?: string
}

interface RepairState {
  warning: { value: boolean }
  markerCounter: { value: number }
}

export interface DocxRelationshipRepairResult {
  arrayBuffer: ArrayBuffer
  hasWarnings: boolean
}

function optionalAttribute(element: Element, name: string): string | undefined {
  if (typeof element.hasAttribute === 'function' && !element.hasAttribute(name)) return undefined
  const value = element.getAttribute(name)
  return value ? value : undefined
}

function relationshipId(element: Element, name: 'embed' | 'link' | 'id'): string | undefined {
  const value = namespacedAttribute(element, name, officeRelationshipNamespaces, 'r')
  return value && value.length > 0 ? value : undefined
}

function resolvePartTarget(partPath: string, target: string): string {
  const slash = partPath.lastIndexOf('/')
  const baseDirectory = slash >= 0 ? partPath.slice(0, slash + 1) : ''
  const raw = target.startsWith('/') ? target.slice(1) : `${baseDirectory}${target}`
  const segments: string[] = []
  for (const segment of raw.split('/')) {
    if (!segment || segment === '.') continue
    if (segment === '..') segments.pop()
    else segments.push(segment)
  }
  return segments.join('/')
}

async function readRelationships(zip: JSZip, partPath: string): Promise<Map<string, DocxRelationship> | null> {
  const relationshipsFile = zip.file(relationshipsPathFor(partPath))
  if (!relationshipsFile) return new Map()
  try {
    const relationshipsDocument = parseXmlDocument(await relationshipsFile.async('string'))
    const relationships = new Map<string, DocxRelationship>()
    for (const element of Array.from(relationshipsDocument.getElementsByTagName('*'))) {
      if (localName(element) !== 'Relationship') continue
      const id = optionalAttribute(element, 'Id')
      if (!id) continue
      const target = optionalAttribute(element, 'Target')
      const targetMode = optionalAttribute(element, 'TargetMode')
      relationships.set(id, {
        ...(target ? { target } : {}),
        ...(targetMode ? { targetMode } : {}),
      })
    }
    return relationships
  } catch {
    // Do not guess at relationships when the relationship part itself is malformed.
    return null
  }
}

function imageReferenceIsMissing(
  blip: Element,
  zip: JSZip,
  partPath: string,
  relationships: ReadonlyMap<string, DocxRelationship>,
): boolean {
  const ids = [relationshipId(blip, 'embed'), relationshipId(blip, 'link')]
    .filter((id): id is string => Boolean(id))
  if (ids.length === 0) return false
  for (const id of ids) {
    const relationship = relationships.get(id)
    if (!relationship?.target) return true
    if ((relationship.targetMode ?? '').toLowerCase() === 'external') continue
    const targetPath = resolvePartTarget(partPath, relationship.target)
    if (!zip.file(targetPath)) return true
  }
  return false
}

function replaceDrawingWithMarker(
  documentNode: XMLDocument,
  drawing: Element,
  marker: string,
  wordNamespace: string,
): boolean {
  const parent = drawing.parentNode
  if (!parent) return false
  const text = documentNode.createElementNS(wordNamespace, 'w:t')
  text.setAttributeNS(xmlNamespace, 'xml:space', 'preserve')
  text.textContent = marker
  const parentElement = parent.nodeType === 1 ? parent as Element : null
  if (parentElement && wordNamespaces.has(parentElement.namespaceURI ?? '') && localName(parentElement) === 'r') {
    parent.insertBefore(text, drawing)
  } else {
    const run = documentNode.createElementNS(wordNamespace, 'w:r')
    run.appendChild(text)
    parent.insertBefore(run, drawing)
  }
  parent.removeChild(drawing)
  return true
}

function unwrapHyperlink(hyperlink: Element): boolean {
  const parent = hyperlink.parentNode
  if (!parent) return false
  while (hyperlink.firstChild) parent.insertBefore(hyperlink.firstChild, hyperlink)
  parent.removeChild(hyperlink)
  return true
}

function repairXmlPart(
  zip: JSZip,
  partPath: string,
  documentNode: XMLDocument,
  relationships: ReadonlyMap<string, DocxRelationship>,
  state: RepairState,
): boolean {
  let changed = false
  const wordNamespace = wordNamespaceFor(documentNode) || defaultWordNamespace
  const allElements = Array.from(documentNode.getElementsByTagName('*'))

  for (const element of allElements) {
    if (localName(element) !== 'drawing') continue
    const blips = [element, ...Array.from(element.getElementsByTagName('*'))]
      .filter((candidate) => localName(candidate) === 'blip')
    if (blips.length === 0) continue
    if (!blips.some((blip) => imageReferenceIsMissing(blip, zip, partPath, relationships))) continue
    state.markerCounter.value += 1
    const marker = `${missingImageMarkerPrefix}${state.markerCounter.value}${missingImageMarkerSuffix}`
    if (replaceDrawingWithMarker(documentNode, element, marker, wordNamespace)) {
      changed = true
      state.warning.value = true
    }
  }

  const hyperlinks = allElements.filter((element) =>
    localName(element) === 'hyperlink' && wordNamespaces.has(element.namespaceURI ?? ''))
  for (const hyperlink of hyperlinks) {
    const id = relationshipId(hyperlink, 'id')
    if (!id) continue
    const relationship = relationships.get(id)
    if (relationship?.target) continue
    if (unwrapHyperlink(hyperlink)) {
      changed = true
      state.warning.value = true
    }
  }

  return changed
}

export async function repairDocxRelationships(arrayBuffer: ArrayBuffer): Promise<DocxRelationshipRepairResult> {
  let zip: JSZip
  try {
    zip = await JSZip.loadAsync(arrayBuffer)
  } catch {
    return { arrayBuffer, hasWarnings: true }
  }
  const state: RepairState = {
    warning: { value: false },
    markerCounter: { value: 0 },
  }
  let changed = false

  const partPaths: string[] = []
  if (zip.file('word/document.xml')) partPaths.push('word/document.xml')
  const footnotesPath = await findRelatedPartPath(zip, 'word/', 'footnotes', 'word/footnotes.xml')
  if (zip.file(footnotesPath)) partPaths.push(footnotesPath)
  const endnotesPath = await findRelatedPartPath(zip, 'word/', 'endnotes', 'word/endnotes.xml')
  if (zip.file(endnotesPath)) partPaths.push(endnotesPath)

  for (const partPath of new Set(partPaths)) {
    const file = zip.file(partPath)
    if (!file) continue
    let documentNode: XMLDocument
    try {
      documentNode = parseXmlDocument(await file.async('string'))
    } catch {
      // Leave malformed XML untouched so the normal conversion path can report its fatal error.
      continue
    }
    const relationships = await readRelationships(zip, partPath)
    if (!relationships) continue
    if (repairXmlPart(zip, partPath, documentNode, relationships, state)) {
      zip.file(partPath, new XMLSerializer().serializeToString(documentNode))
      changed = true
    }
  }

  if (!changed) {
    return { arrayBuffer, hasWarnings: state.warning.value }
  }
  const rewritten = await zip.generateAsync({ type: 'arraybuffer' })
  return { arrayBuffer: rewritten, hasWarnings: state.warning.value }
}

export function replaceDocxMissingImageMarkers(html: string): string {
  return html.replace(missingImageMarkerPattern, missingImageFallbackHtml)
}
