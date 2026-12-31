import JSZip from 'jszip'
import type { TrackChangeType } from '../types/trackChanges'
import {
  childElements,
  localName,
  parseXmlDocument,
  wordNamespaceFor,
  wordNamespaces,
} from './docxPackage'
import { trackChangeEndMarker, trackChangeStartMarker } from './trackChangeMarkers'

const documentPart = 'word/document.xml'

const revisionTypes: Readonly<Record<string, TrackChangeType>> = {
  ins: 'insertion',
  del: 'deletion',
  moveFrom: 'moveFrom',
  moveTo: 'moveTo',
}

export interface DocxTrackChangesRenderingResult {
  arrayBuffer: ArrayBuffer
  hasWarnings: boolean
}

function isWordElement(element: Element): boolean {
  return wordNamespaces.has(element.namespaceURI ?? '')
}

function renameWordElement(element: Element, newLocalName: string): Element {
  const documentNode = element.ownerDocument
  const namespace = element.namespaceURI ?? ''
  const qualifiedName = element.prefix ? `${element.prefix}:${newLocalName}` : newLocalName
  const replacement = documentNode.createElementNS(namespace, qualifiedName)
  for (const attribute of Array.from(element.attributes)) {
    replacement.setAttributeNode(attribute.cloneNode(true) as Attr)
  }
  while (element.firstChild) replacement.appendChild(element.firstChild)
  element.parentNode?.replaceChild(replacement, element)
  return replacement
}

function makeDeletionContentVisible(element: Element): Element {
  let current = element
  if (!isWordElement(current)) return current
  const name = localName(current)
  if (name === 'del' || name === 'moveFrom') {
    current = renameWordElement(current, 'ins')
  } else if (name === 'delText') {
    current = renameWordElement(current, 't')
  }
  for (const child of childElements(current)) {
    makeDeletionContentVisible(child)
  }
  return current
}

function containsTable(element: Element): boolean {
  return Array.from(element.getElementsByTagName('*')).some((child) =>
    isWordElement(child) && localName(child) === 'tbl')
}

function createMarkerRun(documentNode: XMLDocument, wordNamespace: string, marker: string): Element {
  const run = documentNode.createElementNS(wordNamespace, 'w:r')
  const text = documentNode.createElementNS(wordNamespace, 'w:t')
  text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve')
  text.textContent = marker
  run.appendChild(text)
  return run
}

function insertRunIntoParagraph(paragraph: Element, run: Element, atStart: boolean): void {
  if (!atStart) {
    paragraph.appendChild(run)
    return
  }
  const properties = childElements(paragraph).find((child) =>
    isWordElement(child) && localName(child) === 'pPr')
  if (properties) paragraph.insertBefore(run, properties.nextSibling)
  else paragraph.insertBefore(run, paragraph.firstChild)
}

function insertMarkers(revision: Element, order: number, documentNode: XMLDocument, wordNamespace: string): void {
  const startRun = createMarkerRun(documentNode, wordNamespace, trackChangeStartMarker(order))
  const endRun = createMarkerRun(documentNode, wordNamespace, trackChangeEndMarker(order))
  const directParagraphs = childElements(revision).filter((child) =>
    isWordElement(child) && localName(child) === 'p')
  const firstParagraph = directParagraphs[0]
  const lastParagraph = directParagraphs[directParagraphs.length - 1]
  if (firstParagraph && lastParagraph) {
    insertRunIntoParagraph(firstParagraph, startRun, true)
    insertRunIntoParagraph(lastParagraph, endRun, false)
    return
  }
  revision.insertBefore(startRun, revision.firstChild)
  revision.appendChild(endRun)
}

function applyTrackChangeMarkers(documentNode: XMLDocument): number {
  const root = documentNode.documentElement
  if (!root) return 0
  const wordNamespace = wordNamespaceFor(documentNode)
  const state = { nextOrder: 0, insertedMarkers: 0 }

  function visit(parent: Node, insideRevision: boolean): void {
    for (const child of childElements(parent as Element)) {
      const inWord = isWordElement(child)
      const name = localName(child)
      const isRevision = inWord && name in revisionTypes
      if (isRevision && !insideRevision) {
        const order = state.nextOrder
        state.nextOrder += 1
        let revision = child
        if (name === 'del' || name === 'moveFrom') {
          revision = makeDeletionContentVisible(revision)
        } else {
          for (const revisionChild of childElements(revision)) {
            makeDeletionContentVisible(revisionChild)
          }
        }
        if (!containsTable(revision)) {
          insertMarkers(revision, order, documentNode, wordNamespace)
          state.insertedMarkers += 1
        }
        continue
      }
      visit(child, insideRevision || isRevision)
    }
  }

  visit(root, false)
  return state.insertedMarkers
}

export async function prepareDocxTrackChangesForRendering(
  arrayBuffer: ArrayBuffer,
  shouldApply: boolean,
): Promise<DocxTrackChangesRenderingResult> {
  if (!shouldApply) return { arrayBuffer, hasWarnings: false }
  try {
    const zip = await JSZip.loadAsync(arrayBuffer)
    const documentFile = zip.file(documentPart)
    if (!documentFile) return { arrayBuffer, hasWarnings: false }
    const documentNode = parseXmlDocument(await documentFile.async('string'))
    const inserted = applyTrackChangeMarkers(documentNode)
    if (inserted === 0) return { arrayBuffer, hasWarnings: false }
    zip.file(documentPart, new XMLSerializer().serializeToString(documentNode))
    const rewritten = await zip.generateAsync({ type: 'arraybuffer' })
    return { arrayBuffer: rewritten, hasWarnings: false }
  } catch {
    return { arrayBuffer, hasWarnings: true }
  }
}
