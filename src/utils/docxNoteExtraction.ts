import JSZip from 'jszip'
import type { ExtractedDocxEquation } from './docxEquationExtraction'
import { replaceDocxEquationMarkers } from './docxEquationExtraction'
import { replaceDocxMissingImageMarkers } from './docxRelationshipRepair'
import {
  childElements,
  findRelatedPartPath,
  localName,
  parseXmlDocument,
  relationshipsPathFor,
  wordAttribute,
  wordNamespaceFor,
  wordNamespaces,
} from './docxPackage'

const noteReferenceMarkerPrefix = 'AWVNOTEREFERENCE'
const noteBodyMarkerPrefix = 'AWVNOTEBODY'
const emptyRelationships = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
const validNoteId = /^-?\d{1,9}$/
const separatorTypes = new Set(['separator', 'continuationseparator', 'continuationnotice'])
const unsupportedNoteElements = new Set(['altChunk', 'object', 'pict', 'txbxContent'])

export type DocxNoteType = 'footnote' | 'endnote'

export interface ExtractedDocxNote {
  id: string
  contentHtml: string
}

export interface ExtractedDocxNotes {
  footnotes: ExtractedDocxNote[]
  endnotes: ExtractedDocxNote[]
}

export interface ExtractedDocxNoteReference {
  type: DocxNoteType
  noteId: string
}

export interface DocxNoteExtraction {
  arrayBuffer: ArrayBuffer
  notes: ExtractedDocxNotes
  references: ExtractedDocxNoteReference[]
  hasWarnings: boolean
}

interface NoteEntry {
  type: DocxNoteType
  id: string
  bodyIndex: number
  element: Element
  unsupported: boolean
}

interface NotePartDefinition {
  type: DocxNoteType
  elementName: 'footnote' | 'endnote'
  partPath: string
}

function emptyNotes(): ExtractedDocxNotes {
  return { footnotes: [], endnotes: [] }
}

function isNoteReference(element: Element): boolean {
  return wordNamespaces.has(element.namespaceURI ?? '')
    && (localName(element) === 'footnoteReference' || localName(element) === 'endnoteReference')
}

function createTextRun(documentNode: Document, wordNamespace: string, textValue: string): Element {
  const run = documentNode.createElementNS(wordNamespace, 'w:r')
  const text = documentNode.createElementNS(wordNamespace, 'w:t')
  text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve')
  text.textContent = textValue
  run.appendChild(text)
  return run
}

function replaceInlineElement(element: Element, replacement: Element): void {
  const parent = element.parentNode
  if (!parent) return
  const parentElement = parent.nodeType === 1 ? parent as Element : null
  const parentIsRun = parentElement !== null && localName(parentElement) === 'r'
  const container = parentIsRun ? parentElement.parentNode : parent
  if (container) container.insertBefore(replacement, parentIsRun ? parentElement : element)
  parent.removeChild(element)
  if (parentIsRun && parentElement) {
    const meaningfulChildren = childElements(parentElement).filter((child) => localName(child) !== 'rPr')
    const hasText = Array.from(parentElement.childNodes).some((node) =>
      node.nodeType === 3 && Boolean(node.textContent?.trim()))
    if (meaningfulChildren.length === 0 && !hasText) parentElement.parentNode?.removeChild(parentElement)
  }
}

function cloneDocument(documentNode: XMLDocument): XMLDocument {
  return documentNode.cloneNode(true) as XMLDocument
}

function copyNamespaceDeclarations(target: Element, source: Element): void {
  for (const attribute of Array.from(source.attributes)) {
    if (!attribute.name.startsWith('xmlns')) continue
    if (target.hasAttribute(attribute.name)) continue
    target.setAttribute(attribute.name, attribute.value)
  }
}

function createMarkerParagraph(documentNode: Document, wordNamespace: string, marker: string): Element {
  const paragraph = documentNode.createElementNS(wordNamespace, 'w:p')
  paragraph.appendChild(createTextRun(documentNode, wordNamespace, marker))
  return paragraph
}

function splitNoteHtml(html: string, partEntries: NoteEntry[]): Map<number, string> {
  const result = new Map<number, string>()
  const pattern = /<p>\s*AWVNOTEBODY(\d+)END\s*<\/p>/g
  const matches = Array.from(html.matchAll(pattern))
  const expectedIndexes = new Set(partEntries.map((entry) => entry.bodyIndex))

  for (let index = 0; index < matches.length; index += 1) {
    const match = matches[index]
    if (!match || match.index === undefined) continue
    const bodyIndex = Number(match[1])
    if (!expectedIndexes.has(bodyIndex)) continue
    const contentStart = match.index + match[0].length
    const nextMatch = matches[index + 1]
    const contentEnd = nextMatch?.index ?? html.length
    result.set(bodyIndex, html.slice(contentStart, contentEnd).trim())
  }

  for (const entry of partEntries) {
    if (!result.has(entry.bodyIndex)) result.set(entry.bodyIndex, '')
  }
  return result
}

function hasVisibleNoteContent(html: string): boolean {
  return html
    .replace(/<[^>]*>/g, '')
    .replace(/&nbsp;|&#160;/gi, ' ')
    .trim().length > 0
}

async function convertNotePart(
  sourceBuffer: ArrayBuffer,
  baseZip: JSZip,
  templateDocument: XMLDocument,
  part: NotePartDefinition,
  partEntries: NoteEntry[],
  equations: Record<string, ExtractedDocxEquation>,
  hasWarnings: { value: boolean },
): Promise<Map<number, string>> {
  const result = new Map<number, string>()
  try {
    const syntheticDocument = cloneDocument(templateDocument)
    const syntheticRoot = syntheticDocument.documentElement
    if (!syntheticRoot) throw new Error('Missing synthetic document root.')
    const body = childElements(syntheticRoot).find((element) => localName(element) === 'body')
    if (!body) throw new Error('Missing synthetic document body.')
    const sourceRoot = partEntries[0]?.element.ownerDocument?.documentElement
    if (sourceRoot) copyNamespaceDeclarations(syntheticRoot, sourceRoot)
    while (body.firstChild) body.removeChild(body.firstChild)
    const wordNamespace = wordNamespaceFor(syntheticDocument)

    for (const entry of partEntries) {
      body.appendChild(createMarkerParagraph(syntheticDocument, wordNamespace, `${noteBodyMarkerPrefix}${entry.bodyIndex}END`))
      for (const child of childElements(entry.element)) {
        const imported = typeof syntheticDocument.importNode === 'function'
          ? syntheticDocument.importNode(child, true)
          : child.cloneNode(true)
        body.appendChild(imported)
      }
    }

    const syntheticZip = await JSZip.loadAsync(sourceBuffer)
    syntheticZip.file('word/document.xml', new XMLSerializer().serializeToString(syntheticDocument))
    const noteRelsFile = baseZip.file(relationshipsPathFor(part.partPath))
    const noteRels = noteRelsFile ? await noteRelsFile.async('string') : emptyRelationships
    syntheticZip.file('word/_rels/document.xml.rels', noteRels)

    const { default: mammoth } = await import('mammoth')
    const syntheticBuffer = await syntheticZip.generateAsync({ type: 'arraybuffer' })
    const nodeBufferConstructor = (globalThis as {
      Buffer?: { from(value: ArrayBuffer): Uint8Array }
    }).Buffer
    const conversionInput = nodeBufferConstructor
      ? { buffer: nodeBufferConstructor.from(syntheticBuffer) }
      : { arrayBuffer: syntheticBuffer }
    const conversion = await mammoth.convertToHtml(
      conversionInput as { arrayBuffer: ArrayBuffer },
      { externalFileAccess: false, styleMap: ['u => u'] },
    )
    if (conversion.messages.some((message) => message.type === 'warning' || message.type === 'error')) {
      hasWarnings.value = true
    }
    const html = replaceDocxMissingImageMarkers(replaceDocxEquationMarkers(conversion.value, equations))
    return splitNoteHtml(html, partEntries)
  } catch {
    hasWarnings.value = true
    return result
  }
}

function contentTypeFor(id: string, contentHtml: string, unsupported: boolean): ExtractedDocxNote {
  let html = contentHtml
  if (!hasVisibleNoteContent(html)) {
    html = unsupported ? '<p>[Unsupported note content]</p>' : '<p></p>'
  } else if (unsupported) {
    html += '<p>[Unsupported note content]</p>'
  }
  return { id, contentHtml: html }
}

export async function extractDocxNotes(
  arrayBuffer: ArrayBuffer,
  equations: Record<string, ExtractedDocxEquation> = {},
): Promise<DocxNoteExtraction> {
  const notes = emptyNotes()
  const references: ExtractedDocxNoteReference[] = []
  const hasWarnings = { value: false }
  try {
    const zip = await JSZip.loadAsync(arrayBuffer)
    const documentFile = zip.file('word/document.xml')
    if (!documentFile) return { arrayBuffer, notes, references, hasWarnings: false }

    const documentNode = parseXmlDocument(await documentFile.async('string'))
    const documentWordNamespace = wordNamespaceFor(documentNode)
    const referenceElements = Array.from(documentNode.getElementsByTagName('*')).filter(isNoteReference)
    for (const referenceElement of referenceElements) {
      const type: DocxNoteType = localName(referenceElement) === 'footnoteReference' ? 'footnote' : 'endnote'
      const noteId = wordAttribute(referenceElement, 'id')
      let replacement: Element
      if (noteId && validNoteId.test(noteId)) {
        const marker = `${noteReferenceMarkerPrefix}${references.length + 1}END`
        references.push({ type, noteId })
        replacement = createTextRun(documentNode, documentWordNamespace, marker)
      } else {
        hasWarnings.value = true
        replacement = createTextRun(documentNode, documentWordNamespace, '[?]')
      }
      replaceInlineElement(referenceElement, replacement)
    }

    const footnotesPath = await findRelatedPartPath(zip, 'word/', 'footnotes', 'word/footnotes.xml')
    const endnotesPath = await findRelatedPartPath(zip, 'word/', 'endnotes', 'word/endnotes.xml')
    const partDefinitions: NotePartDefinition[] = [
      { type: 'footnote', elementName: 'footnote', partPath: footnotesPath },
      { type: 'endnote', elementName: 'endnote', partPath: endnotesPath },
    ]
    const availableParts = partDefinitions.filter((part) => Boolean(zip.file(part.partPath)))
    if (referenceElements.length === 0 && availableParts.length === 0) {
      return { arrayBuffer, notes, references, hasWarnings: false }
    }

    const entries: NoteEntry[] = []
    const seenIds: Record<DocxNoteType, Set<string>> = { footnote: new Set(), endnote: new Set() }

    for (const part of availableParts) {
      const file = zip.file(part.partPath)
      if (!file) continue
      let partDocument: XMLDocument
      try {
        partDocument = parseXmlDocument(await file.async('string'))
      } catch {
        hasWarnings.value = true
        continue
      }
      const partRoot = partDocument.documentElement
      if (!partRoot) continue
      const partWordNamespace = wordNamespaceFor(partDocument)
      const partEntries: NoteEntry[] = []
      const noteElements = childElements(partRoot).filter((element) => localName(element) === part.elementName)
      for (const noteElement of noteElements) {
        const noteType = wordAttribute(noteElement, 'type')?.toLowerCase()
        if (noteType && noteType !== 'normal') {
          if (!separatorTypes.has(noteType)) hasWarnings.value = true
          continue
        }
        const id = wordAttribute(noteElement, 'id')
        if (!id || !validNoteId.test(id) || seenIds[part.type].has(id)) {
          hasWarnings.value = true
          continue
        }
        seenIds[part.type].add(id)

        let unsupported = false
        const nestedReferences = Array.from(noteElement.getElementsByTagName('*')).filter(isNoteReference)
        for (const nestedReference of nestedReferences) {
          hasWarnings.value = true
          replaceInlineElement(nestedReference, createTextRun(partDocument, partWordNamespace, '[?]'))
        }
        for (const descendant of Array.from(noteElement.getElementsByTagName('*'))) {
          if (unsupportedNoteElements.has(localName(descendant))) {
            unsupported = true
            hasWarnings.value = true
          }
        }
        const entry: NoteEntry = {
          type: part.type,
          id,
          bodyIndex: entries.length,
          element: noteElement,
          unsupported,
        }
        partEntries.push(entry)
        entries.push(entry)
      }
      if (partEntries.length === 0) continue
      const partContents = await convertNotePart(
        arrayBuffer,
        zip,
        documentNode,
        part,
        partEntries,
        equations,
        hasWarnings,
      )
      for (const entry of partEntries) {
        const contentHtml = partContents.get(entry.bodyIndex) ?? ''
        const note = contentTypeFor(entry.id, contentHtml, entry.unsupported)
        if (part.type === 'footnote') notes.footnotes.push(note)
        else notes.endnotes.push(note)
      }
    }

    // Numbering and display order follow first reference occurrence in the
    // document, matching Word's footnote/endnote semantics. Unreferenced
    // definitions remain available after referenced notes in source order.
    const noteByKey = new Map<string, ExtractedDocxNote>()
    for (const note of notes.footnotes) noteByKey.set(`footnote:${note.id}`, note)
    for (const note of notes.endnotes) noteByKey.set(`endnote:${note.id}`, note)
    const entryByKey = new Map<string, NoteEntry>()
    for (const entry of entries) entryByKey.set(`${entry.type}:${entry.id}`, entry)
    const orderedFootnotes: ExtractedDocxNote[] = []
    const orderedEndnotes: ExtractedDocxNote[] = []
    const usedKeys = new Set<string>()
    for (const reference of references) {
      const key = `${reference.type}:${reference.noteId}`
      if (!entryByKey.has(key)) {
        hasWarnings.value = true
        continue
      }
      if (usedKeys.has(key)) continue
      usedKeys.add(key)
      const note = noteByKey.get(key)
      if (!note) continue
      if (reference.type === 'footnote') orderedFootnotes.push(note)
      else orderedEndnotes.push(note)
    }
    for (const note of notes.footnotes) {
      const key = `footnote:${note.id}`
      if (!usedKeys.has(key)) orderedFootnotes.push(note)
    }
    for (const note of notes.endnotes) {
      const key = `endnote:${note.id}`
      if (!usedKeys.has(key)) orderedEndnotes.push(note)
    }

    let outputBuffer = arrayBuffer
    if (referenceElements.length > 0) {
      zip.file('word/document.xml', new XMLSerializer().serializeToString(documentNode))
      outputBuffer = await zip.generateAsync({ type: 'arraybuffer' })
    }
    return {
      arrayBuffer: outputBuffer,
      notes: { footnotes: orderedFootnotes, endnotes: orderedEndnotes },
      references,
      hasWarnings: hasWarnings.value,
    }
  } catch {
    return { arrayBuffer, notes: emptyNotes(), references: [], hasWarnings: true }
  }
}

export function replaceDocxNoteMarkers(html: string, extraction: DocxNoteExtraction): string {
  let result = html
  extraction.references.forEach((reference, index) => {
    const marker = `${noteReferenceMarkerPrefix}${index + 1}END`
    result = result.split(marker).join(
      `<a data-awv-note-placeholder="${reference.type}" data-awv-note-id="${reference.noteId}"></a>`,
    )
  })
  return result
}
