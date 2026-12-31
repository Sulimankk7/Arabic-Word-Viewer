import JSZip from 'jszip'
import type {
  DocxDirectionSourcePart,
  DocxDirectionWarning,
  ResolvedDocxDirection,
  ResolvedDocxParagraphMetadata,
  ResolvedDocxPartMetadata,
  ResolvedDocxTableMetadata,
} from '../types/docxDirection'
import {
  childElements,
  localName,
  parseXmlDocument,
  wordNamespaces,
  wordNamespaceFor,
} from './docxPackage'

export interface DocxDirectionMarkerEntry {
  part: ResolvedDocxParagraphMetadata['part']
  paragraph: ResolvedDocxParagraphMetadata
  table?: ResolvedDocxTableMetadata
}

export interface PreparedDocxDirectionMarkers {
  arrayBuffer: ArrayBuffer
  markerPrefix: string
  markers: Map<string, DocxDirectionMarkerEntry>
  warnings: DocxDirectionWarning[]
  hasWarnings: boolean
}

export interface DocxDirectionDecorationResult {
  html: string
  usedTokens: Set<string>
  warnings: DocxDirectionWarning[]
}

function isWordElement(element: Element): boolean {
  return wordNamespaces.has(element.namespaceURI ?? '')
}

function directWordChildren(element: Element, name?: string): Element[] {
  return childElements(element).filter((child) =>
    isWordElement(child) && (name === undefined || localName(child) === name))
}

function firstDirectWordChild(element: Element, name: string): Element | undefined {
  return directWordChildren(element, name)[0]
}

function addWarning(
  warnings: DocxDirectionWarning[],
  part: DocxDirectionSourcePart,
  code: DocxDirectionWarning['code'],
  message: string,
  details: { path?: string; element?: string; value?: string } = {},
): void {
  warnings.push({
    code,
    message,
    part,
    ...(details.path ? { path: details.path } : {}),
    ...(details.element ? { element: details.element } : {}),
    ...(details.value !== undefined ? { value: details.value } : {}),
  })
}

function createNonce(): string {
  const cryptoApi = globalThis.crypto
  if (cryptoApi && typeof cryptoApi.randomUUID === 'function') {
    return cryptoApi.randomUUID().replace(/-/g, '')
  }
  return `${Date.now().toString(36)}${Math.random().toString(36).slice(2)}`
}

function createMarkerPrefix(nonce: string): string {
  return `AWVDIR${nonce}P`
}

function createMarkerRun(documentNode: XMLDocument, paragraph: Element, marker: string): Element {
  const namespace = wordNamespaceFor(documentNode)
  const prefix = paragraph.prefix ? `${paragraph.prefix}:` : ''
  const run = documentNode.createElementNS(namespace, `${prefix}r`)
  const text = documentNode.createElementNS(namespace, `${prefix}t`)
  text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve')
  text.textContent = marker
  run.appendChild(text)
  return run
}

function insertMarkerIntoParagraph(paragraph: Element, run: Element): void {
  const properties = firstDirectWordChild(paragraph, 'pPr')
  if (properties) paragraph.insertBefore(run, properties.nextSibling)
  else paragraph.insertBefore(run, paragraph.firstChild)
}

function incrementSegment(counts: Map<string, number>, name: string): string {
  const index = counts.get(name) ?? 0
  counts.set(name, index + 1)
  return `${name}[${index}]`
}

interface InjectionState {
  documentNode: XMLDocument
  prefix: string
  nextIndex: number
  markers: Map<string, DocxDirectionMarkerEntry>
  paragraphs: Map<string, ResolvedDocxParagraphMetadata>
  tablesByParagraphPath: Map<string, ResolvedDocxTableMetadata>
  warnings: DocxDirectionWarning[]
}

function insertMarkerAtParagraph(path: string, paragraph: Element, state: InjectionState): void {
  const paragraphMetadata = state.paragraphs.get(path)
  if (!paragraphMetadata) return
  const table = state.tablesByParagraphPath.get(path)
  const hasParagraphMetadata = paragraphMetadata.direction.value !== undefined
    || paragraphMetadata.alignment.value !== undefined
  const hasTableMetadata = table?.direction.value !== undefined
  if (!hasParagraphMetadata && !hasTableMetadata) return

  const token = `${state.prefix}${state.nextIndex}END`
  state.nextIndex += 1
  state.markers.set(token, {
    part: paragraphMetadata.part,
    paragraph: paragraphMetadata,
    ...(table ? { table } : {}),
  })
  insertMarkerIntoParagraph(paragraph, createMarkerRun(state.documentNode, paragraph, token))
}

function walkBlockContainer(
  container: Element,
  path: string,
  state: InjectionState,
): void {
  const counts = new Map<string, number>()
  for (const child of childElements(container)) {
    if (!isWordElement(child)) continue
    const name = localName(child)
    if (name === 'p') {
      const paragraphPath = `${path}/${incrementSegment(counts, 'p')}`
      insertMarkerAtParagraph(paragraphPath, child, state)
      continue
    }
    if (name === 'tbl') {
      injectTable(child, `${path}/${incrementSegment(counts, 'tbl')}`, state)
      continue
    }
    walkBlockContainer(child, `${path}/${incrementSegment(counts, name)}`, state)
  }
}

function injectTable(tableElement: Element, path: string, state: InjectionState): void {
  let rowIndex = 0
  for (const row of directWordChildren(tableElement, 'tr')) {
    const rowPath = `${path}/tr[${rowIndex}]`
    let cellIndex = 0
    for (const cell of directWordChildren(row, 'tc')) {
      const cellPath = `${rowPath}/tc[${cellIndex}]`
      walkBlockContainer(cell, cellPath, state)
      cellIndex += 1
    }
    rowIndex += 1
  }
}

function buildTableAssociation(
  part: ResolvedDocxPartMetadata,
  warnings: DocxDirectionWarning[],
): Map<string, ResolvedDocxTableMetadata> {
  const firstParagraphByTable = new Map<string, string>()
  for (const paragraph of part.paragraphs) {
    if (!paragraph.tableId || firstParagraphByTable.has(paragraph.tableId)) continue
    firstParagraphByTable.set(paragraph.tableId, paragraph.path)
  }
  const result = new Map<string, ResolvedDocxTableMetadata>()
  for (const table of part.tables) {
    const path = firstParagraphByTable.get(table.id)
    if (!path) {
      if (table.direction.value !== undefined) {
        addWarning(
          warnings,
          table.part,
          'unmapped-table',
          'Table direction metadata could not be associated with a source paragraph marker.',
          { path: table.path, element: 'tbl' },
        )
      }
      continue
    }
    result.set(path, table)
  }
  return result
}

function injectIntoWordPart(
  documentNode: XMLDocument,
  part: ResolvedDocxPartMetadata,
  state: InjectionState,
): boolean {
  const root = documentNode.documentElement
  if (!root) return false
  const paragraphs = new Map(part.paragraphs.map((paragraph) => [paragraph.path, paragraph]))
  const tablesByParagraphPath = buildTableAssociation(part, state.warnings)
  const partState: InjectionState = {
    ...state,
    paragraphs,
    tablesByParagraphPath,
  }
  if (part.part === 'document') {
    const body = firstDirectWordChild(root, 'body')
    if (!body) return false
    walkBlockContainer(body, 'body', partState)
    state.nextIndex = partState.nextIndex
    return true
  }
  const noteName = part.part === 'footnotes' ? 'footnote' : 'endnote'
  const noteCounts = new Map<string, number>()
  for (const note of directWordChildren(root, noteName)) {
    walkBlockContainer(note, `${part.part}/${incrementSegment(noteCounts, noteName)}`, partState)
  }
  state.nextIndex = partState.nextIndex
  return true
}

export async function prepareDocxDirectionMarkers(
  arrayBuffer: ArrayBuffer,
  resolved: ResolvedDocxDirection,
): Promise<PreparedDocxDirectionMarkers> {
  const warnings: DocxDirectionWarning[] = []
  const markers = new Map<string, DocxDirectionMarkerEntry>()
  try {
    const zip = await JSZip.loadAsync(arrayBuffer)
    const partEntries: Array<{ part: ResolvedDocxPartMetadata; file: JSZip.JSZipObject; xml: string; documentNode: XMLDocument }> = []
    for (const part of [
      resolved.parts.document,
      resolved.parts.footnotes,
      resolved.parts.endnotes,
    ]) {
      if (!part) continue
      const fallbackPath = part.part === 'document'
        ? 'word/document.xml'
        : `word/${part.part}.xml`
      const partPath = zip.file(part.partPath) ? part.partPath : fallbackPath
      const file = zip.file(partPath)
      if (!file) continue
      try {
        const xml = await file.async('string')
        const documentNode = parseXmlDocument(xml)
        partEntries.push({ part, file, xml, documentNode })
      } catch {
        addWarning(
          warnings,
          part.part,
          'unreadable-part',
          'Direction markers could not be prepared because the OOXML part could not be parsed.',
          { path: partPath, element: 'document' },
        )
      }
    }

    let nonce = createNonce()
    let prefix = createMarkerPrefix(nonce)
    while (partEntries.some((entry) => entry.xml.includes(prefix))) {
      nonce = createNonce()
      prefix = createMarkerPrefix(nonce)
    }

    const state: InjectionState = {
      documentNode: partEntries[0]?.documentNode ?? parseXmlDocument('<document/>'),
      prefix,
      nextIndex: 0,
      markers,
      paragraphs: new Map(),
      tablesByParagraphPath: new Map(),
      warnings,
    }

    let changed = false
    for (const entry of partEntries) {
      state.documentNode = entry.documentNode
      if (!injectIntoWordPart(entry.documentNode, entry.part, state)) continue
      zip.file(entry.file.name, new XMLSerializer().serializeToString(entry.documentNode))
      changed = true
    }

    const output = changed ? await zip.generateAsync({ type: 'arraybuffer' }) : arrayBuffer
    return {
      arrayBuffer: output,
      markerPrefix: prefix,
      markers,
      warnings,
      hasWarnings: warnings.length > 0,
    }
  } catch {
    addWarning(
      warnings,
      'package',
      'unreadable-package',
      'Direction markers could not be prepared because the DOCX package could not be read.',
      { path: 'package' },
    )
    return {
      arrayBuffer,
      markerPrefix: '',
      markers,
      warnings,
      hasWarnings: true,
    }
  }
}

function closestParagraphBlock(element: Element | null): Element | null {
  return element?.closest('p, h1, h2, h3, h4, h5, h6, li, blockquote, td, th') ?? null
}

interface MarkerOccurrence {
  start: number
  end: number
  token?: string
  entry?: DocxDirectionMarkerEntry
}

function findMarkerOccurrences(
  text: string,
  markerPrefix: string,
  markers: ReadonlyMap<string, DocxDirectionMarkerEntry>,
  warnings: DocxDirectionWarning[],
): MarkerOccurrence[] {
  const occurrences: MarkerOccurrence[] = []
  let searchFrom = 0
  while (searchFrom < text.length) {
    const prefixIndex = text.indexOf(markerPrefix, searchFrom)
    if (prefixIndex < 0) break
    const afterPrefixIndex = prefixIndex + markerPrefix.length
    const suffix = text.slice(afterPrefixIndex)
    const complete = /^(\d+)END/.exec(suffix)
    if (complete) {
      const token = `${markerPrefix}${complete[0]}`
      const end = afterPrefixIndex + complete[0].length
      const entry = markers.get(token)
      if (!entry) {
        addWarning(
          warnings,
          'package',
          'unmapped-marker',
          'An internal direction marker could not be matched to extracted metadata.',
          { path: 'html' },
        )
      }
      occurrences.push({ start: prefixIndex, end, token, ...(entry ? { entry } : {}) })
      searchFrom = end
      continue
    }

    const partialDigits = /^(\d+)(?:E(?:N)?)?/.exec(suffix)
    const partialEnding = /^(?:END|EN|E)(?![A-Za-z])/.exec(suffix)
    const partial = partialDigits?.[0] ?? partialEnding?.[0] ?? ''
    if (partial.length > 0 || suffix.length === 0) {
      const end = afterPrefixIndex + partial.length
      addWarning(
        warnings,
        'package',
        'malformed-marker',
        'An internal direction marker was malformed or incomplete and was removed without applying metadata.',
        { path: 'html', element: 'direction-marker', ...(partial ? { value: partial } : {}) },
      )
      occurrences.push({ start: prefixIndex, end })
      searchFrom = end
      continue
    }

    // This is not a marker-shaped token (for example, ordinary prose that
    // contains the prefix followed by words). Preserve it untouched.
    searchFrom = afterPrefixIndex
  }
  return occurrences
}

function removeRangesFromTextNodes(
  nodes: Text[],
  occurrences: MarkerOccurrence[],
): void {
  const nodeRanges = new Map<Text, Array<{ start: number; end: number }>>()
  let offset = 0
  for (const node of nodes) {
    const text = node.textContent ?? ''
    const nodeStart = offset
    const nodeEnd = nodeStart + text.length
    for (const occurrence of occurrences) {
      if (occurrence.end <= nodeStart || occurrence.start >= nodeEnd) continue
      const start = Math.max(occurrence.start, nodeStart) - nodeStart
      const end = Math.min(occurrence.end, nodeEnd) - nodeStart
      if (end <= start) continue
      const ranges = nodeRanges.get(node) ?? []
      ranges.push({ start, end })
      nodeRanges.set(node, ranges)
    }
    offset = nodeEnd
  }

  for (const [node, ranges] of nodeRanges) {
    let text = node.textContent ?? ''
    ranges.sort((left, right) => right.start - left.start)
    for (const range of ranges) {
      text = `${text.slice(0, range.start)}${text.slice(range.end)}`
    }
    node.textContent = text
  }
}

function setMetadataAttribute(
  element: Element,
  name: string,
  value: string,
  warnings: DocxDirectionWarning[],
  part: DocxDirectionSourcePart,
  path: string,
): void {
  const existing = element.getAttribute(name)
  if (existing === null) {
    element.setAttribute(name, value)
    return
  }
  if (existing !== value) {
    addWarning(
      warnings,
      part,
      'conflicting-metadata',
      `Conflicting ${name} metadata was found while associating source paragraph information.`,
      { path, element: element.tagName.toLowerCase(), value },
    )
  }
}

export function decorateDocxDirectionHtml(
  html: string,
  markerPrefix: string,
  markers: ReadonlyMap<string, DocxDirectionMarkerEntry>,
): DocxDirectionDecorationResult {
  const warnings: DocxDirectionWarning[] = []
  const usedTokens = new Set<string>()
  if (!markerPrefix) {
    return { html, usedTokens, warnings }
  }

  const parsed = new DOMParser().parseFromString(`<html><body>${html}</body></html>`, 'text/html')
  const body = parsed.body
  if (!body) return { html, usedTokens, warnings }

  // Group text nodes by their nearest containing block so a marker split
  // across inline formatting boundaries can still be matched, without ever
  // joining text across paragraph/list-item/table-cell boundaries.
  const groups = new Map<Element, Text[]>()
  const collectTextNodes = (node: Node): void => {
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType === 3) {
        const textNode = child as Text
        const block = closestParagraphBlock(textNode.parentElement) ?? body
        const existing = groups.get(block)
        if (existing) existing.push(textNode)
        else groups.set(block, [textNode])
      } else {
        collectTextNodes(child)
      }
    }
  }
  collectTextNodes(body)

  let changed = false
  const paragraphAssignments = new WeakMap<Element, string>()
  const tableAssignments = new WeakMap<Element, string>()

  for (const [groupKey, nodes] of groups) {
    const combined = nodes.map((node) => node.textContent ?? '').join('')
    if (!combined.includes(markerPrefix)) continue

    const occurrences = findMarkerOccurrences(combined, markerPrefix, markers, warnings)
    if (occurrences.length === 0) continue
    changed = true
    removeRangesFromTextNodes(nodes, occurrences)

    const targetBlock = groupKey === body ? null : groupKey
    const firstParent = nodes[0]?.parentElement ?? null
    for (const occurrence of occurrences) {
      if (!occurrence.token || !occurrence.entry) continue
      const entry = occurrence.entry
      usedTokens.add(occurrence.token)

      if (!targetBlock) {
        addWarning(
          warnings,
          entry.part,
          'unmapped-paragraph',
          'Source paragraph metadata could not be associated with a converted HTML block.',
          { path: entry.paragraph.path },
        )
      } else {
        const existingParagraph = paragraphAssignments.get(targetBlock)
        if (existingParagraph && existingParagraph !== entry.paragraph.id) {
          addWarning(
            warnings,
            entry.part,
            'conflicting-metadata',
            'Multiple source paragraphs mapped to the same converted HTML block; later metadata was not applied.',
            { path: entry.paragraph.path, element: targetBlock.tagName.toLowerCase() },
          )
        } else {
          paragraphAssignments.set(targetBlock, entry.paragraph.id)
          const direction = entry.paragraph.direction.value
          const alignment = entry.paragraph.alignment.value
          if (direction) setMetadataAttribute(targetBlock, 'data-awv-dir', direction, warnings, entry.part, entry.paragraph.path)
          if (alignment) setMetadataAttribute(targetBlock, 'data-awv-align', alignment, warnings, entry.part, entry.paragraph.path)
        }
      }

      if (entry.table) {
        const tableElement = targetBlock?.closest('table') ?? firstParent?.closest('table') ?? null
        const tableDirection = entry.table.direction.value
        if (!tableElement) {
          addWarning(
            warnings,
            entry.part,
            'unmapped-table',
            'Source table direction metadata could not be associated with a converted HTML table.',
            { path: entry.table.path },
          )
        } else {
          const existingTable = tableAssignments.get(tableElement)
          if (existingTable && existingTable !== entry.table.id) {
            addWarning(
              warnings,
              entry.part,
              'conflicting-metadata',
              'Multiple source tables mapped to the same converted HTML table; later metadata was not applied.',
              { path: entry.table.path, element: 'table' },
            )
          } else {
            tableAssignments.set(tableElement, entry.table.id)
            if (tableDirection) {
              setMetadataAttribute(tableElement, 'data-awv-dir', tableDirection, warnings, entry.part, entry.table.path)
            }
          }
        }
      }
    }
  }

  return {
    html: changed ? body.innerHTML : html,
    usedTokens,
    warnings,
  }
}

export function collectMissingDirectionMarkerWarnings(
  markers: ReadonlyMap<string, DocxDirectionMarkerEntry>,
  usedTokens: ReadonlySet<string>,
): DocxDirectionWarning[] {
  const warnings: DocxDirectionWarning[] = []
  for (const [token, entry] of markers) {
    if (usedTokens.has(token)) continue
    addWarning(
      warnings,
      entry.part,
      'unmapped-paragraph',
      'Source paragraph metadata was not found in converted HTML.',
      { path: entry.paragraph.path },
    )
    if (entry.table) {
      addWarning(
        warnings,
        entry.part,
        'unmapped-table',
        'Source table direction metadata was not found in converted HTML.',
        { path: entry.table.path },
      )
    }
  }
  return warnings
}
