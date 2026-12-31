import type {
  BlockContent,
  CanonicalDocument,
  CanonicalEquationSource,
  DocumentDirection,
  DocumentNote,
  ImageBlock,
  InlineContent,
  InlineImage,
  HyperlinkInline,
  ListBlock,
  NoteSectionsMetadata,
  TableBlock,
  TextAlignment,
  TextMark,
  TextRun,
  TrackChangeInline,
  TrackChangeKind,
} from '../types/canonicalDocument'
import type { ExtractedTrackChanges } from '../types/trackChanges'
import { imageMimeTypeFromDataUrl, isSafeHyperlink } from './documentSecurity'
import { trackChangeMarkerPattern } from './trackChangeMarkers'

export interface CanonicalDocumentConversion {
  document: CanonicalDocument
  hasWarnings: boolean
  imageResources: Record<string, string>
}

export interface CanonicalHtmlSerialization {
  html: string
  hasWarnings: boolean
}

export interface ImportedEquation {
  display: 'inline' | 'block'
  equation: CanonicalEquationSource
}

export interface ImportedNoteContent {
  id: string
  /** Sanitized note HTML extracted from the DOCX package. */
  html: string
}

export interface ImportedNotes {
  footnotes?: ImportedNoteContent[]
  endnotes?: ImportedNoteContent[]
}

const textMarkOrder: TextMark[] = ['bold', 'italic', 'underline', 'strikethrough', 'superscript', 'subscript']
const textMarks = new Set<TextMark>(textMarkOrder)
const allowedDirections = new Set<DocumentDirection>(['rtl', 'ltr', 'auto'])
const allowedAlignments = new Set<TextAlignment>(['left', 'right', 'center', 'justify', 'start', 'end'])
const maximumTableSpan = 1000
const validNoteId = /^-?\d{1,9}$/
const validBookmarkId = /^[A-Za-z0-9_][A-Za-z0-9_.:-]{0,127}$/
const trackChangeTypes = new Set<TrackChangeKind>(['insertion', 'deletion', 'moveFrom', 'moveTo'])

function parseTrackChangeKind(value: string | null): TrackChangeKind | null {
  return value && trackChangeTypes.has(value as TrackChangeKind) ? value as TrackChangeKind : null
}

function optionalTrackChangeMetadata(element: Element, attribute: string): string | undefined {
  const value = element.getAttribute(attribute)
  return typeof value === 'string' && value.length > 0 ? value : undefined
}

const markTags: Record<TextMark, string> = {
  bold: 'strong',
  italic: 'em',
  underline: 'u',
  strikethrough: 's',
  superscript: 'sup',
  subscript: 'sub',
}
const missingImageCounters = new WeakMap<object, number>()

function nextMissingImageResourceId(warnings: { value: boolean }): string {
  const next = (missingImageCounters.get(warnings) ?? 0) + 1
  missingImageCounters.set(warnings, next)
  return `missing-image-${next}`
}

type NoteType = 'footnote' | 'endnote'

type EquationResolution =
  | { status: 'none' }
  | { status: 'invalid' }
  | { status: 'valid'; display: 'inline' | 'block'; equation: CanonicalEquationSource; id?: string }

function optionalAttribute(element: Element, name: string): string | null {
  if (typeof element.hasAttribute === 'function' && !element.hasAttribute(name)) return null
  const value = element.getAttribute(name)
  return value === null ? null : value
}

function parseDirection(value: string | null): DocumentDirection | undefined {
  if (!value) return undefined
  const normalized = value.toLowerCase() as DocumentDirection
  return allowedDirections.has(normalized) ? normalized : undefined
}

function readDirection(
  element: Element,
  warnings: { value: boolean },
  allowAuto = true,
): DocumentDirection | undefined {
  const metadataRaw = optionalAttribute(element, 'data-awv-dir')
  const attributeRaw = optionalAttribute(element, 'dir')
  const metadataDirection = metadataRaw === null ? undefined : parseDirection(metadataRaw)
  const attributeDirection = attributeRaw === null ? undefined : parseDirection(attributeRaw)
  if (metadataRaw !== null && metadataDirection === undefined) warnings.value = true
  if (attributeRaw !== null && attributeDirection === undefined) warnings.value = true
  if (
    metadataDirection !== undefined
    && attributeDirection !== undefined
    && metadataDirection !== attributeDirection
  ) {
    warnings.value = true
  }
  const direction = metadataDirection ?? attributeDirection
  if (direction === 'auto' && !allowAuto) return undefined
  return direction
}

function parseAlignment(value: string | null): TextAlignment | undefined {
  if (!value) return undefined
  const normalized = value.toLowerCase() as TextAlignment
  return allowedAlignments.has(normalized) ? normalized : undefined
}

function readAlignment(element: Element, warnings: { value: boolean }): TextAlignment | undefined {
  const raw = optionalAttribute(element, 'data-awv-align')
  if (raw === null) return undefined
  const parsed = parseAlignment(raw)
  if (!parsed) warnings.value = true
  return parsed
}

function readLanguage(element: Element): string | undefined {
  const value = optionalAttribute(element, 'lang')
  return value && value.trim().length > 0 ? value : undefined
}

function descendantElements(root: Node): Element[] {
  const result: Element[] = []
  function visit(node: Node): void {
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType !== 1) continue
      result.push(child as Element)
      visit(child)
    }
  }
  visit(root)
  return result
}

function bookmarkIds(element: Element, warnings: { value: boolean }): string[] | undefined {
  const anchors = [optionalAttribute(element, 'id'), ...descendantElements(element)
    .filter((candidate) => candidate.tagName.toLowerCase() === 'a' && optionalAttribute(candidate, 'href') === null)
    .flatMap((candidate) => [optionalAttribute(candidate, 'id'), optionalAttribute(candidate, 'name')])]
    .filter((id): id is string => Boolean(id))
  const result: string[] = []
  for (const id of anchors) {
    if (!validBookmarkId.test(id)) {
      warnings.value = true
      continue
    }
    if (!result.includes(id)) result.push(id)
  }
  return result.length ? result : undefined
}

function presentationAttributes(
  element: Element,
  warnings: { value: boolean },
  allowAutoDirection = true,
): {
  language?: string
  direction?: DocumentDirection
  alignment?: TextAlignment
} {
  const language = readLanguage(element)
  const direction = readDirection(element, warnings, allowAutoDirection)
  const alignment = readAlignment(element, warnings)
  return {
    ...(language ? { language } : {}),
    ...(direction ? { direction } : {}),
    ...(alignment ? { alignment } : {}),
  }
}

function blockAttributes(element: Element, warnings: { value: boolean }): {
  bookmarkIds?: string[]
  language?: string
  direction?: DocumentDirection
  alignment?: TextAlignment
} {
  const ids = bookmarkIds(element, warnings)
  return {
    ...(ids ? { bookmarkIds: ids } : {}),
    ...presentationAttributes(element, warnings),
  }
}

function parseSpan(
  element: Element,
  attribute: 'colspan' | 'rowspan',
  warnings: { value: boolean },
): number | undefined {
  const value = optionalAttribute(element, attribute)
  if (value === null) return undefined
  const span = Number(value)
  if (!Number.isInteger(span) || span < 1 || span > maximumTableSpan) {
    warnings.value = true
    return undefined
  }
  return span > 1 ? span : undefined
}

function parseDimension(
  element: Element,
  attribute: 'width' | 'height',
  warnings: { value: boolean },
): number | undefined {
  const value = optionalAttribute(element, attribute)
  if (value === null) return undefined
  if (!/^\d{1,5}$/.test(value) || Number(value) < 1) {
    warnings.value = true
    return undefined
  }
  return Number(value)
}

function textRun(
  text: string,
  marks: TextMark[],
  language?: string,
  direction?: DocumentDirection,
): TextRun {
  const orderedMarks = textMarkOrder.filter((mark) => marks.includes(mark))
  return {
    type: 'text',
    text,
    ...(orderedMarks.length > 0 ? { marks: orderedMarks } : {}),
    ...(language ? { language } : {}),
    ...(direction ? { direction } : {}),
  }
}

function resolveEquation(
  element: Element,
  equations: Readonly<Record<string, ImportedEquation>>,
  warnings: { value: boolean },
): EquationResolution {
  const serializedDisplay = optionalAttribute(element, 'data-awv-equation')
  const equationIdAttribute = optionalAttribute(element, 'data-awv-equation-id')
  const displayAttribute = optionalAttribute(element, 'data-awv-display')

  if (serializedDisplay !== null) {
    const display = serializedDisplay.toLowerCase()
    if (display !== 'inline' && display !== 'block') return { status: 'invalid' }
    const latex = optionalAttribute(element, 'data-latex')
    if (!latex || latex.length > 10_000) return { status: 'invalid' }
    const sourceFormat = optionalAttribute(element, 'data-awv-equation-source-format')
    const originalOmml = optionalAttribute(element, 'data-awv-omml-source')
    let equation: CanonicalEquationSource
    if (sourceFormat === 'omml') {
      if (!originalOmml || originalOmml.length > 10_000) return { status: 'invalid' }
      equation = { format: 'omml', source: originalOmml, fallbackLatex: latex }
      warnings.value = true
    } else if (sourceFormat === null && originalOmml === null) {
      equation = { format: 'latex', source: latex }
    } else {
      return { status: 'invalid' }
    }
    let id: string | undefined
    if (equationIdAttribute !== null) {
      if (!validBookmarkId.test(equationIdAttribute)) return { status: 'invalid' }
      id = equationIdAttribute
    }
    return {
      status: 'valid',
      display,
      equation,
      ...(id ? { id } : {}),
    }
  }

  if (equationIdAttribute !== null) {
    if (!validBookmarkId.test(equationIdAttribute)) return { status: 'invalid' }
    const imported = equations[equationIdAttribute]
    if (!imported) return { status: 'invalid' }
    return {
      status: 'valid',
      display: imported.display,
      equation: imported.equation,
      id: equationIdAttribute,
    }
  }

  if (displayAttribute !== null) return { status: 'invalid' }
  return { status: 'none' }
}

interface RevisionParseState {
  open: { order: number; content: InlineContent[] } | null
  metadata: Map<number, ExtractedTrackChanges['changes'][number]>
  warnings: { value: boolean }
}

function createRevisionParseState(
  trackChanges: ExtractedTrackChanges | undefined,
  warnings: { value: boolean },
): RevisionParseState {
  const metadata = new Map<number, ExtractedTrackChanges['changes'][number]>()
  for (const change of trackChanges?.changes ?? []) {
    if (Number.isInteger(change.position?.order)) metadata.set(change.position.order, change)
  }
  return { open: null, metadata, warnings }
}

function trackChangeNode(
  metadata: ExtractedTrackChanges['changes'][number],
  content: InlineContent[],
): TrackChangeInline {
  return {
    type: 'track-change',
    changeType: metadata.type,
    ...(typeof metadata.id === 'string' && metadata.id.length > 0 ? { changeId: metadata.id } : {}),
    ...(typeof metadata.author === 'string' && metadata.author.length > 0 ? { author: metadata.author } : {}),
    ...(typeof metadata.date === 'string' && metadata.date.length > 0 ? { date: metadata.date } : {}),
    content,
  }
}

function emitInline(node: InlineContent, output: InlineContent[], state?: RevisionParseState): void {
  if (state?.open) state.open.content.push(node)
  else output.push(node)
}

function closeRevisionMarker(order: number, output: InlineContent[], state: RevisionParseState): void {
  const open = state.open
  if (!open || open.order !== order) {
    state.warnings.value = true
    return
  }
  state.open = null
  const metadata = state.metadata.get(order)
  if (!metadata) {
    state.warnings.value = true
    output.push(...open.content)
    return
  }
  output.push(trackChangeNode(metadata, open.content))
}

function parseRevisionAwareText(
  text: string,
  marks: TextMark[],
  language: string | undefined,
  direction: DocumentDirection | undefined,
  output: InlineContent[],
  state?: RevisionParseState,
): void {
  if (!text) return
  if (!state || !text.includes('AWVTCREV')) {
    emitInline(textRun(text, marks, language, direction), output, state)
    return
  }
  const pattern = new RegExp(trackChangeMarkerPattern.source, 'g')
  let lastIndex = 0
  let match: RegExpExecArray | null
  while ((match = pattern.exec(text)) !== null) {
    if (match.index > lastIndex) {
      emitInline(textRun(text.slice(lastIndex, match.index), marks, language, direction), output, state)
    }
    const order = Number(match[2])
    if (match[1] === 'START') {
      if (state.open) {
        state.warnings.value = true
      } else {
        state.open = { order, content: [] }
      }
    } else {
      closeRevisionMarker(order, output, state)
    }
    lastIndex = pattern.lastIndex
  }
  if (lastIndex < text.length) {
    emitInline(textRun(text.slice(lastIndex), marks, language, direction), output, state)
  }
}

function splitOpenRevisionAtBlockEnd(output: InlineContent[], state?: RevisionParseState): void {
  if (!state?.open) return
  const open = state.open
  if (open.content.length === 0) return
  const metadata = state.metadata.get(open.order)
  if (!metadata) {
    state.warnings.value = true
    output.push(...open.content)
  } else {
    output.push(trackChangeNode(metadata, open.content))
  }
  open.content = []
}

function finalizeRevisionState(output: InlineContent[], state?: RevisionParseState): void {
  if (!state?.open) return
  const open = state.open
  state.warnings.value = true
  if (open.content.length > 0) {
    const metadata = state.metadata.get(open.order)
    if (!metadata) output.push(...open.content)
    else output.push(trackChangeNode(metadata, open.content))
  }
  state.open = null
}

function parseInlineNodesInto(
  nodes: Node[],
  output: InlineContent[],
  resources: Record<string, string>,
  warnings: { value: boolean },
  equations: Readonly<Record<string, ImportedEquation>>,
  marks: TextMark[],
  language: string | undefined,
  direction: DocumentDirection | undefined,
  revisionState: RevisionParseState | undefined,
): void {
  for (const child of nodes) {
    if (child.nodeType === 3) {
      parseRevisionAwareText(child.textContent ?? '', marks, language, direction, output, revisionState)
      continue
    }
    if (child.nodeType !== 1) continue
    const element = child as Element
    const tag = element.tagName.toLowerCase()

    const equation = resolveEquation(element, equations, warnings)
    if (equation.status === 'invalid') {
      warnings.value = true
      emitInline(textRun('[Unsupported equation]', marks, language, direction), output, revisionState)
      continue
    }
    if (equation.status === 'valid') {
      if (equation.display === 'inline') {
        emitInline({
          type: 'inline-equation',
          ...(equation.id ? { id: equation.id } : {}),
          equation: equation.equation,
        }, output, revisionState)
      } else {
        warnings.value = true
        emitInline(textRun('[Unsupported equation]', marks, language, direction), output, revisionState)
      }
      continue
    }

    if (tag === 'img' && optionalAttribute(element, 'data-awv-missing-image') === 'true') {
      warnings.value = true
      const resourceId = nextMissingImageResourceId(warnings)
      emitInline({
        type: 'inline-image',
        id: resourceId,
        resourceId,
        mimeType: 'image/png',
        altText: optionalAttribute(element, 'alt') || 'Image unavailable',
      } satisfies InlineImage, output, revisionState)
      continue
    }
    if (tag === 'span' && (optionalAttribute(element, 'class') ?? '').split(/\s+/).includes('document-image-fallback')) {
      warnings.value = true
      const resourceId = nextMissingImageResourceId(warnings)
      emitInline({
        type: 'inline-image',
        id: resourceId,
        resourceId,
        mimeType: 'image/png',
        altText: 'Image unavailable',
      } satisfies InlineImage, output, revisionState)
      continue
    }
    if (tag === 'img') {
      const src = optionalAttribute(element, 'src')
      const mimeType = src ? imageMimeTypeFromDataUrl(src) : null
      if (!src || !mimeType) {
        warnings.value = true
        emitInline(textRun('[Image unavailable]', marks, language, direction), output, revisionState)
        continue
      }
      const width = parseDimension(element, 'width', warnings)
      const height = parseDimension(element, 'height', warnings)
      const resourceId = `image-${Object.keys(resources).length + 1}`
      resources[resourceId] = src
      const altText = optionalAttribute(element, 'alt')
      emitInline({
        type: 'inline-image',
        id: resourceId,
        resourceId,
        mimeType,
        ...(altText !== null ? { altText } : {}),
        ...(width ? { width } : {}),
        ...(height ? { height } : {}),
      } satisfies InlineImage, output, revisionState)
      continue
    }

    if (tag === 'br') {
      emitInline(textRun('\n', marks, language, direction), output, revisionState)
      continue
    }

    if (tag === 'span' && element.hasAttribute('data-awv-track-change')) {
      const changeType = parseTrackChangeKind(element.getAttribute('data-awv-track-change'))
      if (changeType) {
        const content: InlineContent[] = []
        parseInlineNodesInto(
          Array.from(element.childNodes),
          content,
          resources,
          warnings,
          equations,
          marks,
          language,
          direction,
          revisionState,
        )
        const changeId = optionalTrackChangeMetadata(element, 'data-awv-track-change-id')
        const author = optionalTrackChangeMetadata(element, 'data-awv-track-author')
        const date = optionalTrackChangeMetadata(element, 'data-awv-track-date')
        emitInline({
          type: 'track-change',
          changeType,
          ...(changeId ? { changeId } : {}),
          ...(author ? { author } : {}),
          ...(date ? { date } : {}),
          content,
        } satisfies TrackChangeInline, output, revisionState)
        continue
      }
      warnings.value = true
    }

    if (element.hasAttribute('data-awv-note-reference')) {
      const noteType = optionalAttribute(element, 'data-awv-note-reference')
      const noteId = optionalAttribute(element, 'data-awv-note-id')
      if ((noteType === 'footnote' || noteType === 'endnote') && noteId && validNoteId.test(noteId)) {
        emitInline(noteType === 'footnote'
          ? { type: 'footnote-reference', noteId }
          : { type: 'endnote-reference', noteId }, output, revisionState)
      } else {
        warnings.value = true
        emitInline(textRun('[?]', marks, language, direction), output, revisionState)
      }
      continue
    }

    if (element.hasAttribute('data-awv-note-placeholder') || element.hasAttribute('data-awv-note-id')) {
      const noteType = optionalAttribute(element, 'data-awv-note-placeholder')
      const noteId = optionalAttribute(element, 'data-awv-note-id')
      if ((noteType === 'footnote' || noteType === 'endnote') && noteId && validNoteId.test(noteId)) {
        emitInline(noteType === 'footnote'
          ? { type: 'footnote-reference', noteId }
          : { type: 'endnote-reference', noteId }, output, revisionState)
      } else {
        warnings.value = true
        emitInline(textRun('[?]', marks, language, direction), output, revisionState)
      }
      continue
    }

    const nextMarks = [...marks]
    const markByTag: Partial<Record<string, TextMark>> = {
      strong: 'bold', b: 'bold',
      em: 'italic', i: 'italic',
      u: 'underline',
      s: 'strikethrough', del: 'strikethrough',
      sup: 'superscript',
      sub: 'subscript',
    }
    const tagMark = markByTag[tag]
    if (tagMark && !nextMarks.includes(tagMark)) nextMarks.push(tagMark)

    const nextLanguage = optionalAttribute(element, 'lang') || language
    let nextDirection = direction
    const rawDirection = optionalAttribute(element, 'dir')
    if (rawDirection !== null) {
      const parsed = parseDirection(rawDirection)
      if (parsed) nextDirection = parsed
      else warnings.value = true
    }

    if (tag === 'a') {
      const href = optionalAttribute(element, 'href')
      const linkedContent: InlineContent[] = []
      if (revisionState?.open) {
        const linkState: RevisionParseState = {
          open: null,
          metadata: revisionState.metadata,
          warnings: revisionState.warnings,
        }
        parseInlineNodesInto(
          Array.from(element.childNodes),
          linkedContent,
          resources,
          warnings,
          equations,
          nextMarks,
          nextLanguage,
          nextDirection,
          linkState,
        )
        finalizeRevisionState(linkedContent, linkState)
      } else {
        parseInlineNodesInto(
          Array.from(element.childNodes),
          linkedContent,
          resources,
          warnings,
          equations,
          nextMarks,
          nextLanguage,
          nextDirection,
          revisionState,
        )
      }
      if (href && isSafeHyperlink(href)) {
        emitInline({ type: 'hyperlink', href, content: linkedContent } satisfies HyperlinkInline, output, revisionState)
      } else if (!href && (element.hasAttribute('id') || element.hasAttribute('name'))) {
        // Named anchors are bookmark targets; their IDs are attached to the containing block.
        for (const node of linkedContent) emitInline(node, output, revisionState)
      } else {
        warnings.value = true
        for (const node of linkedContent) emitInline(node, output, revisionState)
      }
      continue
    }

    const inlineWrapperTags = new Set(['span', 'strong', 'b', 'em', 'i', 'u', 's', 'del', 'sub', 'sup'])
    if (!inlineWrapperTags.has(tag)) warnings.value = true
    parseInlineNodesInto(
      Array.from(element.childNodes),
      output,
      resources,
      warnings,
      equations,
      nextMarks,
      nextLanguage,
      nextDirection,
      revisionState,
    )
  }
}

function parseInlineNodes(
  nodes: Node[],
  resources: Record<string, string>,
  warnings: { value: boolean },
  equations: Readonly<Record<string, ImportedEquation>>,
  marks: TextMark[] = [],
  language?: string,
  direction?: DocumentDirection,
  revisionState?: RevisionParseState,
): InlineContent[] {
  const content: InlineContent[] = []
  parseInlineNodesInto(nodes, content, resources, warnings, equations, marks, language, direction, revisionState)
  return content
}

function childElements(parent: Node): Element[] {
  return Array.from(parent.childNodes).filter((node): node is Element => node.nodeType === 1)
}

function parseTable(
  table: HTMLTableElement,
  warnings: { value: boolean },
  resources: Record<string, string>,
  equations: Readonly<Record<string, ImportedEquation>>,
  revisionState?: RevisionParseState,
): TableBlock {
  const activeColumns = new Map<number, number>()
  const rowsInOrder: Element[] = []
  for (const child of childElements(table)) {
    const tag = child.tagName.toLowerCase()
    if (tag === 'tr') {
      rowsInOrder.push(child)
    } else if (tag === 'thead' || tag === 'tbody' || tag === 'tfoot') {
      for (const rowChild of childElements(child)) {
        if (rowChild.tagName.toLowerCase() === 'tr') rowsInOrder.push(rowChild)
        else warnings.value = true
      }
    } else {
      warnings.value = true
    }
  }
  if (rowsInOrder.length === 0) warnings.value = true

  const rows = rowsInOrder.map((row, rowIndex) => {
    let nextColumn = 0
    const cellElements: Element[] = []
    for (const child of childElements(row)) {
      const tag = child.tagName.toLowerCase()
      if (tag === 'td' || tag === 'th') cellElements.push(child)
      else warnings.value = true
    }
    if (cellElements.length === 0) warnings.value = true
    const cells = cellElements.map((cell) => {
      while ((activeColumns.get(nextColumn) ?? -1) >= rowIndex) nextColumn += 1

      const columnSpan = parseSpan(cell, 'colspan', warnings)
      const rowSpan = parseSpan(cell, 'rowspan', warnings)
      const spanWidth = columnSpan ?? 1
      if (rowSpan && rowSpan > 1) {
        for (let offset = 0; offset < spanWidth; offset += 1) {
          activeColumns.set(nextColumn + offset, rowIndex + rowSpan - 1)
        }
      }

      const cellAttributes = blockAttributes(cell, warnings)
      const cellContent = parseBlocks(cell, warnings, resources, equations, revisionState)
      const parsedCell = {
        columnIndex: nextColumn,
        header: cell.tagName.toLowerCase() === 'th',
        ...cellAttributes,
        ...(rowSpan ? { rowSpan } : {}),
        ...(columnSpan ? { columnSpan } : {}),
        content: cellContent,
      }
      nextColumn += spanWidth
      return parsedCell
    })
    return { cells }
  })

  const tableAttributes = presentationAttributes(table, warnings)
  return {
    type: 'table',
    ...tableAttributes,
    rows,
  }
}

function parseList(
  list: HTMLOListElement | HTMLUListElement,
  warnings: { value: boolean },
  resources: Record<string, string>,
  equations: Readonly<Record<string, ImportedEquation>>,
  revisionState?: RevisionParseState,
): ListBlock {
  const kind = list.tagName.toLowerCase() === 'ol' ? 'ordered' : 'unordered'
  const rawStart = optionalAttribute(list, 'start')
  const parsedStart = rawStart === null ? undefined : Number(rawStart)
  const validStart = parsedStart !== undefined
    && Number.isInteger(parsedStart)
    && parsedStart >= 1
    && parsedStart <= 1000
  if (rawStart !== null && !validStart) warnings.value = true

  const items: ListBlock['items'] = []
  for (const child of childElements(list)) {
    if (child.tagName.toLowerCase() !== 'li') {
      warnings.value = true
      continue
    }
    const itemAttributes = presentationAttributes(child, warnings)
    items.push({
      type: 'list-item',
      ...itemAttributes,
      content: parseBlocks(child, warnings, resources, equations, revisionState),
    })
  }
  if (items.length === 0) warnings.value = true

  const attributes = blockAttributes(list, warnings)
  return {
    type: 'list',
    kind,
    ...(kind === 'ordered' && validStart && parsedStart !== 1 ? { start: parsedStart } : {}),
    ...attributes,
    items,
  }
}

function asImageBlock(block: BlockContent): BlockContent {
  if (block.type !== 'paragraph' || block.content.length !== 1) return block
  const image = block.content[0]
  if (image?.type !== 'inline-image') return block
  return {
    type: 'image',
    id: image.id,
    resourceId: image.resourceId,
    mimeType: image.mimeType,
    ...(image.altText !== undefined ? { altText: image.altText } : {}),
    ...(image.width ? { width: image.width } : {}),
    ...(image.height ? { height: image.height } : {}),
    ...(block.bookmarkIds ? { bookmarkIds: block.bookmarkIds } : {}),
    ...(block.language ? { language: block.language } : {}),
    ...(block.direction ? { direction: block.direction } : {}),
    ...(block.alignment ? { alignment: block.alignment } : {}),
  } satisfies ImageBlock
}

function parseParagraphWithBlockEquations(
  element: Element,
  warnings: { value: boolean },
  resources: Record<string, string>,
  equations: Readonly<Record<string, ImportedEquation>>,
  revisionState?: RevisionParseState,
): BlockContent[] {
  const result: BlockContent[] = []
  let inlineNodes: Node[] = []
  const attributes = blockAttributes(element, warnings)

  function flushInline(): void {
    if (inlineNodes.length === 0) return
    const content = parseInlineNodes(inlineNodes, resources, warnings, equations, [], undefined, undefined, revisionState)
    splitOpenRevisionAtBlockEnd(content, revisionState)
    if (content.length > 0) {
      result.push({ type: 'paragraph', ...(result.length === 0 ? attributes : {}), content })
    }
    inlineNodes = []
  }

  for (const child of Array.from(element.childNodes)) {
    if (child.nodeType === 1) {
      const marker = child as Element
      const equation = resolveEquation(marker, equations, warnings)
      if (equation.status === 'valid' && equation.display === 'block') {
        flushInline()
        result.push({
          type: 'equation',
          ...(result.length === 0 ? attributes : {}),
          ...(equation.id ? { id: equation.id } : {}),
          equation: equation.equation,
        })
        continue
      }
    }
    inlineNodes.push(child)
  }

  flushInline()
  if (result.length === 0) result.push({ type: 'paragraph', ...attributes, content: [] })
  if (result.length === 1) return [asImageBlock(result[0] as BlockContent)]
  return result
}

const blockContainerTags = new Set([
  'div', 'section', 'article', 'main', 'header', 'footer', 'aside', 'nav',
  'figure', 'figcaption', 'pre', 'address', 'details', 'summary', 'dl', 'dt', 'dd',
])

function parseBlocks(
  parent: Node,
  warnings: { value: boolean },
  resources: Record<string, string>,
  equations: Readonly<Record<string, ImportedEquation>>,
  revisionState?: RevisionParseState,
): BlockContent[] {
  const blocks: BlockContent[] = []
  let inlineNodes: Node[] = []

  function flushInline(): void {
    if (inlineNodes.length === 0) return
    const content = parseInlineNodes(inlineNodes, resources, warnings, equations, [], undefined, undefined, revisionState)
    splitOpenRevisionAtBlockEnd(content, revisionState)
    if (content.length > 0) blocks.push({ type: 'paragraph', content })
    inlineNodes = []
  }

  for (const child of Array.from(parent.childNodes)) {
    if (child.nodeType !== 1) {
      if (child.nodeType === 3 && child.textContent?.trim()) inlineNodes.push(child)
      continue
    }

    const element = child as Element
    const tag = element.tagName.toLowerCase()
    if (tag === 'table') {
      flushInline()
      blocks.push(parseTable(element as HTMLTableElement, warnings, resources, equations, revisionState))
    } else if (tag === 'ul' || tag === 'ol') {
      flushInline()
      blocks.push(parseList(element as HTMLOListElement | HTMLUListElement, warnings, resources, equations, revisionState))
    } else if (/^h[1-6]$/.test(tag)) {
      flushInline()
      const attributes = blockAttributes(element, warnings)
      const content = parseInlineNodes(Array.from(element.childNodes), resources, warnings, equations, [], undefined, undefined, revisionState)
      splitOpenRevisionAtBlockEnd(content, revisionState)
      blocks.push({
        type: 'heading',
        level: Number(tag.slice(1)) as 1 | 2 | 3 | 4 | 5 | 6,
        ...attributes,
        content,
      })
    } else if (tag === 'p') {
      flushInline()
      blocks.push(...parseParagraphWithBlockEquations(element, warnings, resources, equations, revisionState))
    } else if (tag === 'blockquote') {
      flushInline()
      const attributes = blockAttributes(element, warnings)
      blocks.push({
        type: 'blockquote',
        ...attributes,
        content: parseBlocks(element, warnings, resources, equations, revisionState),
      })
    } else {
      const equation = resolveEquation(element, equations, warnings)
      if (equation.status === 'valid' && equation.display === 'block') {
        flushInline()
        const attributes = blockAttributes(element, warnings)
        blocks.push({
          type: 'equation',
          ...attributes,
          ...(equation.id ? { id: equation.id } : {}),
          equation: equation.equation,
        })
      } else if (equation.status === 'invalid' || (equation.status === 'valid' && equation.display === 'inline' && (tag === 'div' || tag === 'p'))) {
        warnings.value = true
        flushInline()
        blocks.push({
          type: 'paragraph',
          content: [textRun('[Unsupported equation]', [])],
        })
      } else if (element.hasAttribute('data-awv-notes')) {
        warnings.value = true
      } else if (blockContainerTags.has(tag)) {
        warnings.value = true
        flushInline()
        blocks.push(...parseBlocks(element, warnings, resources, equations, revisionState))
      } else {
        inlineNodes.push(element)
      }
    }
  }

  flushInline()
  return blocks
}

function parseImportedNoteItems(
  items: ImportedNoteContent[] | undefined,
  warnings: { value: boolean },
  resources: Record<string, string>,
  equations: Readonly<Record<string, ImportedEquation>>,
  notes: DocumentNote[],
  seenIds: Set<string>,
  revisionState?: RevisionParseState,
): void {
  if (!items) return
  for (const item of items) {
    if (!item || typeof item.id !== 'string' || !validNoteId.test(item.id) || seenIds.has(item.id)) {
      warnings.value = true
      continue
    }
    seenIds.add(item.id)
    const parsed = new DOMParser().parseFromString(
      `<html><body>${typeof item.html === 'string' ? item.html : ''}</body></html>`,
      'text/html',
    )
    const body = parsed.getElementsByTagName('body').item(0)
    const content = body ? parseBlocks(body, warnings, resources, equations, revisionState) : []
    notes.push({ id: item.id, content })
  }
}

interface EmbeddedNoteSection {
  type: NoteType
  element: Element
}

function collectEmbeddedNoteSections(body: Node, warnings: { value: boolean }): EmbeddedNoteSection[] {
  const sections: EmbeddedNoteSection[] = []
  for (const child of childElements(body)) {
    if (child.tagName.toLowerCase() !== 'section' || !child.hasAttribute('data-awv-notes')) continue
    const type = optionalAttribute(child, 'data-awv-notes')
    if (type !== 'footnote' && type !== 'endnote') {
      warnings.value = true
      continue
    }
    sections.push({ type, element: child })
  }
  return sections
}

function hasClass(element: Element, className: string): boolean {
  return (element.getAttribute('class') ?? '').split(/\s+/).includes(className)
}

function parseEmbeddedNotes(
  sections: EmbeddedNoteSection[],
  warnings: { value: boolean },
  resources: Record<string, string>,
  equations: Readonly<Record<string, ImportedEquation>>,
  notes: Record<NoteType, DocumentNote[]>,
  seenIds: Record<NoteType, Set<string>>,
  revisionState?: RevisionParseState,
): void {
  for (const section of sections) {
    const list = childElements(section.element).find((child) => {
      const tag = child.tagName.toLowerCase()
      return tag === 'ol' || tag === 'ul'
    })
    if (!list) {
      warnings.value = true
      continue
    }
    if (list.tagName.toLowerCase() !== 'ol') warnings.value = true
    const items = childElements(list).filter((child) => child.tagName.toLowerCase() === 'li')
    if (items.length === 0) warnings.value = true
    for (const item of items) {
      const noteId = optionalAttribute(item, 'data-awv-note-id')
      if (!noteId || !validNoteId.test(noteId) || seenIds[section.type].has(noteId)) {
        warnings.value = true
        continue
      }
      seenIds[section.type].add(noteId)
      const contentContainer = descendantElements(item).find((candidate) =>
        candidate.hasAttribute('data-awv-note-content') || hasClass(candidate, 'document-note__content'))
      if (!contentContainer) warnings.value = true
      const content = contentContainer
        ? parseBlocks(contentContainer, warnings, resources, equations, revisionState)
        : []
      const itemAttributes = presentationAttributes(item, warnings, false)
      notes[section.type].push({
        id: noteId,
        ...itemAttributes,
        content,
      })
    }
  }
}

export function htmlToCanonicalDocument(
  html: string,
  equations: Readonly<Record<string, ImportedEquation>> = {},
  importedNotes: ImportedNotes = {},
  trackChanges?: ExtractedTrackChanges,
): CanonicalDocumentConversion {
  const parsed = new DOMParser().parseFromString(`<html><body>${html}</body></html>`, 'text/html')
  const warnings = { value: false }
  const revisionState = createRevisionParseState(trackChanges, warnings)
  const imageResources: Record<string, string> = {}
  const body = parsed.getElementsByTagName('body').item(0)
  const embeddedSections = body ? collectEmbeddedNoteSections(body, warnings) : []
  const noteSections: NoteSectionsMetadata = {}
  for (const section of embeddedSections) {
    const sectionAttributes = presentationAttributes(section.element, warnings, false)
    if (Object.keys(sectionAttributes).length > 0) {
      noteSections[section.type] = sectionAttributes
    }
  }
  for (const section of embeddedSections) {
    section.element.parentNode?.removeChild(section.element)
  }
  const documentContent = body ? parseBlocks(body, warnings, imageResources, equations, revisionState) : []

  const notes: Record<NoteType, DocumentNote[]> = { footnote: [], endnote: [] }
  const seenIds: Record<NoteType, Set<string>> = { footnote: new Set(), endnote: new Set() }
  parseImportedNoteItems(importedNotes.footnotes, warnings, imageResources, equations, notes.footnote, seenIds.footnote, revisionState)
  parseImportedNoteItems(importedNotes.endnotes, warnings, imageResources, equations, notes.endnote, seenIds.endnote, revisionState)
  parseEmbeddedNotes(embeddedSections, warnings, imageResources, equations, notes, seenIds, revisionState)
  finalizeRevisionState([], revisionState)

  return {
    document: {
      schemaVersion: 1,
      id: `docx-${crypto.randomUUID()}`,
      // Mammoth emits a fragment, not source-level document language/direction metadata.
      language: 'und',
      direction: 'auto',
      content: documentContent,
      footnotes: notes.footnote,
      endnotes: notes.endnote,
      ...(Object.keys(noteSections).length > 0 ? { noteSections } : {}),
    },
    hasWarnings: warnings.value,
    imageResources,
  }
}

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;')
}

function renderTextRun(run: TextRun, warnings: { value: boolean }): string {
  if (typeof run.text !== 'string') {
    warnings.value = true
    return ''
  }
  let rendered = escapeHtml(run.text).replace(/\n/g, '<br>')
  if (run.marks !== undefined && !Array.isArray(run.marks)) {
    warnings.value = true
  } else {
    const seenMarks = new Set<TextMark>()
    for (const mark of run.marks ?? []) {
      if (!textMarks.has(mark) || seenMarks.has(mark)) {
        warnings.value = true
        continue
      }
      seenMarks.add(mark)
      const tag = markTags[mark]
      rendered = `<${tag}>${rendered}</${tag}>`
    }
  }
  let language = typeof run.language === 'string' && run.language.length > 0 ? run.language : undefined
  if (run.language !== undefined && typeof run.language !== 'string') {
    warnings.value = true
    language = undefined
  }
  let direction: DocumentDirection | undefined
  if (run.direction !== undefined) {
    if (allowedDirections.has(run.direction)) direction = run.direction
    else warnings.value = true
  }
  if (language || direction) {
    const attributes = [
      ...(language ? [`lang="${escapeHtml(language)}"`] : []),
      ...(direction ? [`dir="${direction}"`] : []),
    ].join(' ')
    return `<span ${attributes}>${rendered}</span>`
  }
  return rendered
}

function equationLatex(
  source: CanonicalEquationSource | null | undefined,
  warnings: { value: boolean },
): string | null {
  if (!source || typeof source !== 'object') {
    warnings.value = true
    return null
  }
  let latex: unknown
  if (source.format === 'latex') {
    latex = source.source
  } else if (source.format === 'omml') {
    warnings.value = true
    latex = source.fallbackLatex
  } else {
    warnings.value = true
    return null
  }
  if (typeof latex !== 'string' || latex.length === 0 || latex.length > 10_000) {
    warnings.value = true
    return null
  }
  return latex
}

function renderEquationId(id: unknown, warnings: { value: boolean }): string {
  if (id === undefined || id === null) return ''
  if (typeof id !== 'string' || !validBookmarkId.test(id)) {
    warnings.value = true
    return ''
  }
  return ` data-awv-equation-id="${escapeHtml(id)}"`
}

function renderEquationSourceAttributes(source: CanonicalEquationSource, warnings: { value: boolean }): string {
  if (source.format !== 'omml') return ''
  if (typeof source.source !== 'string' || source.source.length === 0 || source.source.length > 10_000) {
    warnings.value = true
    return ''
  }
  return ` data-awv-equation-source-format="omml" data-awv-omml-source="${escapeHtml(source.source)}"`
}

interface NoteRenderState {
  warnings: { value: boolean }
  noteIds: Record<NoteType, Set<string>>
  notes: Record<NoteType, DocumentNote[]>
  numbers: Record<NoteType, Map<string, number>>
  refAnchors: Record<NoteType, Map<string, string[]>>
  refCursor: Record<NoteType, Map<string, number>>
}

function collectInlineNoteReferences(content: InlineContent[], references: Array<{ type: NoteType; noteId: string }>): void {
  if (!Array.isArray(content)) return
  for (const node of content) {
    if (!node || typeof node !== 'object') continue
    if (node.type === 'footnote-reference' || node.type === 'endnote-reference') {
      if (typeof node.noteId === 'string') {
        references.push({ type: node.type === 'footnote-reference' ? 'footnote' : 'endnote', noteId: node.noteId })
      }
    } else if ((node.type === 'hyperlink' || node.type === 'track-change') && Array.isArray(node.content)) {
      collectInlineNoteReferences(node.content, references)
    }
  }
}

function collectBlockNoteReferences(content: BlockContent[], references: Array<{ type: NoteType; noteId: string }>): void {
  if (!Array.isArray(content)) return
  for (const block of content) {
    if (!block || typeof block !== 'object') continue
    switch (block.type) {
      case 'paragraph':
      case 'heading':
        collectInlineNoteReferences(block.content, references)
        break
      case 'list':
        if (Array.isArray(block.items)) {
          for (const item of block.items) {
            if (item) collectBlockNoteReferences(item.content, references)
          }
        }
        break
      case 'blockquote':
        collectBlockNoteReferences(block.content, references)
        break
      case 'table':
        if (Array.isArray(block.rows)) {
          for (const row of block.rows) {
            if (!row || !Array.isArray(row.cells)) continue
            for (const cell of row.cells) {
              if (cell) collectBlockNoteReferences(cell.content, references)
            }
          }
        }
        break
      default:
        break
    }
  }
}

function createNoteRenderState(canonicalDocument: CanonicalDocument, warnings: { value: boolean }): NoteRenderState {
  const state: NoteRenderState = {
    warnings,
    noteIds: { footnote: new Set(), endnote: new Set() },
    notes: { footnote: [], endnote: [] },
    numbers: { footnote: new Map(), endnote: new Map() },
    refAnchors: { footnote: new Map(), endnote: new Map() },
    refCursor: { footnote: new Map(), endnote: new Map() },
  }

  for (const type of ['footnote', 'endnote'] as const) {
    const source = type === 'footnote' ? canonicalDocument.footnotes : canonicalDocument.endnotes
    if (!Array.isArray(source)) {
      warnings.value = true
      continue
    }
    const seen = new Set<string>()
    for (const note of source) {
      if (!note || typeof note.id !== 'string' || !validNoteId.test(note.id) || seen.has(note.id)) {
        warnings.value = true
        continue
      }
      seen.add(note.id)
      state.noteIds[type].add(note.id)
      state.notes[type].push(note)
    }
  }

  const references: Array<{ type: NoteType; noteId: string }> = []
  collectBlockNoteReferences(canonicalDocument.content, references)
  const nextNumber: Record<NoteType, number> = { footnote: 1, endnote: 1 }
  const occurrenceCounts = new Map<string, number>()
  for (const reference of references) {
    if (!validNoteId.test(reference.noteId)) {
      warnings.value = true
      continue
    }
    if (!state.noteIds[reference.type].has(reference.noteId)) {
      warnings.value = true
      continue
    }
    if (!state.numbers[reference.type].has(reference.noteId)) {
      state.numbers[reference.type].set(reference.noteId, nextNumber[reference.type])
      nextNumber[reference.type] += 1
    }
    const key = `${reference.type}:${reference.noteId}`
    const occurrence = (occurrenceCounts.get(key) ?? 0) + 1
    occurrenceCounts.set(key, occurrence)
    const anchors = state.refAnchors[reference.type].get(reference.noteId) ?? []
    anchors.push(`awv-${reference.type}-ref-${reference.noteId}-${occurrence}`)
    state.refAnchors[reference.type].set(reference.noteId, anchors)
  }

  for (const type of ['footnote', 'endnote'] as const) {
    for (const note of state.notes[type]) {
      if (!state.numbers[type].has(note.id)) {
        state.numbers[type].set(note.id, nextNumber[type])
        nextNumber[type] += 1
      }
    }
  }

  return state
}

function noteTargetAnchor(type: NoteType, noteId: string): string {
  return `awv-${type}-note-${noteId}`
}

function renderMissingNoteReference(type: NoteType, noteId: string, warnings: { value: boolean }): string {
  warnings.value = true
  const label = type === 'footnote' ? 'footnote' : 'endnote'
  return `<sup class="document-note-reference document-note-reference--missing" data-awv-note-reference="${type}" data-awv-note-id="${escapeHtml(noteId)}" data-awv-note-missing="true"><span class="document-note-reference__missing" title="Missing ${label}">[?]</span></sup>`
}

function renderNoteReference(type: NoteType, noteId: string, state: NoteRenderState): string {
  if (!validNoteId.test(noteId) || !state.noteIds[type].has(noteId)) {
    return renderMissingNoteReference(type, noteId, state.warnings)
  }
  const number = state.numbers[type].get(noteId)
  if (!number) return renderMissingNoteReference(type, noteId, state.warnings)
  const anchors = state.refAnchors[type].get(noteId) ?? []
  const cursor = state.refCursor[type].get(noteId) ?? 0
  const refAnchor = anchors[cursor] ?? `awv-${type}-ref-${noteId}-${cursor + 1}`
  state.refCursor[type].set(noteId, cursor + 1)
  const target = noteTargetAnchor(type, noteId)
  const label = `${type === 'footnote' ? 'Footnote' : 'Endnote'} ${number}`
  return `<sup class="document-note-reference" data-awv-note-reference="${type}" data-awv-note-id="${escapeHtml(noteId)}" data-awv-note-number="${number}" data-awv-note-anchor="${refAnchor}" data-awv-note-target="${target}"><a class="document-note-reference__link" id="${refAnchor}" href="#${target}" aria-label="${label}">${number}</a></sup>`
}

function imageAttributes(node: InlineImage | ImageBlock, warnings: { value: boolean }, escapedSrc: string): string {
  const attributes = [`src="${escapedSrc}"`]
  if (node.altText !== undefined) {
    if (typeof node.altText === 'string') attributes.push(`alt="${escapeHtml(node.altText)}"`)
    else warnings.value = true
  }
  for (const dimension of ['width', 'height'] as const) {
    const value = node[dimension]
    if (value === undefined) continue
    if (!Number.isInteger(value) || value < 1 || value > 99999) {
      warnings.value = true
      continue
    }
    attributes.push(`${dimension}="${value}"`)
  }
  return attributes.join(' ')
}

function renderTrackChange(
  node: TrackChangeInline,
  warnings: { value: boolean },
  imageResources: Record<string, string>,
  noteState: NoteRenderState,
): string {
  const content = Array.isArray(node.content) ? node.content : []
  if (!Array.isArray(node.content)) warnings.value = true
  const changeType = parseTrackChangeKind(typeof node.changeType === 'string' ? node.changeType : null)
  const inner = renderInline(content, warnings, imageResources, noteState)
  if (!changeType) {
    warnings.value = true
    return inner
  }

  const typeLabels: Record<TrackChangeKind, string> = {
    insertion: 'Insertion',
    deletion: 'Deletion',
    moveFrom: 'Move from',
    moveTo: 'Move to',
  }
  const summaryParts = [typeLabels[changeType]]
  const metadata: Array<{ key: string; attribute: string; label: string; value: unknown }> = [
    { key: 'changeId', attribute: 'data-awv-track-change-id', label: 'ID', value: node.changeId },
    { key: 'author', attribute: 'data-awv-track-author', label: 'Author', value: node.author },
    { key: 'date', attribute: 'data-awv-track-date', label: 'Date', value: node.date },
  ]
  const classValue = `document-revision document-revision--${changeType}`
  let extraAttributes = ''
  for (const item of metadata) {
    if (item.value === undefined || item.value === null) continue
    if (typeof item.value !== 'string') {
      warnings.value = true
      continue
    }
    if (item.value.trim().length === 0) continue
    summaryParts.push(`${item.label}: ${item.value}`)
    extraAttributes += ` ${item.attribute}="${escapeHtml(item.value)}"`
  }
  const summary = summaryParts.join(' · ')
  return `<span class="${classValue}" data-awv-track-change="${changeType}"${extraAttributes} data-awv-track-tooltip="${escapeHtml(summary)}" title="${escapeHtml(summary)}" tabindex="0" role="note">${inner}</span>`
}

function renderInline(
  content: InlineContent[],
  warnings: { value: boolean },
  imageResources: Record<string, string>,
  noteState: NoteRenderState,
): string {
  if (!Array.isArray(content)) {
    warnings.value = true
    return ''
  }
  return content.map((node) => {
    if (!node || typeof node !== 'object') {
      warnings.value = true
      return '[Unsupported inline content]'
    }
    if (node.type === 'text') return renderTextRun(node, warnings)
    if (node.type === 'track-change') return renderTrackChange(node, warnings, imageResources, noteState)
    if (node.type === 'hyperlink') {
      const linkedContent = Array.isArray(node.content) ? node.content : []
      if (!Array.isArray(node.content)) warnings.value = true
      if (typeof node.href !== 'string' || !isSafeHyperlink(node.href)) {
        warnings.value = true
        return renderInline(linkedContent, warnings, imageResources, noteState)
      }
      return `<a href="${escapeHtml(node.href)}" target="_blank" rel="noopener noreferrer">${renderInline(linkedContent, warnings, imageResources, noteState)}</a>`
    }
    if (node.type === 'inline-equation') {
      const latex = equationLatex(node.equation, warnings)
      if (latex === null) return '<span class="document-equation-fallback">[Equation unavailable]</span>'
      return `<span data-awv-equation="inline" data-latex="${escapeHtml(latex)}"${renderEquationSourceAttributes(node.equation, warnings)}${renderEquationId(node.id, warnings)}></span>`
    }
    if (node.type === 'inline-image') {
      const src = typeof node.resourceId === 'string' ? imageResources[node.resourceId] : undefined
      if (!src || !imageMimeTypeFromDataUrl(src)) {
        warnings.value = true
        return '<span class="document-image-fallback">[Image unavailable]</span>'
      }
      return `<img ${imageAttributes(node, warnings, escapeHtml(src))}>`
    }
    if (node.type === 'footnote-reference') {
      if (typeof node.noteId !== 'string') {
        warnings.value = true
        return '[?]'
      }
      return renderNoteReference('footnote', node.noteId, noteState)
    }
    if (node.type === 'endnote-reference') {
      if (typeof node.noteId !== 'string') {
        warnings.value = true
        return '[?]'
      }
      return renderNoteReference('endnote', node.noteId, noteState)
    }
    warnings.value = true
    return '[Unsupported inline content]'
  }).join('')
}

function serializeBookmarkIds(ids: unknown, warnings: { value: boolean }): string[] {
  if (ids === undefined) return []
  if (!Array.isArray(ids)) {
    warnings.value = true
    return []
  }
  const result: string[] = []
  for (const id of ids) {
    if (typeof id !== 'string' || !validBookmarkId.test(id) || result.includes(id)) {
      warnings.value = true
      continue
    }
    result.push(id)
  }
  return result
}

function primaryBookmarkAttribute(ids: string[]): string {
  return ids[0] ? ` id="${escapeHtml(ids[0])}"` : ''
}

function extraBookmarkAnchors(ids: string[]): string {
  return ids.slice(1).map((id) => `<a id="${escapeHtml(id)}"></a>`).join('')
}

function blockAttributeMarkup(block: {
  language?: unknown
  direction?: unknown
  alignment?: unknown
}, warnings: { value: boolean }): {
  directionAttr: string
  languageAttr: string
  alignmentAttr: string
  attributes: string
} {
  let direction: DocumentDirection | undefined
  let language: string | undefined
  let alignment: TextAlignment | undefined
  if (block.direction !== undefined) {
    if (typeof block.direction === 'string' && allowedDirections.has(block.direction as DocumentDirection)) {
      direction = block.direction as DocumentDirection
    } else {
      warnings.value = true
    }
  }
  if (block.language !== undefined) {
    if (typeof block.language === 'string' && block.language.trim().length > 0) language = block.language
    else warnings.value = true
  }
  if (block.alignment !== undefined) {
    if (typeof block.alignment === 'string' && allowedAlignments.has(block.alignment as TextAlignment)) {
      alignment = block.alignment as TextAlignment
    } else {
      warnings.value = true
    }
  }
  const directionAttr = direction ? ` dir="${direction}"` : ''
  const languageAttr = language ? ` lang="${escapeHtml(language)}"` : ''
  const alignmentAttr = alignment ? ` data-awv-align="${alignment}"` : ''
  return {
    directionAttr,
    languageAttr,
    alignmentAttr,
    attributes: `${directionAttr}${languageAttr}${alignmentAttr}`,
  }
}

function renderBlocks(
  content: BlockContent[],
  warnings: { value: boolean },
  imageResources: Record<string, string>,
  noteState: NoteRenderState,
): string {
  if (!Array.isArray(content)) {
    warnings.value = true
    return ''
  }
  return content.map((block) => {
    if (!block || typeof block !== 'object') {
      warnings.value = true
      return '<p>[Unsupported block content]</p>'
    }
    const { attributes } = blockAttributeMarkup(block, warnings)

    switch (block.type) {
      case 'paragraph': {
        const bookmarkIds = serializeBookmarkIds(block.bookmarkIds, warnings)
        return `<p${attributes}${primaryBookmarkAttribute(bookmarkIds)}>${extraBookmarkAnchors(bookmarkIds)}${renderInline(block.content, warnings, imageResources, noteState)}</p>`
      }
      case 'heading': {
        let level = block.level
        if (!Number.isInteger(level) || level < 1 || level > 6) {
          warnings.value = true
          level = 1
        }
        const bookmarkIds = serializeBookmarkIds(block.bookmarkIds, warnings)
        return `<h${level}${attributes}${primaryBookmarkAttribute(bookmarkIds)}>${extraBookmarkAnchors(bookmarkIds)}${renderInline(block.content, warnings, imageResources, noteState)}</h${level}>`
      }
      case 'image': {
        const bookmarkIds = serializeBookmarkIds(block.bookmarkIds, warnings)
        const src = typeof block.resourceId === 'string' ? imageResources[block.resourceId] : undefined
        if (!src || !imageMimeTypeFromDataUrl(src)) {
          warnings.value = true
          return `<p${attributes}${primaryBookmarkAttribute(bookmarkIds)}>${extraBookmarkAnchors(bookmarkIds)}<span class="document-image-fallback">[Image unavailable]</span></p>`
        }
        return `<p${attributes}${primaryBookmarkAttribute(bookmarkIds)}>${extraBookmarkAnchors(bookmarkIds)}<img ${imageAttributes(block, warnings, escapeHtml(src))}></p>`
      }
      case 'equation': {
        const latex = equationLatex(block.equation, warnings)
        if (latex === null) return `<p${attributes}>[Equation unavailable]</p>`
        const bookmarkIds = serializeBookmarkIds(block.bookmarkIds, warnings)
        return `<div data-awv-equation="block" data-latex="${escapeHtml(latex)}"${renderEquationSourceAttributes(block.equation, warnings)}${renderEquationId(block.id, warnings)}${attributes}${primaryBookmarkAttribute(bookmarkIds)}>${extraBookmarkAnchors(bookmarkIds)}</div>`
      }
      case 'blockquote': {
        const bookmarkIds = serializeBookmarkIds(block.bookmarkIds, warnings)
        return `<blockquote${attributes}${primaryBookmarkAttribute(bookmarkIds)}>${extraBookmarkAnchors(bookmarkIds)}${renderBlocks(block.content, warnings, imageResources, noteState)}</blockquote>`
      }
      case 'list': {
        if (block.kind !== 'ordered' && block.kind !== 'unordered') warnings.value = true
        const tag = block.kind === 'ordered' ? 'ol' : 'ul'
        let start = ''
        if (block.kind === 'ordered' && block.start !== undefined) {
          if (!Number.isInteger(block.start) || block.start < 1 || block.start > 1000) warnings.value = true
          else if (block.start !== 1) start = ` start="${block.start}"`
        }
        const bookmarkIds = serializeBookmarkIds(block.bookmarkIds, warnings)
        const items = Array.isArray(block.items) ? block.items : []
        if (!Array.isArray(block.items) || items.length === 0) warnings.value = true
        const itemHtml = items.map((item, index) => {
          if (!item || item.type !== 'list-item') warnings.value = true
          const itemAttributes = item ? blockAttributeMarkup(item, warnings).attributes : ''
          const inner = item ? renderBlocks(item.content, warnings, imageResources, noteState) : ''
          const extra = index === 0 ? extraBookmarkAnchors(bookmarkIds) : ''
          return `<li${itemAttributes}>${extra}${inner || '<p></p>'}</li>`
        }).join('')
        return `<${tag}${start}${attributes}${primaryBookmarkAttribute(bookmarkIds)}>${itemHtml}</${tag}>`
      }
      case 'table': {
        const rows = Array.isArray(block.rows) ? block.rows : []
        if (!Array.isArray(block.rows) || rows.length === 0) warnings.value = true
        return `<table${attributes}><tbody>${rows.map((row) => {
          if (!row || !Array.isArray(row.cells)) {
            warnings.value = true
            return ''
          }
          if (row.cells.length === 0) warnings.value = true
          return `<tr>${row.cells.map((cell) => {
            if (!cell || typeof cell !== 'object') {
              warnings.value = true
              return ''
            }
            const bookmarkIds = serializeBookmarkIds(cell.bookmarkIds, warnings)
            let cellDirection: DocumentDirection | undefined
            if (cell.direction !== undefined) {
              if (typeof cell.direction === 'string' && allowedDirections.has(cell.direction as DocumentDirection)) {
                cellDirection = cell.direction as DocumentDirection
              } else {
                warnings.value = true
              }
            }
            let cellLanguage: string | undefined
            if (cell.language !== undefined) {
              if (typeof cell.language === 'string' && cell.language.trim().length > 0) cellLanguage = cell.language
              else warnings.value = true
            }
            let cellAlignment: TextAlignment | undefined
            if (cell.alignment !== undefined) {
              if (typeof cell.alignment === 'string' && allowedAlignments.has(cell.alignment as TextAlignment)) {
                cellAlignment = cell.alignment as TextAlignment
              } else {
                warnings.value = true
              }
            }
            const spans: string[] = []
            for (const [property, attribute] of [['columnSpan', 'colspan'], ['rowSpan', 'rowspan']] as const) {
              const value = cell[property]
              if (value === undefined) continue
              if (!Number.isInteger(value) || value < 2 || value > maximumTableSpan) {
                warnings.value = true
                continue
              }
              spans.push(`${attribute}="${value}"`)
            }
            const cellAttrs = [
              ...spans,
              ...(cellDirection ? [`dir="${cellDirection}"`] : []),
              ...(cellLanguage ? [`lang="${escapeHtml(cellLanguage)}"`] : []),
              ...(cellAlignment ? [`data-awv-align="${cellAlignment}"`] : []),
              ...(bookmarkIds[0] ? [`id="${escapeHtml(bookmarkIds[0])}"`] : []),
            ].join(' ')
            const contentHtml = renderBlocks(cell.content, warnings, imageResources, noteState)
            const inner = `${extraBookmarkAnchors(bookmarkIds)}${contentHtml || '<p></p>'}`
            const tag = cell.header ? 'th' : 'td'
            return `<${tag}${cellAttrs ? ` ${cellAttrs}` : ''}>${inner}</${tag}>`
          }).join('')}</tr>`
        }).join('')}</tbody></table>`
      }
      default:
        warnings.value = true
        return '<p>[Unsupported block content]</p>'
    }
  }).join('')
}

function noteAttributeMarkup(
  attributes: { language?: unknown; direction?: unknown; alignment?: unknown },
  warnings: { value: boolean },
): string {
  const markup = blockAttributeMarkup(attributes, warnings)
  return `${markup.directionAttr || ' dir="auto"'}${markup.languageAttr}${markup.alignmentAttr}`
}

function renderNotesSection(
  type: NoteType,
  notes: DocumentNote[],
  warnings: { value: boolean },
  imageResources: Record<string, string>,
  noteState: NoteRenderState,
  sectionAttributes?: NoteSectionsMetadata[NoteType],
): string {
  if (notes.length === 0) return ''
  const itemHtml = notes.map((note) => {
    const number = noteState.numbers[type].get(note.id)
    if (!number) return ''
    const target = noteTargetAnchor(type, note.id)
    const firstReference = noteState.refAnchors[type].get(note.id)?.[0]
    const label = `${type === 'footnote' ? 'Footnote' : 'Endnote'} ${number}`
    const labelHtml = firstReference
      ? `<a class="document-note__backlink" href="#${firstReference}" aria-label="Back to ${label}">${label} ↑</a>`
      : `<span class="document-note__label-text">${label}</span>`
    const contentHtml = renderBlocks(note.content, warnings, imageResources, noteState) || '<p></p>'
    const itemAttributes = noteAttributeMarkup(note, warnings)
    return `<li class="document-note" id="${target}" data-awv-note="${type}" data-awv-note-type="${type}" data-awv-note-id="${escapeHtml(note.id)}" data-awv-note-number="${number}"${firstReference ? ` data-awv-note-ref="${firstReference}"` : ''}${itemAttributes}><div class="document-note__label" dir="ltr">${labelHtml}</div><div class="document-note__content" data-awv-note-content>${contentHtml}</div></li>`
  }).join('')
  if (!itemHtml) return ''
  const plural = type === 'footnote' ? 'Footnotes' : 'Endnotes'
  const sectionMetadata = noteAttributeMarkup(sectionAttributes ?? {}, warnings)
  return `<section class="document-notes document-notes--${type === 'footnote' ? 'footnotes' : 'endnotes'}" data-awv-notes="${type}"${sectionMetadata} aria-label="${plural}"><ol class="document-notes__list">${itemHtml}</ol></section>`
}

export function canonicalDocumentToHtml(
  canonicalDocument: CanonicalDocument,
  imageResources: Record<string, string> = {},
): CanonicalHtmlSerialization {
  const warnings = { value: false }
  if (!canonicalDocument || typeof canonicalDocument !== 'object') {
    return { html: '', hasWarnings: true }
  }
  if (!imageResources || typeof imageResources !== 'object') {
    imageResources = {}
    warnings.value = true
  }
  const noteState = createNoteRenderState(canonicalDocument, warnings)
  if (!Array.isArray(canonicalDocument.content)) warnings.value = true
  const documentHtml = renderBlocks(canonicalDocument.content, warnings, imageResources, noteState)
  const footnotesHtml = renderNotesSection(
    'footnote',
    noteState.notes.footnote,
    warnings,
    imageResources,
    noteState,
    canonicalDocument.noteSections?.footnote,
  )
  const endnotesHtml = renderNotesSection(
    'endnote',
    noteState.notes.endnote,
    warnings,
    imageResources,
    noteState,
    canonicalDocument.noteSections?.endnote,
  )
  return {
    html: `${documentHtml}${footnotesHtml}${endnotesHtml}`,
    hasWarnings: warnings.value,
  }
}
