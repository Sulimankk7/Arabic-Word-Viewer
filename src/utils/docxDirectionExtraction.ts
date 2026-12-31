import JSZip from 'jszip'
import type {
  DocxDirectionPart,
  DocxDirectionPartMetadata,
  DocxDirectionSourcePart,
  DocxDirectionWarning,
  DocxDirectionWarningCode,
  DocxParagraphAlignment,
  DocxParagraphDirectionMetadata,
  DocxParagraphProperties,
  DocxParagraphStyleMetadata,
  DocxPropertyResolution,
  DocxStyleReferenceStatus,
  DocxTableCellMetadata,
  DocxTableDirectionMetadata,
  DocxTextDirection,
  ExtractedDocxDirection,
} from '../types/docxDirection'
import {
  childElements,
  findRelatedPartPath,
  localName,
  parseXmlDocument,
  wordAttribute,
  wordNamespaces,
} from './docxPackage'

const alignmentValues: Readonly<Record<string, DocxParagraphAlignment>> = {
  left: 'left',
  right: 'right',
  center: 'center',
  both: 'justify',
  start: 'start',
  end: 'end',
}

type StylesAvailability = 'loaded' | 'absent' | 'unreadable'

interface ExtractionState {
  part: DocxDirectionPart
  partMetadata: DocxDirectionPartMetadata
  stylesAvailability: StylesAvailability
  styles: Record<string, DocxParagraphStyleMetadata>
  warnings: DocxDirectionWarning[]
}

interface TraversalContext {
  tableId?: string
  cell?: DocxTableCellMetadata
  noteId?: string
  noteType?: string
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

function createPartMetadata(part: DocxDirectionPart, partPath: string): DocxDirectionPartMetadata {
  return {
    part,
    partPath,
    paragraphs: [],
    tables: [],
    cells: [],
  }
}

function createEmptyDirection(): ExtractedDocxDirection {
  return {
    parts: {
      document: createPartMetadata('document', 'word/document.xml'),
    },
    styles: {},
    documentDefaults: {
      paragraph: {},
    },
    warnings: [],
    hasWarnings: false,
  }
}

function addWarning(
  warnings: DocxDirectionWarning[],
  part: DocxDirectionSourcePart,
  code: DocxDirectionWarningCode,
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

function parseDirectionElement(
  element: Element,
  part: DocxDirectionSourcePart,
  warnings: DocxDirectionWarning[],
  path: string,
): DocxTextDirection | undefined {
  const rawValue = wordAttribute(element, 'val')
  if (rawValue === undefined) return 'rtl'
  const normalized = rawValue.trim().toLowerCase()
  if (['1', 'true', 'on'].includes(normalized)) return 'rtl'
  if (['0', 'false', 'off'].includes(normalized)) return 'ltr'

  addWarning(
    warnings,
    part,
    'unsupported-direction',
    'Paragraph direction has an unsupported boolean value and was left unresolved.',
    { path, element: 'bidi', value: rawValue },
  )
  return undefined
}

function parseAlignmentElement(
  element: Element,
  part: DocxDirectionSourcePart,
  warnings: DocxDirectionWarning[],
  path: string,
): DocxParagraphAlignment | undefined {
  const rawValue = wordAttribute(element, 'val')
  if (rawValue === undefined || rawValue.trim().length === 0) {
    addWarning(
      warnings,
      part,
      'malformed-alignment',
      'Paragraph alignment is missing its required value and was left unresolved.',
      { path, element: 'jc', ...(rawValue !== undefined ? { value: rawValue } : {}) },
    )
    return undefined
  }
  const normalized = rawValue.trim().toLowerCase()
  const alignment = alignmentValues[normalized]
  if (!alignment) {
    addWarning(
      warnings,
      part,
      'unsupported-alignment',
      'Paragraph alignment has an unsupported value and was left unresolved.',
      { path, element: 'jc', value: rawValue },
    )
    return undefined
  }
  return alignment
}

function parseParagraphProperties(
  paragraphProperties: Element | undefined,
  part: DocxDirectionSourcePart,
  warnings: DocxDirectionWarning[],
  path: string,
): DocxParagraphProperties {
  if (!paragraphProperties) return {}
  const result: DocxParagraphProperties = {}
  const bidi = firstDirectWordChild(paragraphProperties, 'bidi')
  if (bidi) {
    const direction = parseDirectionElement(bidi, part, warnings, path)
    if (direction) result.direction = direction
  }
  const alignmentElement = firstDirectWordChild(paragraphProperties, 'jc')
  if (alignmentElement) {
    const alignment = parseAlignmentElement(alignmentElement, part, warnings, path)
    if (alignment) result.alignment = alignment
  }
  return result
}

function parseBooleanAttribute(value: string | undefined): boolean | undefined {
  if (value === undefined) return undefined
  const normalized = value.trim().toLowerCase()
  if (['1', 'true', 'on'].includes(normalized)) return true
  if (['0', 'false', 'off'].includes(normalized)) return false
  return undefined
}

function parseStyleReference(
  paragraphProperties: Element | undefined,
  part: DocxDirectionSourcePart,
  warnings: DocxDirectionWarning[],
  path: string,
): string | undefined {
  if (!paragraphProperties) return undefined
  const styleElement = firstDirectWordChild(paragraphProperties, 'pStyle')
  if (!styleElement) return undefined
  const rawValue = wordAttribute(styleElement, 'val')
  if (rawValue === undefined || rawValue.length === 0) {
    addWarning(
      warnings,
      part,
      'malformed-style-reference',
      'Paragraph style reference is missing its required value and was left unresolved.',
      { path, element: 'pStyle', ...(rawValue !== undefined ? { value: rawValue } : {}) },
    )
    return undefined
  }
  return rawValue
}

function styleStatusFor(
  styleId: string | undefined,
  state: ExtractionState,
  path: string,
): DocxStyleReferenceStatus {
  if (!styleId) return 'none'
  if (state.stylesAvailability === 'loaded') {
    if (Object.prototype.hasOwnProperty.call(state.styles, styleId)) return 'resolved'
    addWarning(
      state.warnings,
      state.part,
      'missing-style',
      'Paragraph references a style that is not defined in word/styles.xml.',
      { path, element: 'pStyle', value: styleId },
    )
    return 'missing'
  }
  if (state.stylesAvailability === 'unreadable') return 'unresolved'
  return 'unresolved'
}

function resolutionOf(value: unknown): DocxPropertyResolution {
  return value === undefined ? 'unresolved' : 'direct'
}

function parseParagraph(
  paragraph: Element,
  path: string,
  state: ExtractionState,
  context: TraversalContext,
): void {
  const paragraphProperties = firstDirectWordChild(paragraph, 'pPr')
  const styleId = parseStyleReference(paragraphProperties, state.part, state.warnings, path)
  const direct = parseParagraphProperties(paragraphProperties, state.part, state.warnings, path)
  const styleStatus = styleStatusFor(styleId, state, path)
  const metadata: DocxParagraphDirectionMetadata = {
    id: `${state.part}:${path}`,
    part: state.part,
    order: state.partMetadata.paragraphs.length,
    path,
    ...(context.tableId ? { tableId: context.tableId } : {}),
    ...(context.cell ? { cellId: context.cell.id } : {}),
    ...(context.noteId ? { noteId: context.noteId } : {}),
    ...(context.noteType ? { noteType: context.noteType } : {}),
    ...(styleId ? { styleId } : {}),
    styleStatus,
    direct,
    resolution: {
      direction: resolutionOf(direct.direction),
      alignment: resolutionOf(direct.alignment),
    },
  }
  state.partMetadata.paragraphs.push(metadata)
  context.cell?.paragraphIds.push(metadata.id)
}

function parseTable(
  tableElement: Element,
  path: string,
  state: ExtractionState,
  context: TraversalContext,
): void {
  const tableProperties = firstDirectWordChild(tableElement, 'tblPr')
  const bidiVisual = tableProperties ? firstDirectWordChild(tableProperties, 'bidiVisual') : undefined
  let visualDirection: DocxTextDirection | undefined
  if (bidiVisual) {
    const rawValue = wordAttribute(bidiVisual, 'val')
    const explicit = parseBooleanAttribute(rawValue)
    if (rawValue === undefined) {
      visualDirection = 'rtl'
    } else if (explicit !== undefined) {
      visualDirection = explicit ? 'rtl' : 'ltr'
    } else {
      addWarning(
        state.warnings,
        state.part,
        'unsupported-direction',
        'Table bidiVisual has an unsupported boolean value and was left unresolved.',
        { path, element: 'bidiVisual', value: rawValue },
      )
    }
  }
  const metadata: DocxTableDirectionMetadata = {
    id: `${state.part}:${path}`,
    part: state.part,
    order: state.partMetadata.tables.length,
    path,
    ...(context.tableId ? { parentTableId: context.tableId } : {}),
    direct: {
      ...(visualDirection ? { visualDirection } : {}),
    },
    resolution: {
      direction: resolutionOf(visualDirection),
    },
  }
  state.partMetadata.tables.push(metadata)
  const tableContext: TraversalContext = {
    ...context,
    tableId: metadata.id,
    cell: undefined,
  }

  let rowIndex = 0
  for (const row of directWordChildren(tableElement, 'tr')) {
    const rowPath = `${path}/tr[${rowIndex}]`
    let cellIndex = 0
    for (const cellElement of directWordChildren(row, 'tc')) {
      const cellPath = `${rowPath}/tc[${cellIndex}]`
      const cell: DocxTableCellMetadata = {
        id: `${state.part}:${cellPath}`,
        tableId: metadata.id,
        part: state.part,
        path: cellPath,
        rowIndex,
        cellIndex,
        paragraphIds: [],
      }
      state.partMetadata.cells.push(cell)
      walkBlockContainer(cellElement, cellPath, state, {
        ...tableContext,
        cell,
      })
      cellIndex += 1
    }
    rowIndex += 1
  }
}

function incrementSegment(counts: Map<string, number>, name: string): string {
  const index = counts.get(name) ?? 0
  counts.set(name, index + 1)
  return `${name}[${index}]`
}

function walkBlockContainer(
  container: Element,
  path: string,
  state: ExtractionState,
  context: TraversalContext,
): void {
  const counts = new Map<string, number>()
  for (const child of childElements(container)) {
    if (!isWordElement(child)) continue
    const name = localName(child)
    if (name === 'p') {
      parseParagraph(child, `${path}/${incrementSegment(counts, 'p')}`, state, context)
      continue
    }
    if (name === 'tbl') {
      parseTable(child, `${path}/${incrementSegment(counts, 'tbl')}`, state, context)
      continue
    }
    // Walk through supported structural wrappers (for example sdt/sdtContent or
    // block-level revision containers) while preserving a deterministic path.
    walkBlockContainer(child, `${path}/${incrementSegment(counts, name)}`, state, context)
  }
}

function parseDocumentPart(documentNode: XMLDocument, state: ExtractionState): void {
  const root = documentNode.documentElement
  if (!root) {
    addWarning(state.warnings, 'document', 'missing-body', 'The main document has no root element.', { path: 'document' })
    return
  }
  const body = firstDirectWordChild(root, 'body')
  if (!body) {
    addWarning(state.warnings, 'document', 'missing-body', 'The main document has no w:body element.', { path: 'document' })
    return
  }
  walkBlockContainer(body, 'body', state, {})
}

function parseNotePart(
  part: 'footnotes' | 'endnotes',
  partPath: string,
  partDocument: XMLDocument,
  direction: ExtractedDocxDirection,
  stylesAvailability: StylesAvailability,
): void {
  const partMetadata = createPartMetadata(part, partPath)
  direction.parts[part] = partMetadata
  const state: ExtractionState = {
    part,
    partMetadata,
    stylesAvailability,
    styles: direction.styles,
    warnings: direction.warnings,
  }
  const root = partDocument.documentElement
  if (!root) return
  const noteName = part === 'footnotes' ? 'footnote' : 'endnote'
  const noteCounts = new Map<string, number>()
  for (const note of directWordChildren(root, noteName)) {
    const noteId = wordAttribute(note, 'id')
    const noteType = wordAttribute(note, 'type')
    const notePath = `${part}/${incrementSegment(noteCounts, noteName)}`
    walkBlockContainer(note, notePath, state, {
      ...(noteId ? { noteId } : {}),
      ...(noteType ? { noteType } : {}),
    })
  }
}

function parseStylesPart(
  stylesNode: XMLDocument,
  direction: ExtractedDocxDirection,
): void {
  const root = stylesNode.documentElement
  if (!root) return
  for (const child of directWordChildren(root)) {
    const name = localName(child)
    if (name === 'docDefaults') {
      const paragraphPropertiesDefault = firstDirectWordChild(child, 'pPrDefault')
      const paragraphProperties = paragraphPropertiesDefault
        ? firstDirectWordChild(paragraphPropertiesDefault, 'pPr')
        : undefined
      Object.assign(
        direction.documentDefaults.paragraph,
        parseParagraphProperties(paragraphProperties, 'styles', direction.warnings, 'styles/docDefaults/pPrDefault/pPr'),
      )
      continue
    }
    if (name !== 'style') continue
    const type = wordAttribute(child, 'type')
    if (type !== 'paragraph') continue
    const styleId = wordAttribute(child, 'styleId')
    if (!styleId) {
      addWarning(
        direction.warnings,
        'styles',
        'malformed-style',
        'A paragraph style definition is missing its required styleId and was skipped.',
        { path: 'styles/style', element: 'style' },
      )
      continue
    }
    const stylePath = `styles/style[${styleId}]`
    const nameElement = firstDirectWordChild(child, 'name')
    const styleName = nameElement ? wordAttribute(nameElement, 'val') : undefined
    const basedOnElement = firstDirectWordChild(child, 'basedOn')
    const basedOn = basedOnElement ? wordAttribute(basedOnElement, 'val') : undefined
    const defaultAttribute = wordAttribute(child, 'default')
    const isDefault = parseBooleanAttribute(defaultAttribute)
    const paragraphProperties = firstDirectWordChild(child, 'pPr')
    const direct = parseParagraphProperties(paragraphProperties, 'styles', direction.warnings, stylePath)
    direction.styles[styleId] = {
      id: styleId,
      type: 'paragraph',
      ...(styleName ? { name: styleName } : {}),
      ...(basedOn ? { basedOn } : {}),
      ...(isDefault !== undefined ? { default: isDefault } : {}),
      direct,
    }
  }
}

async function loadStyles(
  zip: JSZip,
  direction: ExtractedDocxDirection,
): Promise<StylesAvailability> {
  const stylesPath = await findRelatedPartPath(zip, 'word/', 'styles', 'word/styles.xml')
  const stylesFile = zip.file(stylesPath) ?? zip.file('word/styles.xml')
  if (!stylesFile) return 'absent'
  try {
    const stylesNode = parseXmlDocument(await stylesFile.async('string'))
    parseStylesPart(stylesNode, direction)
    return 'loaded'
  } catch {
    addWarning(
      direction.warnings,
      'styles',
      'unreadable-part',
      'Direction metadata could not be read from the styles part.',
      { path: stylesPath, element: 'styles' },
    )
    return 'unreadable'
  }
}

async function loadNotePart(
  zip: JSZip,
  part: 'footnotes' | 'endnotes',
  direction: ExtractedDocxDirection,
  stylesAvailability: StylesAvailability,
): Promise<void> {
  const expectedName = part === 'footnotes' ? 'footnotes' : 'endnotes'
  const fallbackPath = `word/${part}.xml`
  const partPath = await findRelatedPartPath(zip, 'word/', expectedName, fallbackPath)
  const partFile = zip.file(partPath) ?? zip.file(fallbackPath)
  if (!partFile) return
  const actualPath = zip.file(partPath) ? partPath : fallbackPath
  try {
    const noteDocument = parseXmlDocument(await partFile.async('string'))
    parseNotePart(part, actualPath, noteDocument, direction, stylesAvailability)
  } catch {
    addWarning(
      direction.warnings,
      part,
      'unreadable-part',
      `Direction metadata could not be read from the ${part} part.`,
      { path: actualPath, element: expectedName },
    )
  }
}

export async function extractDocxDirection(arrayBuffer: ArrayBuffer): Promise<ExtractedDocxDirection> {
  const direction = createEmptyDirection()
  let zip: JSZip
  try {
    zip = await JSZip.loadAsync(arrayBuffer)
  } catch {
    addWarning(
      direction.warnings,
      'package',
      'unreadable-package',
      'Direction metadata could not be extracted because the DOCX package could not be read.',
      { path: 'package' },
    )
    direction.hasWarnings = true
    return direction
  }

  const stylesAvailability = await loadStyles(zip, direction)
  const documentFile = zip.file('word/document.xml')
  if (!documentFile) {
    addWarning(
      direction.warnings,
      'document',
      'missing-document-part',
      'Direction metadata could not be extracted because word/document.xml is missing.',
      { path: 'word/document.xml' },
    )
  } else {
    const state: ExtractionState = {
      part: 'document',
      partMetadata: direction.parts.document,
      stylesAvailability,
      styles: direction.styles,
      warnings: direction.warnings,
    }
    try {
      const documentNode = parseXmlDocument(await documentFile.async('string'))
      parseDocumentPart(documentNode, state)
    } catch {
      addWarning(
        direction.warnings,
        'document',
        'unreadable-part',
        'Direction metadata could not be read from word/document.xml.',
        { path: 'word/document.xml', element: 'document' },
      )
    }
  }

  await loadNotePart(zip, 'footnotes', direction, stylesAvailability)
  await loadNotePart(zip, 'endnotes', direction, stylesAvailability)
  direction.hasWarnings = direction.warnings.length > 0
  return direction
}
