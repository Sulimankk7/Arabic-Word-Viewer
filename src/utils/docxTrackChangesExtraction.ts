import JSZip from 'jszip'
import type {
  ExtractedTrackChange,
  ExtractedTrackChanges,
  TrackChangeContent,
  TrackChangeFormatting,
  TrackChangeTextRun,
  TrackChangeType,
  TrackChangeWarning,
  TrackChangeWarningCode,
} from '../types/trackChanges'
import {
  childElements,
  localName,
  parseXmlDocument,
  wordAttribute,
  wordNamespaces,
} from './docxPackage'

const documentPart = 'word/document.xml'

const revisionTypes: Readonly<Record<string, TrackChangeType>> = {
  ins: 'insertion',
  del: 'deletion',
  moveFrom: 'moveFrom',
  moveTo: 'moveTo',
}

const unsupportedRevisionElements = new Set([
  'rPrChange',
  'pPrChange',
  'sectPrChange',
  'tblPrChange',
  'tblPrExChange',
  'trPrChange',
  'tcPrChange',
  'tblGridChange',
  'numberingChange',
  'cellIns',
  'cellDel',
  'cellMerge',
])

const ignorableContentElements = new Set([
  'bookmarkStart',
  'bookmarkEnd',
  'commentRangeStart',
  'commentRangeEnd',
  'commentReference',
  'proofErr',
  'permStart',
  'permEnd',
  'lastRenderedPageBreak',
  'moveFromRangeStart',
  'moveFromRangeEnd',
  'moveToRangeStart',
  'moveToRangeEnd',
  'customXmlInsRangeStart',
  'customXmlInsRangeEnd',
  'customXmlDelRangeStart',
  'customXmlDelRangeEnd',
  'customXmlMoveFromRangeStart',
  'customXmlMoveFromRangeEnd',
  'customXmlMoveToRangeStart',
  'customXmlMoveToRangeEnd',
  'pPr',
  'rPr',
])

const traversableContainerElements = new Set([
  'hyperlink',
  'smartTag',
  'sdt',
  'sdtContent',
  'customXml',
  'fldSimple',
  // Table structure is traversed as a controlled fallback; the enclosing table emits one warning.
  'tr',
  'tc',
  'tblPr',
  'tblGrid',
  'trPr',
  'tcPr',
])

const skippedUnsupportedContentElements = new Set([
  'drawing',
  'pict',
  'object',
  'altChunk',
  'oMath',
  'oMathPara',
  'footnoteReference',
  'endnoteReference',
  'fldChar',
  'instrText',
  'delInstrText',
  'sym',
])

const emptyContent = (): TrackChangeContent => ({ text: '', runs: [] })

function addWarning(
  warnings: TrackChangeWarning[],
  code: TrackChangeWarningCode,
  message: string,
  changeId: string | null,
  element: string | null,
): void {
  warnings.push({
    code,
    message,
    part: documentPart,
    changeId,
    element,
  })
}

function isWordElement(element: Element): boolean {
  return wordNamespaces.has(element.namespaceURI ?? '')
}

function attributeValue(element: Element, name: string): string | null {
  const value = wordAttribute(element, name)
  return value !== undefined && value.length > 0 ? value : null
}

function isOn(element: Element): boolean {
  const value = wordAttribute(element, 'val')
  return value === undefined || !['0', 'false', 'off'].includes(value.toLowerCase())
}

function parseRunFormatting(run: Element): TrackChangeFormatting | undefined {
  const properties = childElements(run).find((child) =>
    isWordElement(child) && localName(child) === 'rPr')
  if (!properties) return undefined

  const formatting: TrackChangeFormatting = {}
  for (const property of childElements(properties)) {
    if (!isWordElement(property)) continue
    const name = localName(property)
    switch (name) {
      case 'b':
      case 'bCs':
        if (isOn(property)) formatting.bold = true
        break
      case 'i':
      case 'iCs':
        if (isOn(property)) formatting.italic = true
        break
      case 'u': {
        const value = wordAttribute(property, 'val')
        if (!value || value.toLowerCase() !== 'none') formatting.underline = true
        break
      }
      case 'strike':
      case 'dstrike':
        if (isOn(property)) formatting.strike = true
        break
      case 'vertAlign': {
        const value = wordAttribute(property, 'val')?.toLowerCase()
        if (value === 'superscript' || value === 'subscript') formatting.verticalAlign = value
        break
      }
      case 'rtl':
        if (isOn(property)) formatting.rtl = true
        break
      case 'lang': {
        const value = wordAttribute(property, 'bidi') ?? wordAttribute(property, 'val')
        if (value) formatting.language = value
        break
      }
      case 'rStyle': {
        const value = wordAttribute(property, 'val')
        if (value) formatting.styleId = value
        break
      }
    }
  }
  return Object.keys(formatting).length > 0 ? formatting : undefined
}

function collectRun(
  run: Element,
  paragraphIndex: number,
  changeId: string | null,
  warnings: TrackChangeWarning[],
): TrackChangeTextRun | null {
  const formatting = parseRunFormatting(run)
  let text = ''

  for (const child of childElements(run)) {
    const name = localName(child)
    if (!isWordElement(child)) {
      addWarning(warnings, 'unsupported-content', `Unsupported tracked content element: ${name}.`, changeId, name)
      continue
    }
    if (name === 'rPr') continue
    if (name === 't' || name === 'delText') {
      text += child.textContent ?? ''
      continue
    }
    switch (name) {
      case 'tab':
        text += '\t'
        break
      case 'br':
      case 'cr':
        text += '\n'
        break
      case 'noBreakHyphen':
        text += '\u2011'
        break
      case 'softHyphen':
        text += '\u00ad'
        break
      default:
        addWarning(warnings, 'unsupported-content', `Unsupported tracked run content element: ${name}.`, changeId, name)
        break
    }
  }

  if (!text) return null
  return {
    text,
    paragraphIndex,
    ...(formatting ? { formatting } : {}),
  }
}

interface ContentCollectorState {
  paragraphIndex: number
  encounteredParagraph: boolean
  runs: TrackChangeTextRun[]
}

function collectContentNodes(
  container: Node,
  state: ContentCollectorState,
  changeId: string | null,
  warnings: TrackChangeWarning[],
): void {
  for (const node of Array.from(container.childNodes)) {
    if (node.nodeType === 3) {
      const text = node.textContent ?? ''
      if (text.trim()) {
        addWarning(warnings, 'unsupported-content', 'Tracked revision contains text outside a run or text element.', changeId, '#text')
        state.runs.push({ text, paragraphIndex: state.paragraphIndex })
      }
      continue
    }
    if (node.nodeType !== 1) continue
    const element = node as Element
    const name = localName(element)
    if (!isWordElement(element)) {
      addWarning(warnings, 'unsupported-content', `Unsupported tracked content element: ${name}.`, changeId, name)
      continue
    }

    if (name === 'p') {
      if (!state.encounteredParagraph) {
        state.encounteredParagraph = true
      } else {
        state.paragraphIndex += 1
      }
      collectContentNodes(element, state, changeId, warnings)
      continue
    }
    if (name === 'r') {
      const run = collectRun(element, state.paragraphIndex, changeId, warnings)
      if (run) state.runs.push(run)
      continue
    }
    if (name === 't' || name === 'delText') {
      const text = element.textContent ?? ''
      if (text) state.runs.push({ text, paragraphIndex: state.paragraphIndex })
      continue
    }
    if (name === 'tab') {
      state.runs.push({ text: '\t', paragraphIndex: state.paragraphIndex })
      continue
    }
    if (name === 'br' || name === 'cr') {
      state.runs.push({ text: '\n', paragraphIndex: state.paragraphIndex })
      continue
    }
    if (name === 'noBreakHyphen') {
      state.runs.push({ text: '\u2011', paragraphIndex: state.paragraphIndex })
      continue
    }
    if (name === 'softHyphen') {
      state.runs.push({ text: '\u00ad', paragraphIndex: state.paragraphIndex })
      continue
    }
    if (name in revisionTypes) {
      addWarning(warnings, 'nested-revision', `Nested tracked revision "${name}" was extracted within another revision.`, changeId, name)
      collectContentNodes(element, state, changeId, warnings)
      continue
    }
    if (traversableContainerElements.has(name)) {
      collectContentNodes(element, state, changeId, warnings)
      continue
    }
    if (ignorableContentElements.has(name)) continue
    if (name === 'tbl') {
      addWarning(warnings, 'unsupported-content', 'Table structure inside a tracked revision was flattened to text where available.', changeId, name)
      collectContentNodes(element, state, changeId, warnings)
      continue
    }
    if (skippedUnsupportedContentElements.has(name)) {
      addWarning(warnings, 'unsupported-content', `Unsupported tracked content element: ${name}.`, changeId, name)
      continue
    }

    addWarning(warnings, 'unsupported-content', `Unsupported tracked revision content element: ${name}.`, changeId, name)
    collectContentNodes(element, state, changeId, warnings)
  }
}

function buildContent(runs: TrackChangeTextRun[]): TrackChangeContent {
  let text = ''
  let previousParagraphIndex: number | null = null
  for (const run of runs) {
    if (text.length > 0 && previousParagraphIndex !== null && run.paragraphIndex !== previousParagraphIndex) {
      if (!text.endsWith('\n')) text += '\n'
    }
    text += run.text
    previousParagraphIndex = run.paragraphIndex
  }
  return { text, runs }
}

interface CandidateChange {
  element: Element
  type: TrackChangeType
  id: string | null
  author: string | null
  date: string | null
  position: ExtractedTrackChange['position']
  insideParagraph: boolean
}

interface OffsetContext {
  paragraphIndex: number
  offset: number
  insideParagraph: boolean
}

function extractFromDocument(documentNode: XMLDocument): ExtractedTrackChanges {
  const warnings: TrackChangeWarning[] = []
  const candidates: CandidateChange[] = []
  const nextParagraphIndex = { value: 0 }

  function visitChildren(parent: Node, context: OffsetContext, insideRevision: boolean): void {
    for (const child of childElements(parent as Element)) {
      const name = localName(child)
      const inWord = isWordElement(child)
      const isRevisionName = name in revisionTypes
      const isRevision = isRevisionName && inWord

      let childContext = context
      if (inWord && name === 'p') {
        childContext = {
          paragraphIndex: nextParagraphIndex.value,
          offset: 0,
          insideParagraph: true,
        }
        nextParagraphIndex.value += 1
      }

      if (isRevisionName && !inWord) {
        addWarning(
          warnings,
          'unsupported-revision-namespace',
          `Tracked revision element "${name}" uses an unsupported namespace.`,
          null,
          name,
        )
      } else if (isRevision && !insideRevision) {
        const type = revisionTypes[name] as TrackChangeType
        const id = attributeValue(child, 'id')
        const author = attributeValue(child, 'author')
        const date = attributeValue(child, 'date')
        if (id === null) {
          addWarning(warnings, 'missing-change-id', `Tracked revision "${name}" has no change ID.`, null, name)
        }
        const positionParagraphIndex = childContext.insideParagraph
          ? childContext.paragraphIndex
          : nextParagraphIndex.value
        candidates.push({
          element: child,
          type,
          id,
          author,
          date,
          insideParagraph: childContext.insideParagraph,
          position: {
            order: candidates.length,
            paragraphIndex: positionParagraphIndex,
            paragraphOffset: childContext.insideParagraph ? childContext.offset : 0,
          },
        })
      } else if (inWord && !isRevision && unsupportedRevisionElements.has(name)) {
        addWarning(
          warnings,
          'unsupported-revision-element',
          `Unsupported tracked revision structure: ${name}.`,
          null,
          name,
        )
      }

      if (inWord && (name === 't' || name === 'delText' || name === 'instrText' || name === 'delInstrText')) {
        childContext.offset += child.textContent?.length ?? 0
      } else if (inWord && ['tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen'].includes(name)) {
        childContext.offset += 1
      }

      visitChildren(child, childContext, insideRevision || isRevision)
    }
  }

  const root = documentNode.documentElement
  if (root) {
    visitChildren(root, { paragraphIndex: -1, offset: 0, insideParagraph: false }, false)
  }

  const changes: ExtractedTrackChange[] = candidates.map((candidate) => {
    const collected = {
      paragraphIndex: candidate.position.paragraphIndex,
      encounteredParagraph: candidate.insideParagraph,
      runs: [] as TrackChangeTextRun[],
    }
    collectContentNodes(candidate.element, collected, candidate.id, warnings)
    const content = buildContent(collected.runs)
    const isInsertion = candidate.type === 'insertion' || candidate.type === 'moveTo'
    return {
      type: candidate.type,
      id: candidate.id,
      author: candidate.author,
      date: candidate.date,
      position: candidate.position,
      original: isInsertion ? emptyContent() : content,
      changed: isInsertion ? content : emptyContent(),
    }
  })

  return {
    changes,
    warnings,
    hasWarnings: warnings.length > 0,
  }
}

export async function extractDocxTrackChanges(arrayBuffer: ArrayBuffer): Promise<ExtractedTrackChanges> {
  try {
    const zip = await JSZip.loadAsync(arrayBuffer)
    const documentFile = zip.file(documentPart)
    if (!documentFile) {
      return { changes: [], warnings: [], hasWarnings: false }
    }
    const documentNode = parseXmlDocument(await documentFile.async('string'))
    return extractFromDocument(documentNode)
  } catch {
    return {
      changes: [],
      warnings: [{
        code: 'unreadable-document',
        message: 'Tracked changes could not be extracted because word/document.xml could not be read.',
        part: documentPart,
        changeId: null,
        element: null,
      }],
      hasWarnings: true,
    }
  }
}
