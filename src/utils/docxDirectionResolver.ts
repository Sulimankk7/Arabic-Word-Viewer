import type {
  DocxBidiState,
  DocxDirectionPartMetadata,
  DocxDirectionSourcePart,
  DocxDirectionWarning,
  DocxParagraphAlignment,
  DocxParagraphDirectionMetadata,
  DocxParagraphStyleMetadata,
  DocxResolutionSource,
  DocxTableDirectionMetadata,
  DocxTextDirection,
  ExtractedDocxDirection,
  ResolvedDocxAlignmentValue,
  ResolvedDocxDirection,
  ResolvedDocxDirectionValue,
  ResolvedDocxParagraphMetadata,
  ResolvedDocxPartMetadata,
  ResolvedDocxTableMetadata,
} from '../types/docxDirection'

interface ResolvedValue<T extends string> {
  value?: T
  source: DocxResolutionSource
  styleId?: string
}

interface ResolutionContext {
  warnings: DocxDirectionWarning[]
  styles: Record<string, DocxParagraphStyleMetadata>
  defaultStyleId?: string
  defaultDirection?: DocxTextDirection
  defaultAlignment?: DocxParagraphAlignment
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

function findDefaultStyle(
  styles: Record<string, DocxParagraphStyleMetadata>,
  warnings: DocxDirectionWarning[],
): string | undefined {
  const defaults = Object.values(styles).filter((style) => style.default === true)
  if (defaults.length > 1) {
    addWarning(
      warnings,
      'styles',
      'ambiguous-default-style',
      'Multiple default paragraph styles were found; the first definition in document order is used.',
      { path: 'styles', element: 'style', value: defaults.map((style) => style.id).join(',') },
    )
  }
  return defaults[0]?.id
}

function resolveProperty<T extends string>(
  directValue: T | undefined,
  paragraph: DocxParagraphDirectionMetadata,
  context: ResolutionContext,
  property: 'direction' | 'alignment',
  readStyleValue: (style: DocxParagraphStyleMetadata) => T | undefined,
  defaultValue: T | undefined,
): ResolvedValue<T> {
  if (directValue !== undefined) {
    return { value: directValue, source: 'direct' }
  }

  let currentStyleId = paragraph.styleId ?? context.defaultStyleId
  const visited = new Set<string>()
  let firstStyle = true

  while (currentStyleId) {
    if (visited.has(currentStyleId)) {
      addWarning(
        context.warnings,
        paragraph.part,
        'circular-style-reference',
        `Paragraph ${property} resolution stopped because the paragraph style basedOn chain contains a cycle.`,
        { path: paragraph.path, element: 'basedOn', value: currentStyleId },
      )
      break
    }
    visited.add(currentStyleId)

    const style = context.styles[currentStyleId]
    if (!style) {
      addWarning(
        context.warnings,
        paragraph.part,
        'missing-style',
        `Paragraph ${property} resolution could not find a referenced paragraph style.`,
        { path: paragraph.path, element: 'pStyle', value: currentStyleId },
      )
      break
    }

    const styleValue = readStyleValue(style)
    if (styleValue !== undefined) {
      return {
        value: styleValue,
        source: firstStyle ? 'style' : 'basedOn',
        styleId: currentStyleId,
      }
    }

    currentStyleId = style.basedOn
    firstStyle = false
  }

  if (defaultValue !== undefined) {
    return { value: defaultValue, source: 'documentDefaults' }
  }
  return { source: 'unresolved' }
}

function bidiStateFor(value: DocxTextDirection | undefined): DocxBidiState {
  if (value === 'rtl') return 'enabled'
  if (value === 'ltr') return 'disabled'
  return 'unresolved'
}

function resolveDirectionValue(resolved: ResolvedValue<DocxTextDirection>): ResolvedDocxDirectionValue {
  return {
    ...(resolved.value ? { value: resolved.value } : {}),
    source: resolved.source,
    ...(resolved.styleId ? { styleId: resolved.styleId } : {}),
    bidi: bidiStateFor(resolved.value),
  }
}

function resolveAlignmentValue(resolved: ResolvedValue<DocxParagraphAlignment>): ResolvedDocxAlignmentValue {
  return {
    ...(resolved.value ? { value: resolved.value } : {}),
    source: resolved.source,
    ...(resolved.styleId ? { styleId: resolved.styleId } : {}),
  }
}

function resolveParagraph(
  paragraph: DocxParagraphDirectionMetadata,
  context: ResolutionContext,
): ResolvedDocxParagraphMetadata {
  const direction = resolveDirectionValue(resolveProperty(
    paragraph.direct.direction,
    paragraph,
    context,
    'direction',
    (style) => style.direct.direction,
    context.defaultDirection,
  ))
  const alignment = resolveAlignmentValue(resolveProperty(
    paragraph.direct.alignment,
    paragraph,
    context,
    'alignment',
    (style) => style.direct.alignment,
    context.defaultAlignment,
  ))

  return {
    id: paragraph.id,
    part: paragraph.part,
    order: paragraph.order,
    path: paragraph.path,
    ...(paragraph.tableId ? { tableId: paragraph.tableId } : {}),
    ...(paragraph.cellId ? { cellId: paragraph.cellId } : {}),
    ...(paragraph.noteId ? { noteId: paragraph.noteId } : {}),
    ...(paragraph.noteType ? { noteType: paragraph.noteType } : {}),
    direction,
    alignment,
  }
}

function resolveTable(table: DocxTableDirectionMetadata): ResolvedDocxTableMetadata {
  const visualDirection = table.direct.visualDirection
  return {
    id: table.id,
    part: table.part,
    order: table.order,
    path: table.path,
    ...(table.parentTableId ? { parentTableId: table.parentTableId } : {}),
    direction: {
      ...(visualDirection ? { value: visualDirection } : {}),
      source: visualDirection ? 'direct' : 'unresolved',
      bidi: bidiStateFor(visualDirection),
    },
  }
}

function resolvePart(
  partMetadata: DocxDirectionPartMetadata,
  context: ResolutionContext,
): ResolvedDocxPartMetadata {
  return {
    part: partMetadata.part,
    partPath: partMetadata.partPath,
    paragraphs: partMetadata.paragraphs.map((paragraph) => resolveParagraph(paragraph, context)),
    tables: partMetadata.tables.map(resolveTable),
  }
}

export function resolveDocxDirection(extraction: ExtractedDocxDirection): ResolvedDocxDirection {
  const warnings: DocxDirectionWarning[] = []
  const defaultStyleId = findDefaultStyle(extraction.styles, warnings)
  const context: ResolutionContext = {
    warnings,
    styles: extraction.styles,
    ...(defaultStyleId ? { defaultStyleId } : {}),
    ...(extraction.documentDefaults.paragraph.direction
      ? { defaultDirection: extraction.documentDefaults.paragraph.direction }
      : {}),
    ...(extraction.documentDefaults.paragraph.alignment
      ? { defaultAlignment: extraction.documentDefaults.paragraph.alignment }
      : {}),
  }

  const document = resolvePart(extraction.parts.document, context)
  const footnotes = extraction.parts.footnotes
    ? resolvePart(extraction.parts.footnotes, context)
    : undefined
  const endnotes = extraction.parts.endnotes
    ? resolvePart(extraction.parts.endnotes, context)
    : undefined

  return {
    parts: {
      document,
      ...(footnotes ? { footnotes } : {}),
      ...(endnotes ? { endnotes } : {}),
    },
    warnings,
    hasWarnings: warnings.length > 0,
  }
}
