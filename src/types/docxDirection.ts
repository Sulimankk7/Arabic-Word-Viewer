export type DocxDirectionPart = 'document' | 'footnotes' | 'endnotes'

export type DocxDirectionSourcePart = DocxDirectionPart | 'styles' | 'package'

export type DocxTextDirection = 'ltr' | 'rtl'

export type DocxParagraphAlignment = 'left' | 'right' | 'center' | 'justify' | 'start' | 'end'

export interface DocxParagraphProperties {
  direction?: DocxTextDirection
  alignment?: DocxParagraphAlignment
}

export type DocxPropertyResolution = 'direct' | 'unresolved'

export type DocxStyleReferenceStatus = 'none' | 'resolved' | 'missing' | 'unresolved'

export interface DocxParagraphDirectionMetadata {
  id: string
  part: DocxDirectionPart
  order: number
  path: string
  tableId?: string
  cellId?: string
  noteId?: string
  noteType?: string
  styleId?: string
  styleStatus: DocxStyleReferenceStatus
  direct: DocxParagraphProperties
  resolution: {
    direction: DocxPropertyResolution
    alignment: DocxPropertyResolution
  }
}

export interface DocxTableDirectionMetadata {
  id: string
  part: DocxDirectionPart
  order: number
  path: string
  parentTableId?: string
  direct: {
    visualDirection?: DocxTextDirection
  }
  resolution: {
    direction: DocxPropertyResolution
  }
}

export interface DocxTableCellMetadata {
  id: string
  tableId: string
  part: DocxDirectionPart
  path: string
  rowIndex: number
  cellIndex: number
  paragraphIds: string[]
}

export interface DocxDirectionPartMetadata {
  part: DocxDirectionPart
  partPath: string
  paragraphs: DocxParagraphDirectionMetadata[]
  tables: DocxTableDirectionMetadata[]
  cells: DocxTableCellMetadata[]
}

export interface DocxParagraphStyleMetadata {
  id: string
  type: 'paragraph'
  name?: string
  basedOn?: string
  default?: boolean
  direct: DocxParagraphProperties
}

export interface DocxDocumentDefaultsMetadata {
  paragraph: DocxParagraphProperties
}

export type DocxDirectionWarningCode =
  | 'unreadable-package'
  | 'unreadable-part'
  | 'missing-document-part'
  | 'missing-body'
  | 'unsupported-direction'
  | 'unsupported-alignment'
  | 'malformed-alignment'
  | 'malformed-style-reference'
  | 'missing-style'
  | 'malformed-style'
  | 'circular-style-reference'
  | 'ambiguous-default-style'
  | 'unmapped-paragraph'
  | 'unmapped-table'
  | 'unmapped-marker'
  | 'malformed-marker'
  | 'conflicting-metadata'

export interface DocxDirectionWarning {
  code: DocxDirectionWarningCode
  message: string
  part: DocxDirectionSourcePart
  path?: string
  element?: string
  value?: string
}

export interface ExtractedDocxDirection {
  parts: {
    document: DocxDirectionPartMetadata
    footnotes?: DocxDirectionPartMetadata
    endnotes?: DocxDirectionPartMetadata
  }
  styles: Record<string, DocxParagraphStyleMetadata>
  documentDefaults: DocxDocumentDefaultsMetadata
  warnings: DocxDirectionWarning[]
  hasWarnings: boolean
}

export type DocxResolutionSource = 'direct' | 'style' | 'basedOn' | 'documentDefaults' | 'unresolved'

export type DocxBidiState = 'enabled' | 'disabled' | 'unresolved'

export interface ResolvedDocxDirectionValue {
  value?: DocxTextDirection
  source: DocxResolutionSource
  styleId?: string
  bidi: DocxBidiState
}

export interface ResolvedDocxAlignmentValue {
  value?: DocxParagraphAlignment
  source: DocxResolutionSource
  styleId?: string
}

export interface ResolvedDocxParagraphMetadata {
  id: string
  part: DocxDirectionPart
  order: number
  path: string
  tableId?: string
  cellId?: string
  noteId?: string
  noteType?: string
  direction: ResolvedDocxDirectionValue
  alignment: ResolvedDocxAlignmentValue
}

export interface ResolvedDocxTableMetadata {
  id: string
  part: DocxDirectionPart
  order: number
  path: string
  parentTableId?: string
  direction: ResolvedDocxDirectionValue
}

export interface ResolvedDocxPartMetadata {
  part: DocxDirectionPart
  partPath: string
  paragraphs: ResolvedDocxParagraphMetadata[]
  tables: ResolvedDocxTableMetadata[]
}

export interface ResolvedDocxDirection {
  parts: {
    document: ResolvedDocxPartMetadata
    footnotes?: ResolvedDocxPartMetadata
    endnotes?: ResolvedDocxPartMetadata
  }
  warnings: DocxDirectionWarning[]
  hasWarnings: boolean
}
