/** Language identifiers use BCP 47 tags, for example `ar` or `en-GB`. */
export type DocumentDirection = 'rtl' | 'ltr' | 'auto'

/** Logical or physical text alignment; start/end remain logical until rendering. */
export type TextAlignment = 'left' | 'right' | 'center' | 'justify' | 'start' | 'end'

/** A text style applied to a text run without adding wrapper nodes. */
export type TextMark = 'bold' | 'italic' | 'underline' | 'strikethrough' | 'superscript' | 'subscript'

export interface TextRun {
  type: 'text'
  text: string
  marks?: TextMark[]
  /** Optional overrides for mixed-language or bidirectional text. */
  language?: string
  direction?: DocumentDirection
}

export interface ImageResource {
  id: string
  mimeType: string
  resourceId: string
  altText?: string
  width?: number
  height?: number
}

export interface InlineImage extends ImageResource {
  type: 'inline-image'
}

export interface HyperlinkInline {
  type: 'hyperlink'
  href: string
  content: InlineContent[]
}

export interface EquationSource {
  /** LaTeX is renderer-neutral source produced by authors or converted from OMML. */
  format: 'latex'
  source: string
}

export interface OmmlEquationSource {
  /** Original OMML is retained when conversion is lossy, alongside a safe visual fallback. */
  format: 'omml'
  source: string
  fallbackLatex: string
}

export type CanonicalEquationSource = EquationSource | OmmlEquationSource

export interface InlineEquation {
  type: 'inline-equation'
  id?: string
  equation: CanonicalEquationSource
}

export interface FootnoteReference {
  type: 'footnote-reference'
  noteId: string
}

export interface EndnoteReference {
  type: 'endnote-reference'
  noteId: string
}

export type TrackChangeKind = 'insertion' | 'deletion' | 'moveFrom' | 'moveTo'

export interface TrackChangeInline {
  type: 'track-change'
  changeType: TrackChangeKind
  changeId?: string
  author?: string
  date?: string
  content: InlineContent[]
}

export type InlineContent =
  | TextRun
  | InlineImage
  | HyperlinkInline
  | InlineEquation
  | FootnoteReference
  | EndnoteReference
  | TrackChangeInline

export interface BlockAttributes {
  bookmarkIds?: string[]
  /** BCP 47 language tag. Omitted blocks inherit the document language. */
  language?: string
  /** Omitted blocks inherit the document direction. */
  direction?: DocumentDirection
  /** Optional alignment independent of direction. */
  alignment?: TextAlignment
}

export interface ParagraphBlock extends BlockAttributes {
  type: 'paragraph'
  content: InlineContent[]
}

export interface HeadingBlock extends BlockAttributes {
  type: 'heading'
  level: 1 | 2 | 3 | 4 | 5 | 6
  content: InlineContent[]
}

export interface ListItem extends BlockAttributes {
  type: 'list-item'
  /** Ordered block content allows nested lists and paragraphs. */
  content: BlockContent[]
}

export interface ListBlock extends BlockAttributes {
  type: 'list'
  kind: 'ordered' | 'unordered'
  /** Starting number for ordered lists; omitted means 1. */
  start?: number
  items: ListItem[]
}

export interface BlockquoteBlock extends BlockAttributes {
  type: 'blockquote'
  content: BlockContent[]
}

export interface TableCell extends BlockAttributes {
  /** Zero-based position within its row, accounting for prior cell spans. */
  columnIndex: number
  /** Header cells represent row or column headers without prescribing rendering. */
  header: boolean
  rowSpan?: number
  columnSpan?: number
  content: BlockContent[]
}

export interface TableRow {
  /** Cell array order preserves source order; columnIndex handles spanning cells. */
  cells: TableCell[]
}

export interface TableBlock extends BlockAttributes {
  type: 'table'
  rows: TableRow[]
}

export interface ImageBlock extends BlockAttributes, ImageResource {
  type: 'image'
}

export interface EquationBlock extends BlockAttributes {
  type: 'equation'
  id?: string
  equation: CanonicalEquationSource
}

export type BlockContent =
  | ParagraphBlock
  | HeadingBlock
  | ListBlock
  | BlockquoteBlock
  | TableBlock
  | ImageBlock
  | EquationBlock

export interface DocumentNote extends BlockAttributes {
  id: string
  content: BlockContent[]
}

export interface NoteSectionsMetadata {
  footnote?: BlockAttributes
  endnote?: BlockAttributes
}

export interface CanonicalDocumentMetadata {
  title?: string
}

/** Format-neutral, JSON-serializable representation of a logical document. */
export interface CanonicalDocument {
  schemaVersion: 1
  id: string
  metadata?: CanonicalDocumentMetadata
  language: string
  direction: DocumentDirection
  /** Array order is the canonical order of top-level document blocks. */
  content: BlockContent[]
  footnotes: DocumentNote[]
  endnotes: DocumentNote[]
  noteSections?: NoteSectionsMetadata
}
