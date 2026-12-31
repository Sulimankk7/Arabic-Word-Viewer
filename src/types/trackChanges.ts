export type TrackChangeType = 'insertion' | 'deletion' | 'moveFrom' | 'moveTo'

export type TrackChangeVerticalAlign = 'superscript' | 'subscript'

export interface TrackChangeFormatting {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  verticalAlign?: TrackChangeVerticalAlign
  rtl?: boolean
  language?: string
  styleId?: string
}

export interface TrackChangeTextRun {
  text: string
  paragraphIndex: number
  formatting?: TrackChangeFormatting
}

export interface TrackChangeContent {
  text: string
  runs: TrackChangeTextRun[]
}

export interface TrackChangePosition {
  /** Zero-based revision order in the document. */
  order: number
  /** Zero-based enclosing paragraph index in document order. */
  paragraphIndex: number
  /** Zero-based character offset in the paragraph before this revision starts. */
  paragraphOffset: number
}

export interface ExtractedTrackChange {
  type: TrackChangeType
  id: string | null
  author: string | null
  date: string | null
  position: TrackChangePosition
  original: TrackChangeContent
  changed: TrackChangeContent
}

export type TrackChangeWarningCode =
  | 'missing-change-id'
  | 'unsupported-revision-element'
  | 'unsupported-revision-namespace'
  | 'nested-revision'
  | 'unsupported-content'
  | 'unreadable-document'
  | 'rendering-fallback'

export interface TrackChangeWarning {
  code: TrackChangeWarningCode
  message: string
  part: 'word/document.xml'
  changeId: string | null
  element: string | null
}

export interface ExtractedTrackChanges {
  changes: ExtractedTrackChange[]
  warnings: TrackChangeWarning[]
  hasWarnings: boolean
}
