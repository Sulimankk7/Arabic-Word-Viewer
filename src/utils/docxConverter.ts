import type { DocxDirectionWarning, ExtractedDocxDirection, ResolvedDocxDirection } from '../types/docxDirection'
import { extractDocxDirection } from './docxDirectionExtraction'
import {
  collectMissingDirectionMarkerWarnings,
  decorateDocxDirectionHtml,
  prepareDocxDirectionMarkers,
} from './docxDirectionMarkers'
import { resolveDocxDirection } from './docxDirectionResolver'
import type { ExtractedDocxEquation } from './docxEquationExtraction'
import { extractDocxEquations, replaceDocxEquationMarkers } from './docxEquationExtraction'
import type { ExtractedDocxNotes } from './docxNoteExtraction'
import { extractDocxNotes, replaceDocxNoteMarkers } from './docxNoteExtraction'
import { repairDocxRelationships, replaceDocxMissingImageMarkers } from './docxRelationshipRepair'
import type { ExtractedTrackChanges } from '../types/trackChanges'
import { extractDocxTrackChanges } from './docxTrackChangesExtraction'
import { prepareDocxTrackChangesForRendering } from './docxTrackChangesRendering'

export class DocxConversionError extends Error {
  constructor() {
    super('DOCX conversion failed.')
    this.name = 'DocxConversionError'
  }
}

export interface DocxConversionResult {
  html: string
  hasWarnings: boolean
  equations: Record<string, ExtractedDocxEquation>
  notes: ExtractedDocxNotes
  trackChanges: ExtractedTrackChanges
  direction: ExtractedDocxDirection
  resolvedDirection: ResolvedDocxDirection
  directionCorrelation: {
    hasWarnings: boolean
    warnings: DocxDirectionWarning[]
  }
}

export async function convertDocxToHtml(arrayBuffer: ArrayBuffer): Promise<DocxConversionResult> {
  const { default: mammoth } = await import('mammoth')
  const direction = await extractDocxDirection(arrayBuffer)
  const resolvedDirection = resolveDocxDirection(direction)
  let trackChanges = await extractDocxTrackChanges(arrayBuffer)
  const trackRendering = await prepareDocxTrackChangesForRendering(
    arrayBuffer,
    trackChanges.changes.length > 0,
  )
  if (trackRendering.hasWarnings) {
    trackChanges = {
      ...trackChanges,
      warnings: [
        ...trackChanges.warnings,
        {
          code: 'rendering-fallback',
          message: 'Tracked changes were displayed with a fallback because revision markers could not be prepared.',
          part: 'word/document.xml',
          changeId: null,
          element: null,
        },
      ],
      hasWarnings: true,
    }
  }
  const directionMarkers = await prepareDocxDirectionMarkers(
    trackRendering.arrayBuffer,
    resolvedDirection,
  )
  const repaired = await repairDocxRelationships(directionMarkers.arrayBuffer)
  const extracted = await extractDocxEquations(repaired.arrayBuffer)
  const noteExtraction = await extractDocxNotes(extracted.arrayBuffer, extracted.equations)
  const nodeBufferConstructor = (globalThis as {
    Buffer?: { from(value: ArrayBuffer): Uint8Array }
  }).Buffer
  const conversionInput = {
    arrayBuffer: noteExtraction.arrayBuffer,
    ...(nodeBufferConstructor ? { buffer: nodeBufferConstructor.from(noteExtraction.arrayBuffer) } : {}),
  }
  const result = await mammoth.convertToHtml(
    conversionInput as { arrayBuffer: ArrayBuffer },
    { externalFileAccess: false, styleMap: ['u => u'] },
  ).catch(() => {
    throw new DocxConversionError()
  })
  const hasFatalMessage = result.messages.some((message) => message.type === 'error')
  if (hasFatalMessage) throw new DocxConversionError()

  const markerReplacedHtml = replaceDocxNoteMarkers(
    replaceDocxEquationMarkers(
      replaceDocxMissingImageMarkers(result.value),
      extracted.equations,
    ),
    noteExtraction,
  )
  const mainDecoration = decorateDocxDirectionHtml(
    markerReplacedHtml,
    directionMarkers.markerPrefix,
    directionMarkers.markers,
  )
  const usedTokens = new Set(mainDecoration.usedTokens)
  const correlationWarnings: DocxDirectionWarning[] = [
    ...directionMarkers.warnings,
    ...mainDecoration.warnings,
  ]
  const decorateNote = (note: { id: string; contentHtml: string }): { id: string; contentHtml: string } => {
    const decorated = decorateDocxDirectionHtml(
      note.contentHtml,
      directionMarkers.markerPrefix,
      directionMarkers.markers,
    )
    for (const token of decorated.usedTokens) usedTokens.add(token)
    correlationWarnings.push(...decorated.warnings)
    return {
      id: note.id,
      contentHtml: decorated.html,
    }
  }
  const notes = {
    ...noteExtraction.notes,
    footnotes: noteExtraction.notes.footnotes.map(decorateNote),
    endnotes: noteExtraction.notes.endnotes.map(decorateNote),
  }
  correlationWarnings.push(...collectMissingDirectionMarkerWarnings(directionMarkers.markers, usedTokens))

  return {
    html: mainDecoration.html,
    hasWarnings: repaired.hasWarnings
      || extracted.hasWarnings
      || noteExtraction.hasWarnings
      || result.messages.some((message) => message.type === 'warning'),
    equations: extracted.equations,
    notes,
    trackChanges,
    direction,
    resolvedDirection,
    directionCorrelation: {
      hasWarnings: correlationWarnings.length > 0,
      warnings: correlationWarnings,
    },
  }
}
