import type { ExtractedDocxEquation } from './docxEquationExtraction'
import { extractDocxEquations, replaceDocxEquationMarkers } from './docxEquationExtraction'
import type { ExtractedDocxNotes } from './docxNoteExtraction'
import { extractDocxNotes, replaceDocxNoteMarkers } from './docxNoteExtraction'
import { repairDocxRelationships, replaceDocxMissingImageMarkers } from './docxRelationshipRepair'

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
}

export async function convertDocxToHtml(arrayBuffer: ArrayBuffer): Promise<DocxConversionResult> {
  const { default: mammoth } = await import('mammoth')
  const repaired = await repairDocxRelationships(arrayBuffer)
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
  )
  const hasFatalMessage = result.messages.some((message) => message.type === 'error')
  if (hasFatalMessage) throw new DocxConversionError()

  const html = replaceDocxNoteMarkers(
    replaceDocxEquationMarkers(
      replaceDocxMissingImageMarkers(result.value),
      extracted.equations,
    ),
    noteExtraction,
  )
  return {
    html,
    hasWarnings: repaired.hasWarnings
      || extracted.hasWarnings
      || noteExtraction.hasWarnings
      || result.messages.some((message) => message.type === 'warning'),
    equations: extracted.equations,
    notes: noteExtraction.notes,
  }
}
