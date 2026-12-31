import { ref, shallowRef } from 'vue'
import type { CanonicalDocument } from '../types/canonicalDocument'
import type { ExtractedTrackChanges } from '../types/trackChanges'
import type { ImportedNoteContent } from '../utils/canonicalDocumentAdapter'
import { canonicalDocumentToHtml, htmlToCanonicalDocument } from '../utils/canonicalDocumentAdapter'
import { DocxConversionError, convertDocxToHtml } from '../utils/docxConverter'
import type { ExtractedDocxNotes } from '../utils/docxNoteExtraction'
import { hasUsableDocumentContent, sanitizeDocxHtmlWithWarnings } from '../utils/htmlSanitizer'
import type { DocumentViewErrorCode, DocumentViewStatus } from '../types/document'

function sanitizeImportedNotes(notes: ExtractedDocxNotes): {
  notes: { footnotes: ImportedNoteContent[]; endnotes: ImportedNoteContent[] }
  hasWarnings: boolean
} {
  let hasWarnings = false
  const sanitizeCollection = (collection: ExtractedDocxNotes['footnotes']): ImportedNoteContent[] =>
    collection.map((note) => {
      const sanitized = sanitizeDocxHtmlWithWarnings(note.contentHtml)
      if (sanitized.hasTableWarnings) hasWarnings = true
      return { id: note.id, html: sanitized.html }
    })
  return {
    notes: {
      footnotes: sanitizeCollection(notes.footnotes),
      endnotes: sanitizeCollection(notes.endnotes),
    },
    hasWarnings,
  }
}

export function useDocxDocument() {
  const status = ref<DocumentViewStatus>('idle')
  const renderedHtml = ref<string | null>(null)
  const canonicalDocument = shallowRef<CanonicalDocument | null>(null)
  const imageResources = shallowRef<Record<string, string>>({})
  const trackChanges = shallowRef<ExtractedTrackChanges | null>(null)
  const hasWarnings = ref(false)
  const hasConversionWarnings = ref(false)
  const hasTrackChangesWarnings = ref(false)
  const errorCode = ref<DocumentViewErrorCode | null>(null)
  let conversionId = 0

  async function loadDocument(arrayBuffer: ArrayBuffer | null): Promise<void> {
    const currentConversion = ++conversionId
    renderedHtml.value = null
    canonicalDocument.value = null
    imageResources.value = {}
    trackChanges.value = null
    hasWarnings.value = false
    hasConversionWarnings.value = false
    hasTrackChangesWarnings.value = false
    errorCode.value = null

    if (!arrayBuffer) {
      status.value = 'idle'
      return
    }

    status.value = 'converting'

    try {
      const conversion = await convertDocxToHtml(arrayBuffer)
      if (currentConversion !== conversionId) return
      trackChanges.value = conversion.trackChanges

      const sanitized = sanitizeDocxHtmlWithWarnings(conversion.html)
      if (!hasUsableDocumentContent(sanitized.html)) {
        errorCode.value = 'empty-content'
        status.value = 'error'
        return
      }

      const sanitizedNotes = sanitizeImportedNotes(conversion.notes)
      const canonicalConversion = htmlToCanonicalDocument(
        sanitized.html,
        conversion.equations,
        sanitizedNotes.notes,
        conversion.trackChanges,
      )
      imageResources.value = canonicalConversion.imageResources
      const serialization = canonicalDocumentToHtml(canonicalConversion.document, imageResources.value)
      canonicalDocument.value = canonicalConversion.document
      renderedHtml.value = serialization.html
      hasConversionWarnings.value = conversion.hasWarnings
        || sanitized.hasTableWarnings
        || sanitizedNotes.hasWarnings
        || canonicalConversion.hasWarnings
        || serialization.hasWarnings
      hasTrackChangesWarnings.value = conversion.trackChanges.hasWarnings
      hasWarnings.value = hasConversionWarnings.value || hasTrackChangesWarnings.value
      status.value = 'ready'
    } catch (error: unknown) {
      if (currentConversion !== conversionId) return

      errorCode.value = error instanceof DocxConversionError ? 'conversion-failed' : 'unexpected'
      status.value = 'error'
    } finally {
      if (currentConversion === conversionId && status.value === 'converting') {
        errorCode.value = 'unexpected'
        status.value = 'error'
      }
    }
  }

  function clearDocument(): void {
    conversionId += 1
    status.value = 'idle'
    renderedHtml.value = null
    canonicalDocument.value = null
    imageResources.value = {}
    trackChanges.value = null
    hasWarnings.value = false
    hasConversionWarnings.value = false
    hasTrackChangesWarnings.value = false
    errorCode.value = null
  }

  return {
    status,
    renderedHtml,
    canonicalDocument,
    imageResources,
    trackChanges,
    hasWarnings,
    hasConversionWarnings,
    hasTrackChangesWarnings,
    errorCode,
    loadDocument,
    clearDocument,
  }
}
