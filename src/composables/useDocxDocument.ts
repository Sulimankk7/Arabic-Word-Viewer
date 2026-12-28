import { ref } from 'vue'
import { DocxConversionError, convertDocxToHtml } from '../utils/docxConverter'
import { hasUsableDocumentContent, sanitizeDocxHtml } from '../utils/htmlSanitizer'
import type { DocumentViewErrorCode, DocumentViewStatus } from '../types/document'

export function useDocxDocument() {
  const status = ref<DocumentViewStatus>('idle')
  const sanitizedHtml = ref<string | null>(null)
  const hasWarnings = ref(false)
  const errorCode = ref<DocumentViewErrorCode | null>(null)
  let conversionId = 0

  async function loadDocument(arrayBuffer: ArrayBuffer | null): Promise<void> {
    const currentConversion = ++conversionId
    sanitizedHtml.value = null
    hasWarnings.value = false
    errorCode.value = null

    if (!arrayBuffer) {
      status.value = 'idle'
      return
    }

    status.value = 'converting'

    try {
      const conversion = await convertDocxToHtml(arrayBuffer)
      if (currentConversion !== conversionId) return

      const safeHtml = sanitizeDocxHtml(conversion.html)
      if (!hasUsableDocumentContent(safeHtml)) {
        errorCode.value = 'empty-content'
        status.value = 'error'
        return
      }

      sanitizedHtml.value = safeHtml
      hasWarnings.value = conversion.hasWarnings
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
    sanitizedHtml.value = null
    hasWarnings.value = false
    errorCode.value = null
  }

  return { status, sanitizedHtml, hasWarnings, errorCode, loadDocument, clearDocument }
}
