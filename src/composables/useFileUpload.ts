import { computed, ref, shallowRef } from 'vue'
import { validateDocxFile } from '../utils/fileValidation'
import { DocumentDownloadError, downloadDocxFromUrl, validateDocumentUrl } from '../utils/documentUrl'
import { FileReadError, readFileAsArrayBuffer } from '../utils/fileReader'
import type { FileMetadata, LoadedDocument, UploadErrorCode, UploadStatus } from '../types/file'

function getFileMetadata(file: File): FileMetadata {
  return {
    name: file.name,
    size: file.size,
    mimeType: file.type,
    lastModified: file.lastModified,
  }
}

export function useFileUpload() {
  const status = ref<UploadStatus>('idle')
  const selectedMetadata = shallowRef<FileMetadata | null>(null)
  const document = shallowRef<LoadedDocument | null>(null)
  const errorCode = ref<UploadErrorCode | null>(null)
  const isBusy = computed(() =>
    status.value === 'downloading' || status.value === 'validating' || status.value === 'reading')
  let operationId = 0

  function fail(code: UploadErrorCode): void {
    document.value = null
    selectedMetadata.value = null
    errorCode.value = code
    status.value = 'error'
  }

  async function processFile(file: File, currentOperation: number): Promise<void> {
    selectedMetadata.value = getFileMetadata(file)
    errorCode.value = null
    status.value = 'validating'

    try {
      const validation = await validateDocxFile(file)
      if (currentOperation !== operationId) return

      if (!validation.valid) {
        fail(validation.error)
        return
      }

      status.value = 'reading'
      const buffer = await readFileAsArrayBuffer(file)
      if (currentOperation !== operationId) return

      document.value = { metadata: getFileMetadata(file), buffer }
      selectedMetadata.value = document.value.metadata
      status.value = 'success'
    } catch (error: unknown) {
      if (currentOperation !== operationId) return
      fail(error instanceof FileReadError ? 'read-failure' : 'unexpected')
    } finally {
      if (currentOperation === operationId && isBusy.value) {
        fail('unexpected')
      }
    }
  }

  async function handleFileSelection(file: File | null): Promise<void> {
    if (!file || isBusy.value) return

    const currentOperation = ++operationId
    document.value = null
    selectedMetadata.value = null
    errorCode.value = null
    await processFile(file, currentOperation)
  }

  async function handleUrlLoad(rawUrl: string): Promise<void> {
    if (isBusy.value) return

    const currentOperation = ++operationId
    document.value = null
    selectedMetadata.value = null
    errorCode.value = null

    const validation = validateDocumentUrl(rawUrl)
    if (!validation.valid) {
      fail(validation.error)
      return
    }

    selectedMetadata.value = {
      name: validation.fileName,
      size: 0,
      mimeType: '',
      lastModified: 0,
    }
    status.value = 'downloading'

    try {
      const file = await downloadDocxFromUrl(validation.url)
      if (currentOperation !== operationId) return
      await processFile(file, currentOperation)
    } catch (error: unknown) {
      if (currentOperation !== operationId) return
      fail(error instanceof DocumentDownloadError ? error.code : 'download-failed')
    }
  }

  function replaceFile(file: File | null): Promise<void> {
    return handleFileSelection(file)
  }

  function clearFile(): void {
    operationId += 1
    status.value = 'idle'
    selectedMetadata.value = null
    document.value = null
    errorCode.value = null
  }

  return {
    status,
    selectedMetadata,
    document,
    arrayBuffer: computed(() => document.value?.buffer ?? null),
    errorCode,
    isBusy,
    handleFileSelection,
    handleUrlLoad,
    replaceFile,
    clearFile,
  }
}
