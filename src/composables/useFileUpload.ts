import { computed, ref, shallowRef } from 'vue'
import { validateDocxFile } from '../utils/fileValidation'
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
  const isBusy = computed(() => status.value === 'validating' || status.value === 'reading')
  let operationId = 0

  function fail(code: UploadErrorCode): void {
    document.value = null
    selectedMetadata.value = null
    errorCode.value = code
    status.value = 'error'
  }

  async function handleFileSelection(file: File | null): Promise<void> {
    if (!file || isBusy.value) return

    const currentOperation = ++operationId
    document.value = null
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
    replaceFile,
    clearFile,
  }
}
