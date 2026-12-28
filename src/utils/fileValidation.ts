import { DOCX_EXTENSION, DOCX_MIME_TYPE, MAX_FILE_SIZE } from '../constants/file'
import type { FileValidationResult } from '../types/file'

const acceptedMimeTypes: readonly string[] = [
  DOCX_MIME_TYPE,
  'application/zip',
  'application/octet-stream',
  'application/x-zip-compressed',
]

const docxZipSignature = [0x50, 0x4b, 0x03, 0x04] as const

export async function validateDocxFile(file: File): Promise<FileValidationResult> {
  const extension = file.name.slice(file.name.lastIndexOf('.')).toLowerCase()
  if (extension !== DOCX_EXTENSION) {
    return { valid: false, error: 'unsupported-extension' }
  }

  if (file.size > MAX_FILE_SIZE) {
    return { valid: false, error: 'too-large' }
  }

  if (file.size === 0) {
    return { valid: false, error: 'empty-file' }
  }

  const mimeType = file.type.toLowerCase()
  if (mimeType !== '' && !acceptedMimeTypes.includes(mimeType)) {
    return { valid: false, error: 'unsupported-extension' }
  }

  try {
    const signature = new Uint8Array(await file.slice(0, docxZipSignature.length).arrayBuffer())
    const hasDocxZipSignature = docxZipSignature.every((byte, index) => signature[index] === byte)
    return hasDocxZipSignature
      ? { valid: true }
      : { valid: false, error: 'invalid-signature' }
  } catch {
    return { valid: false, error: 'read-failure' }
  }
}
