export type UploadStatus = 'idle' | 'downloading' | 'validating' | 'reading' | 'success' | 'error'

export type UploadErrorCode =
  | 'unsupported-extension'
  | 'too-large'
  | 'empty-file'
  | 'invalid-signature'
  | 'read-failure'
  | 'unexpected'
  | 'invalid-url'
  | 'unsupported-protocol'
  | 'blocked-host'
  | 'unsafe-redirect'
  | 'redirect-blocked'
  | 'too-many-redirects'
  | 'download-failed'
  | 'http-error'

export interface FileMetadata {
  name: string
  size: number
  mimeType: string
  lastModified: number
}

export interface LoadedDocument {
  metadata: FileMetadata
  buffer: ArrayBuffer
}

export type FileValidationResult =
  | { valid: true }
  | { valid: false; error: Exclude<UploadErrorCode, 'read-failure' | 'unexpected'> | 'read-failure' }
