export class FileReadError extends Error {
  constructor() {
    super('The browser could not read this file.')
    this.name = 'FileReadError'
  }
}

export async function readFileAsArrayBuffer(file: File): Promise<ArrayBuffer> {
  try {
    return await file.arrayBuffer()
  } catch {
    throw new FileReadError()
  }
}
