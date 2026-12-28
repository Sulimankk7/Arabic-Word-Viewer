export class DocxConversionError extends Error {
  constructor() {
    super('DOCX conversion failed.')
    this.name = 'DocxConversionError'
  }
}

export interface DocxConversionResult {
  html: string
  hasWarnings: boolean
}

export async function convertDocxToHtml(arrayBuffer: ArrayBuffer): Promise<DocxConversionResult> {
  const { default: mammoth } = await import('mammoth')
  const result = await mammoth.convertToHtml({ arrayBuffer }, { externalFileAccess: false })
  const hasFatalMessage = result.messages.some((message) => message.type === 'error')
  if (hasFatalMessage) throw new DocxConversionError()

  return {
    html: result.value,
    hasWarnings: result.messages.some((message) => message.type === 'warning'),
  }
}
