import DOMPurify from 'dompurify'

const allowedTags = ['h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p', 'strong', 'b', 'em', 'i', 'br']

export function sanitizeDocxHtml(html: string): string {
  return DOMPurify.sanitize(html, {
    ALLOWED_TAGS: allowedTags,
    ALLOWED_ATTR: [],
    ALLOW_DATA_ATTR: false,
    ALLOW_ARIA_ATTR: false,
    KEEP_CONTENT: true,
  })
}

export function hasUsableDocumentContent(html: string): boolean {
  const parsedDocument = new DOMParser().parseFromString(html, 'text/html')
  return (parsedDocument.body.textContent ?? '').trim().length > 0
}
