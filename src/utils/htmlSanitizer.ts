import DOMPurify from 'dompurify'
import { imageMimeTypeFromDataUrl, isSafeHyperlink } from './documentSecurity'

const allowedTags = [
  'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'p', 'strong', 'b', 'em', 'i', 'u', 's', 'sub', 'sup', 'span', 'br',
  'table', 'thead', 'tbody', 'tfoot', 'tr', 'th', 'td',
  'ul', 'ol', 'li', 'blockquote',
  'a', 'img',
]
const allowedAttributes = [
  'colspan', 'rowspan', 'dir', 'lang', 'start', 'href', 'target', 'rel', 'src', 'alt', 'width', 'height', 'id', 'name',
  'data-awv-equation-id', 'data-awv-display', 'data-awv-note-placeholder', 'data-awv-note-id',
  'data-awv-missing-image', 'data-awv-dir', 'data-awv-align',
]
const validNoteId = /^-?\d{1,9}$/
const allowedTagsSet = new Set(allowedTags)
const allowedDirections = new Set(['ltr', 'rtl', 'auto'])
const allowedAlignments = new Set(['left', 'right', 'center', 'justify', 'start', 'end'])
const maximumTableSpan = 1000
const validBookmarkId = /^[A-Za-z0-9_][A-Za-z0-9_.:-]{0,127}$/
const validEquationId = /^eq-[1-9]\d{0,3}$/

export interface SanitizedDocxHtml {
  html: string
  /** True when any sanitization step removed, normalized, or rejected content. */
  hasTableWarnings: boolean
}

function isValidSpan(value: string): boolean {
  const span = Number(value)
  return Number.isInteger(span) && span >= 1 && span <= maximumTableSpan
}

function isValidDimension(value: string): boolean {
  return /^\d{1,5}$/.test(value) && Number(value) >= 1
}

function markupHasUnsupportedContent(parsed: Document): boolean {
  const body = parsed.body
  if (!body) return false

  for (const element of Array.from(body.querySelectorAll('*'))) {
    const tag = element.tagName.toLowerCase()
    if (!allowedTagsSet.has(tag)) return true

    for (const attribute of Array.from(element.attributes)) {
      const name = attribute.name.toLowerCase()
      if (!allowedAttributes.includes(name)) return true
      if (name === 'dir' && !allowedDirections.has(attribute.value.toLowerCase())) return true
      if (name === 'data-awv-dir' && !allowedDirections.has(attribute.value.toLowerCase())) return true
      if (name === 'data-awv-align' && !allowedAlignments.has(attribute.value.toLowerCase())) return true
      if ((name === 'colspan' || name === 'rowspan') && !isValidSpan(attribute.value)) return true
      if (name === 'start' && !isValidSpan(attribute.value)) return true
      if (name === 'href' && !isSafeHyperlink(attribute.value)) return true
      if (name === 'src' && (tag !== 'img' || !imageMimeTypeFromDataUrl(attribute.value))) return true
      if ((name === 'width' || name === 'height') && !isValidDimension(attribute.value)) return true
      if (name === 'data-awv-note-placeholder' && !['footnote', 'endnote'].includes(attribute.value)) return true
      if (name === 'data-awv-note-id' && !validNoteId.test(attribute.value)) return true
      if (name === 'data-awv-missing-image' && (tag !== 'img' || attribute.value !== 'true')) return true
      if ((name === 'data-awv-equation-id' || name === 'data-awv-display') && tag !== 'a') return true
      if ((name === 'data-awv-note-placeholder' || name === 'data-awv-note-id') && tag !== 'a') return true
    }

    if ((element.hasAttribute('colspan') || element.hasAttribute('rowspan')) && tag !== 'td' && tag !== 'th') return true
    if (element.hasAttribute('start') && tag !== 'ol') return true
    if ((element.hasAttribute('href') || element.hasAttribute('target') || element.hasAttribute('rel')) && tag !== 'a') return true
    if ((element.hasAttribute('src') || element.hasAttribute('alt') || element.hasAttribute('width') || element.hasAttribute('height')) && tag !== 'img') return true
    if (element.hasAttribute('data-awv-equation-id') || element.hasAttribute('data-awv-display')) {
      if (tag !== 'a'
        || !validEquationId.test(element.getAttribute('data-awv-equation-id') ?? '')
        || !['inline', 'block'].includes(element.getAttribute('data-awv-display') ?? '')) return true
    }
    if (element.hasAttribute('data-awv-note-placeholder') || element.hasAttribute('data-awv-note-id')) {
      if (tag !== 'a'
        || !['footnote', 'endnote'].includes(element.getAttribute('data-awv-note-placeholder') ?? '')
        || !validNoteId.test(element.getAttribute('data-awv-note-id') ?? '')) return true
    }
    const isMissingImageMarker = tag === 'img' && element.getAttribute('data-awv-missing-image') === 'true'
    if (tag === 'img' && !element.hasAttribute('src') && !isMissingImageMarker) return true
    if (isMissingImageMarker && element.hasAttribute('src')) return true
    if (tag === 'span' && !element.hasAttribute('lang') && !element.hasAttribute('dir')) return true
    if (element.hasAttribute('name') && tag !== 'a') return true
    if (tag === 'a') {
      const isEquationMarker = element.hasAttribute('data-awv-equation-id') || element.hasAttribute('data-awv-display')
      const isNoteMarker = element.hasAttribute('data-awv-note-placeholder') || element.hasAttribute('data-awv-note-id')
      const isBookmark = !element.hasAttribute('href') && (element.hasAttribute('id') || element.hasAttribute('name'))
      if (!element.hasAttribute('href') && !isEquationMarker && !isNoteMarker && !isBookmark) return true
    }
  }

  return false
}

function tableStructureChanged(sourceHtml: string, sanitizedHtml: string): boolean {
  const source = new DOMParser().parseFromString(sourceHtml, 'text/html')
  const sanitized = new DOMParser().parseFromString(sanitizedHtml, 'text/html')
  const sourceTables = Array.from(source.body.querySelectorAll('table'))
  const sanitizedTables = Array.from(sanitized.body.querySelectorAll('table'))

  if (sourceTables.length !== sanitizedTables.length) return true

  function directChildren(parent: Element, tagNames: ReadonlySet<string>): Element[] {
    return Array.from(parent.children).filter((child) => tagNames.has(child.tagName.toLowerCase()))
  }

  function rows(table: Element): Element[] {
    const result: Element[] = []
    for (const child of Array.from(table.children)) {
      const tag = child.tagName.toLowerCase()
      if (tag === 'tr') result.push(child)
      else if (tag === 'thead' || tag === 'tbody' || tag === 'tfoot') {
        result.push(...directChildren(child, new Set(['tr'])))
      }
    }
    return result
  }

  function tableSignature(table: Element): unknown {
    return rows(table).map((row) => directChildren(row, new Set(['td', 'th'])).map((cell) => ({
      tag: cell.tagName.toLowerCase(),
      colspan: cell.getAttribute('colspan'),
      rowspan: cell.getAttribute('rowspan'),
      text: Array.from(cell.childNodes).filter((node) => node.nodeType === 3).map((node) => node.textContent).join(''),
      children: Array.from(cell.children).map((child) => child.tagName.toLowerCase() === 'table'
        ? { table: tableSignature(child) }
        : { tag: child.tagName.toLowerCase(), text: child.textContent }),
    })))
  }

  return sourceTables.some((table, index) => {
    const safeTable = sanitizedTables[index]
    return !safeTable || JSON.stringify(tableSignature(table)) !== JSON.stringify(tableSignature(safeTable))
  })
}

export function sanitizeDocxHtmlWithWarnings(html: string): SanitizedDocxHtml {
  const sourceParsed = new DOMParser().parseFromString(html, 'text/html')
  let hasContentWarnings = markupHasUnsupportedContent(sourceParsed)
  const purifiedHtml = DOMPurify.sanitize(html, {
    ALLOWED_TAGS: allowedTags,
    ALLOWED_ATTR: allowedAttributes,
    ALLOW_DATA_ATTR: false,
    ALLOW_ARIA_ATTR: false,
    KEEP_CONTENT: true,
  })
  const parsed = new DOMParser().parseFromString(purifiedHtml, 'text/html')
  const body = parsed.body
  if (!body) {
    return { html: '', hasTableWarnings: true }
  }

  for (const element of Array.from(body.querySelectorAll('[dir]'))) {
    const value = element.getAttribute('dir') ?? ''
    if (!allowedDirections.has(value.toLowerCase())) {
      element.removeAttribute('dir')
      hasContentWarnings = true
    }
  }
  for (const element of Array.from(body.querySelectorAll('[data-awv-dir]'))) {
    const value = element.getAttribute('data-awv-dir') ?? ''
    if (!allowedDirections.has(value.toLowerCase())) {
      element.removeAttribute('data-awv-dir')
      hasContentWarnings = true
    }
  }
  for (const element of Array.from(body.querySelectorAll('[data-awv-align]'))) {
    const value = element.getAttribute('data-awv-align') ?? ''
    if (!allowedAlignments.has(value.toLowerCase())) {
      element.removeAttribute('data-awv-align')
      hasContentWarnings = true
    }
  }
  for (const element of Array.from(body.querySelectorAll('[colspan], [rowspan]'))) {
    const tag = element.tagName.toLowerCase()
    for (const attribute of ['colspan', 'rowspan']) {
      const value = element.getAttribute(attribute)
      if (value !== null && (tag !== 'td' && tag !== 'th' || !isValidSpan(value))) {
        element.removeAttribute(attribute)
        hasContentWarnings = true
      }
    }
  }
  for (const element of Array.from(body.querySelectorAll('[start]'))) {
    const value = element.getAttribute('start') ?? ''
    if (element.tagName.toLowerCase() !== 'ol' || !isValidSpan(value)) {
      element.removeAttribute('start')
      hasContentWarnings = true
    }
  }

  const seenBookmarkIds = new Set<string>()
  for (const element of Array.from(body.querySelectorAll('[id], [name]'))) {
    const id = element.getAttribute('id') ?? element.getAttribute('name')
    if (!id || !validBookmarkId.test(id) || seenBookmarkIds.has(id)) {
      element.removeAttribute('id')
      element.removeAttribute('name')
      hasContentWarnings = true
      continue
    }
    // Mammoth may represent a target with <a name="...">; normalize it to id.
    element.setAttribute('id', id)
    element.removeAttribute('name')
    seenBookmarkIds.add(id)
  }

  for (const equationMarker of Array.from(body.querySelectorAll('[data-awv-equation-id], [data-awv-display]'))) {
    const equationId = equationMarker.getAttribute('data-awv-equation-id')
    const display = equationMarker.getAttribute('data-awv-display')
    if (equationMarker.tagName.toLowerCase() !== 'a' || !validEquationId.test(equationId ?? '') || !['inline', 'block'].includes(display ?? '')) {
      equationMarker.removeAttribute('data-awv-equation-id')
      equationMarker.removeAttribute('data-awv-display')
      hasContentWarnings = true
    }
  }
  for (const noteMarker of Array.from(body.querySelectorAll('[data-awv-note-placeholder], [data-awv-note-id]'))) {
    const noteType = noteMarker.getAttribute('data-awv-note-placeholder')
    const noteId = noteMarker.getAttribute('data-awv-note-id')
    if (noteMarker.tagName.toLowerCase() !== 'a' || !['footnote', 'endnote'].includes(noteType ?? '') || !validNoteId.test(noteId ?? '')) {
      noteMarker.removeAttribute('data-awv-note-placeholder')
      noteMarker.removeAttribute('data-awv-note-id')
      hasContentWarnings = true
    }
  }

  for (const image of Array.from(body.querySelectorAll('img'))) {
    const isMissingImageMarker = image.getAttribute('data-awv-missing-image') === 'true'
    if (isMissingImageMarker) {
      if (image.hasAttribute('src')) {
        image.removeAttribute('src')
        hasContentWarnings = true
      }
    } else {
      const src = image.getAttribute('src')
      if (!src || !imageMimeTypeFromDataUrl(src)) {
        image.remove()
        hasContentWarnings = true
      }
    }
    for (const dimension of ['width', 'height']) {
      const value = image.getAttribute(dimension)
      if (value !== null && !isValidDimension(value)) {
        image.removeAttribute(dimension)
        hasContentWarnings = true
      }
    }
  }

  for (const anchor of Array.from(body.querySelectorAll('a'))) {
    const isEquationMarker = anchor.hasAttribute('data-awv-equation-id') && anchor.hasAttribute('data-awv-display')
    const isNoteMarker = anchor.hasAttribute('data-awv-note-placeholder') && anchor.hasAttribute('data-awv-note-id')
    if ((isEquationMarker || isNoteMarker) && !anchor.hasAttribute('href')) continue
    const href = anchor.getAttribute('href')
    if (!href) {
      if (anchor.hasAttribute('id')) continue
      anchor.replaceWith(...Array.from(anchor.childNodes))
      hasContentWarnings = true
      continue
    }
    if (!isSafeHyperlink(href)) {
      anchor.replaceWith(...Array.from(anchor.childNodes))
      hasContentWarnings = true
    } else {
      anchor.setAttribute('target', '_blank')
      anchor.setAttribute('rel', 'noopener noreferrer')
    }
  }
  const sanitizedHtml = body.innerHTML

  return {
    html: sanitizedHtml,
    hasTableWarnings: hasContentWarnings || tableStructureChanged(html, sanitizedHtml),
  }
}

export function sanitizeDocxHtml(html: string): string {
  return sanitizeDocxHtmlWithWarnings(html).html
}

export function hasUsableDocumentContent(html: string): boolean {
  const parsedDocument = new DOMParser().parseFromString(html, 'text/html')
  return (parsedDocument.body.textContent ?? '').trim().length > 0
}
