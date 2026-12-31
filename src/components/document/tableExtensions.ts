import { Mark, mergeAttributes, Node } from '@tiptap/core'
import { imageMimeTypeFromDataUrl } from '../../utils/documentSecurity'
import { parseAlignmentValue, parseDirectionValue } from './directionExtensions'

function parseSpan(value: string | null): number {
  const span = Number(value)
  return Number.isInteger(span) && span >= 1 && span <= 1000 ? span : 1
}

export const ReadOnlyTable = Node.create({
  name: 'table',
  group: 'block',
  content: 'tableRow+',
  isolating: true,

  addAttributes() {
    return {
      direction: {
        default: null,
        parseHTML: (element: HTMLElement) => parseDirectionValue(element.getAttribute('dir')),
        renderHTML: (attributes: Record<string, unknown>) => {
          const value = typeof attributes['direction'] === 'string'
            ? parseDirectionValue(attributes['direction'])
            : null
          return value ? { dir: value } : {}
        },
      },
      alignment: {
        default: null,
        parseHTML: (element: HTMLElement) => parseAlignmentValue(element.getAttribute('data-awv-align')),
        renderHTML: (attributes: Record<string, unknown>) => {
          const value = typeof attributes['alignment'] === 'string'
            ? parseAlignmentValue(attributes['alignment'])
            : null
          return value ? { 'data-awv-align': value } : {}
        },
      },
      language: {
        default: null,
        parseHTML: (element: HTMLElement) => element.getAttribute('lang'),
        renderHTML: (attributes: Record<string, unknown>) =>
          typeof attributes['language'] === 'string' ? { lang: attributes['language'] } : {},
      },
    }
  },

  parseHTML() {
    return [{ tag: 'table', contentElement: 'tbody' }]
  },

  renderHTML({ HTMLAttributes }) {
    return ['table', mergeAttributes(HTMLAttributes, { class: 'document-table' }), ['tbody', 0]]
  },
})

export const ReadOnlyTableRow = Node.create({
  name: 'tableRow',
  content: 'tableCell+',
  parseHTML() {
    return [{ tag: 'tr' }]
  },
  renderHTML() {
    return ['tr', 0]
  },
})

export const ReadOnlyTableCell = Node.create({
  name: 'tableCell',
  content: 'block+',
  isolating: true,

  addAttributes() {
    return {
      columnSpan: {
        default: 1,
        parseHTML: (element: HTMLElement) => parseSpan(element.getAttribute('colspan')),
        renderHTML: (attributes: Record<string, unknown>) => {
          const span = Number(attributes['columnSpan'])
          return span > 1 && span <= 1000 ? { colspan: span } : {}
        },
      },
      rowSpan: {
        default: 1,
        parseHTML: (element: HTMLElement) => parseSpan(element.getAttribute('rowspan')),
        renderHTML: (attributes: Record<string, unknown>) => {
          const span = Number(attributes['rowSpan'])
          return span > 1 && span <= 1000 ? { rowspan: span } : {}
        },
      },
      header: {
        default: false,
        parseHTML: (element: HTMLElement) => element.tagName.toLowerCase() === 'th',
        renderHTML: () => ({}),
      },
      direction: {
        default: null,
        parseHTML: (element: HTMLElement) => parseDirectionValue(element.getAttribute('dir')),
        renderHTML: (attributes: Record<string, unknown>) => {
          const value = typeof attributes['direction'] === 'string'
            ? parseDirectionValue(attributes['direction'])
            : null
          return value ? { dir: value } : {}
        },
      },
      alignment: {
        default: null,
        parseHTML: (element: HTMLElement) => parseAlignmentValue(element.getAttribute('data-awv-align')),
        renderHTML: (attributes: Record<string, unknown>) => {
          const value = typeof attributes['alignment'] === 'string'
            ? parseAlignmentValue(attributes['alignment'])
            : null
          return value ? { 'data-awv-align': value } : {}
        },
      },
      language: {
        default: null,
        parseHTML: (element: HTMLElement) => element.getAttribute('lang'),
        renderHTML: (attributes: Record<string, unknown>) =>
          typeof attributes['language'] === 'string' ? { lang: attributes['language'] } : {},
      },
    }
  },

  parseHTML() {
    return [{ tag: 'td' }, { tag: 'th' }]
  },

  renderHTML({ node, HTMLAttributes }) {
    return [node.attrs['header'] ? 'th' : 'td', mergeAttributes(HTMLAttributes), 0]
  },
})

export const InlineTextMetadata = Mark.create({
  name: 'inlineTextMetadata',

  addAttributes() {
    return {
      lang: { default: null },
      dir: {
        default: null,
        parseHTML: (element: HTMLElement) => parseDirectionValue(element.getAttribute('dir')),
      },
    }
  },

  parseHTML() {
    return [{ tag: 'span[lang]' }, { tag: 'span[dir]' }]
  },
  renderHTML({ HTMLAttributes }) {
    return ['span', mergeAttributes(HTMLAttributes), 0]
  },
})

export const ReadOnlyUnderline = Mark.create({
  name: 'underline',
  parseHTML() {
    return [{ tag: 'u' }]
  },
  renderHTML({ HTMLAttributes }) {
    return ['u', mergeAttributes(HTMLAttributes), 0]
  },
})

export const ReadOnlyStrikethrough = Mark.create({
  name: 'strikethrough',
  parseHTML() {
    return [{ tag: 's' }]
  },
  renderHTML({ HTMLAttributes }) {
    return ['s', mergeAttributes(HTMLAttributes), 0]
  },
})

export const ReadOnlySuperscript = Mark.create({
  name: 'superscript',
  parseHTML() {
    return [{
      tag: 'sup',
      getAttrs: (element: HTMLElement) => element.hasAttribute('data-awv-note-reference') ? false : null,
    }]
  },
  renderHTML({ HTMLAttributes }) {
    return ['sup', mergeAttributes(HTMLAttributes), 0]
  },
})

export const ReadOnlySubscript = Mark.create({
  name: 'subscript',
  parseHTML() {
    return [{ tag: 'sub' }]
  },
  renderHTML({ HTMLAttributes }) {
    return ['sub', mergeAttributes(HTMLAttributes), 0]
  },
})

function parseDimension(value: string | null): number | null {
  if (!value || !/^\d{1,5}$/.test(value)) return null
  const dimension = Number(value)
  return Number.isInteger(dimension) && dimension >= 1 ? dimension : null
}

export const ReadOnlyImage = Node.create({
  name: 'inlineImage',
  inline: true,
  group: 'inline',
  atom: true,

  addAttributes() {
    return {
      src: {
        default: null,
        parseHTML: (element: HTMLElement) => {
          const src = element.getAttribute('src')
          return src && imageMimeTypeFromDataUrl(src) ? src : null
        },
      },
      alt: { default: null },
      width: {
        default: null,
        parseHTML: (element: HTMLElement) => parseDimension(element.getAttribute('width')),
        renderHTML: (attributes: Record<string, unknown>) =>
          typeof attributes['width'] === 'number' ? { width: attributes['width'] } : {},
      },
      height: {
        default: null,
        parseHTML: (element: HTMLElement) => parseDimension(element.getAttribute('height')),
        renderHTML: (attributes: Record<string, unknown>) =>
          typeof attributes['height'] === 'number' ? { height: attributes['height'] } : {},
      },
    }
  },

  parseHTML() {
    return [{ tag: 'img' }]
  },

  renderHTML({ HTMLAttributes }) {
    const src = typeof HTMLAttributes['src'] === 'string' ? HTMLAttributes['src'] : ''
    if (!imageMimeTypeFromDataUrl(src)) return ['span', {}, '']
    return ['img', mergeAttributes(HTMLAttributes, { class: 'document-image' })]
  },
})
