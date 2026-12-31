import { mergeAttributes, Node } from '@tiptap/core'
import { parseAlignmentValue, parseDirectionValue } from './directionExtensions'

const validNoteId = /^-?\d{1,9}$/
const validAnchorId = /^[A-Za-z0-9_][A-Za-z0-9_.:-]{0,127}$/

type NoteType = 'footnote' | 'endnote'

function parseNoteType(value: string | null): NoteType {
  return value === 'endnote' ? 'endnote' : 'footnote'
}

function parseNoteId(value: string | null): string {
  return value && validNoteId.test(value) ? value : ''
}

function parseNoteNumber(value: string | null): number | null {
  if (!value || !/^\d{1,4}$/.test(value)) return null
  const number = Number(value)
  return number >= 1 ? number : null
}

function parseAnchor(value: string | null): string | null {
  return value && validAnchorId.test(value) ? value : null
}

function noteLabel(type: NoteType, number: number): string {
  return `${type === 'footnote' ? 'Footnote' : 'Endnote'} ${number}`
}

function noteTargetAnchor(type: NoteType, noteId: string): string {
  return `awv-${type}-note-${noteId}`
}

export const ReadOnlyNoteReference = Node.create({
  name: 'noteReference',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: false,

  addAttributes() {
    return {
      noteType: {
        default: 'footnote',
        parseHTML: (element: HTMLElement) => parseNoteType(element.getAttribute('data-awv-note-reference')),
        renderHTML: () => ({}),
      },
      noteId: {
        default: '',
        parseHTML: (element: HTMLElement) => parseNoteId(element.getAttribute('data-awv-note-id')),
        renderHTML: () => ({}),
      },
      noteNumber: {
        default: null,
        parseHTML: (element: HTMLElement) => parseNoteNumber(element.getAttribute('data-awv-note-number')),
        renderHTML: () => ({}),
      },
      missing: {
        default: false,
        parseHTML: (element: HTMLElement) => element.getAttribute('data-awv-note-missing') === 'true',
        renderHTML: () => ({}),
      },
      refAnchor: {
        default: null,
        parseHTML: (element: HTMLElement) => parseAnchor(element.getAttribute('data-awv-note-anchor')),
        renderHTML: () => ({}),
      },
      targetAnchor: {
        default: null,
        parseHTML: (element: HTMLElement) => parseAnchor(element.getAttribute('data-awv-note-target')),
        renderHTML: () => ({}),
      },
    }
  },

  parseHTML() {
    return [{ tag: 'sup[data-awv-note-reference]', priority: 60 }]
  },

  renderHTML({ node, HTMLAttributes }) {
    const type = parseNoteType(String(node.attrs['noteType'] ?? 'footnote'))
    const noteId = parseNoteId(String(node.attrs['noteId'] ?? ''))
    const missing = Boolean(node.attrs['missing']) || !noteId
    if (missing) {
      return ['sup', mergeAttributes(HTMLAttributes, {
        class: 'document-note-reference document-note-reference--missing',
        'data-awv-note-reference': type,
        'data-awv-note-id': noteId,
        'data-awv-note-missing': 'true',
      }), ['span', { class: 'document-note-reference__missing', title: `Missing ${type}` }, '[?]']]
    }

    const number = parseNoteNumber(String(node.attrs['noteNumber'] ?? ''))
    if (!number) {
      return ['sup', mergeAttributes(HTMLAttributes, {
        class: 'document-note-reference document-note-reference--missing',
        'data-awv-note-reference': type,
        'data-awv-note-id': noteId,
        'data-awv-note-missing': 'true',
      }), ['span', { class: 'document-note-reference__missing', title: `Missing ${type}` }, '[?]']]
    }

    const refAnchor = parseAnchor(String(node.attrs['refAnchor'] ?? ''))
      ?? `awv-${type}-ref-${noteId}-1`
    const targetAnchor = parseAnchor(String(node.attrs['targetAnchor'] ?? ''))
      ?? noteTargetAnchor(type, noteId)
    const label = noteLabel(type, number)

    return ['sup', mergeAttributes(HTMLAttributes, {
      class: 'document-note-reference',
      'data-awv-note-reference': type,
      'data-awv-note-id': noteId,
      'data-awv-note-number': String(number),
      'data-awv-note-anchor': refAnchor,
      'data-awv-note-target': targetAnchor,
    }), ['a', {
      class: 'document-note-reference__link',
      id: refAnchor,
      href: `#${targetAnchor}`,
      'aria-label': label,
    }, String(number)]]
  },
})

export const ReadOnlyDocumentNotes = Node.create({
  name: 'documentNotes',
  group: 'block',
  content: 'documentNote+',
  isolating: true,
  selectable: false,

  addAttributes() {
    return {
      noteType: {
        default: 'footnote',
        parseHTML: (element: HTMLElement) => parseNoteType(element.getAttribute('data-awv-notes')),
        renderHTML: () => ({}),
      },
      direction: {
        default: null,
        parseHTML: (element: HTMLElement) => parseDirectionValue(element.getAttribute('dir')),
        renderHTML: () => ({}),
      },
      alignment: {
        default: null,
        parseHTML: (element: HTMLElement) => parseAlignmentValue(element.getAttribute('data-awv-align')),
        renderHTML: () => ({}),
      },
    }
  },

  parseHTML() {
    return [{ tag: 'section[data-awv-notes]', contentElement: '.document-notes__list' }]
  },

  renderHTML({ node, HTMLAttributes }) {
    const type = parseNoteType(String(node.attrs['noteType'] ?? 'footnote'))
    const plural = type === 'footnote' ? 'Footnotes' : 'Endnotes'
    const direction = typeof node.attrs['direction'] === 'string'
      ? parseDirectionValue(node.attrs['direction'])
      : null
    const alignment = typeof node.attrs['alignment'] === 'string'
      ? parseAlignmentValue(node.attrs['alignment'])
      : null
    return ['section', mergeAttributes(HTMLAttributes, {
      class: `document-notes document-notes--${type === 'footnote' ? 'footnotes' : 'endnotes'}`,
      'data-awv-notes': type,
      dir: direction ?? 'auto',
      ...(alignment ? { 'data-awv-align': alignment } : {}),
      'aria-label': plural,
    }), ['ol', { class: 'document-notes__list' }, 0]]
  },
})

export const ReadOnlyDocumentNote = Node.create({
  name: 'documentNote',
  content: 'block+',
  isolating: true,
  selectable: false,

  addAttributes() {
    return {
      noteType: {
        default: 'footnote',
        parseHTML: (element: HTMLElement) => parseNoteType(element.getAttribute('data-awv-note-type')),
        renderHTML: () => ({}),
      },
      noteId: {
        default: '',
        parseHTML: (element: HTMLElement) => parseNoteId(element.getAttribute('data-awv-note-id')),
        renderHTML: () => ({}),
      },
      noteNumber: {
        default: null,
        parseHTML: (element: HTMLElement) => parseNoteNumber(element.getAttribute('data-awv-note-number')),
        renderHTML: () => ({}),
      },
      backlink: {
        default: null,
        parseHTML: (element: HTMLElement) => parseAnchor(element.getAttribute('data-awv-note-ref')),
        renderHTML: () => ({}),
      },
      direction: {
        default: null,
        parseHTML: (element: HTMLElement) => parseDirectionValue(element.getAttribute('dir')),
        renderHTML: () => ({}),
      },
      alignment: {
        default: null,
        parseHTML: (element: HTMLElement) => parseAlignmentValue(element.getAttribute('data-awv-align')),
        renderHTML: () => ({}),
      },
    }
  },

  parseHTML() {
    return [{
      tag: 'li[data-awv-note]',
      priority: 60,
      contentElement: '.document-note__content',
    }]
  },

  renderHTML({ node, HTMLAttributes }) {
    const type = parseNoteType(String(node.attrs['noteType'] ?? 'footnote'))
    const noteId = parseNoteId(String(node.attrs['noteId'] ?? ''))
    const number = parseNoteNumber(String(node.attrs['noteNumber'] ?? '')) ?? 1
    const backlink = parseAnchor(String(node.attrs['backlink'] ?? ''))
    const label = noteLabel(type, number)
    const target = noteTargetAnchor(type, noteId)
    const labelContent = backlink
      ? ['a', {
          class: 'document-note__backlink',
          href: `#${backlink}`,
          'aria-label': `Back to ${label}`,
        }, `${label} ↑`]
      : ['span', { class: 'document-note__label-text' }, label]

    const direction = typeof node.attrs['direction'] === 'string'
      ? parseDirectionValue(node.attrs['direction'])
      : null
    const alignment = typeof node.attrs['alignment'] === 'string'
      ? parseAlignmentValue(node.attrs['alignment'])
      : null
    return ['li', mergeAttributes(HTMLAttributes, {
      class: 'document-note',
      id: target,
      'data-awv-note': type,
      'data-awv-note-type': type,
      'data-awv-note-id': noteId,
      'data-awv-note-number': String(number),
      ...(backlink ? { 'data-awv-note-ref': backlink } : {}),
      dir: direction ?? 'auto',
      ...(alignment ? { 'data-awv-align': alignment } : {}),
    }), [
      'div', { class: 'document-note__label', dir: 'ltr' }, labelContent,
    ], [
      'div', { class: 'document-note__content', 'data-awv-note-content': 'true' }, 0,
    ]]
  },
})
