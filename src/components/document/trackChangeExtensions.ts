import { Mark, mergeAttributes } from '@tiptap/core'

type TrackChangeKind = 'insertion' | 'deletion' | 'moveFrom' | 'moveTo'

const trackChangeKinds = new Set<TrackChangeKind>(['insertion', 'deletion', 'moveFrom', 'moveTo'])

function parseChangeType(value: string | null): TrackChangeKind | null {
  return value && trackChangeKinds.has(value as TrackChangeKind) ? value as TrackChangeKind : null
}

function parseOptionalText(value: string | null): string | null {
  return value && value.length > 0 ? value : null
}

export const ReadOnlyTrackChange = Mark.create({
  name: 'trackChange',
  inclusive: false,
  excludes: '',

  addAttributes() {
    return {
      changeType: {
        default: null,
        parseHTML: (element: HTMLElement) => parseChangeType(element.getAttribute('data-awv-track-change')),
        renderHTML: (attributes: Record<string, unknown>) => {
          const type = parseChangeType(typeof attributes['changeType'] === 'string' ? attributes['changeType'] : null)
          return type ? { 'data-awv-track-change': type } : {}
        },
      },
      changeId: {
        default: null,
        parseHTML: (element: HTMLElement) => parseOptionalText(element.getAttribute('data-awv-track-change-id')),
        renderHTML: (attributes: Record<string, unknown>) =>
          typeof attributes['changeId'] === 'string' && attributes['changeId'].length > 0
            ? { 'data-awv-track-change-id': attributes['changeId'] }
            : {},
      },
      author: {
        default: null,
        parseHTML: (element: HTMLElement) => parseOptionalText(element.getAttribute('data-awv-track-author')),
        renderHTML: (attributes: Record<string, unknown>) =>
          typeof attributes['author'] === 'string' && attributes['author'].length > 0
            ? { 'data-awv-track-author': attributes['author'] }
            : {},
      },
      date: {
        default: null,
        parseHTML: (element: HTMLElement) => parseOptionalText(element.getAttribute('data-awv-track-date')),
        renderHTML: (attributes: Record<string, unknown>) =>
          typeof attributes['date'] === 'string' && attributes['date'].length > 0
            ? { 'data-awv-track-date': attributes['date'] }
            : {},
      },
      tooltip: {
        default: null,
        parseHTML: (element: HTMLElement) => parseOptionalText(element.getAttribute('data-awv-track-tooltip'))
          ?? parseOptionalText(element.getAttribute('title')),
        renderHTML: (attributes: Record<string, unknown>) =>
          typeof attributes['tooltip'] === 'string' && attributes['tooltip'].length > 0
            ? { 'data-awv-track-tooltip': attributes['tooltip'], title: attributes['tooltip'] }
            : {},
      },
    }
  },

  parseHTML() {
    return [{ tag: 'span[data-awv-track-change]', priority: 60 }]
  },

  renderHTML({ HTMLAttributes }) {
    const type = parseChangeType(
      typeof HTMLAttributes['data-awv-track-change'] === 'string'
        ? HTMLAttributes['data-awv-track-change']
        : null,
    )
    if (!type) return ['span', mergeAttributes(HTMLAttributes), 0]
    return ['span', mergeAttributes(HTMLAttributes, {
      class: `document-revision document-revision--${type}`,
      tabindex: '0',
      role: 'note',
    }), 0]
  },
})
