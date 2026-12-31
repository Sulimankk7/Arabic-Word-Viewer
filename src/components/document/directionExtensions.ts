import { Extension } from '@tiptap/core'
import type { TextAlignment } from '../../types/canonicalDocument'
import { detectElementTextDirection } from '../../utils/textDirection'

export type HtmlDirection = 'rtl' | 'ltr' | 'auto'

const directionValues = new Set<HtmlDirection>(['rtl', 'ltr', 'auto'])
const alignmentValues = new Set<TextAlignment>(['left', 'right', 'center', 'justify', 'start', 'end'])

export function parseDirectionValue(value: string | null): HtmlDirection | null {
  if (!value) return null
  const normalized = value.toLowerCase() as HtmlDirection
  return directionValues.has(normalized) ? normalized : null
}

export function parseAlignmentValue(value: string | null): TextAlignment | null {
  if (!value) return null
  const normalized = value.toLowerCase() as TextAlignment
  return alignmentValues.has(normalized) ? normalized : null
}

function directionAlignmentAttributes(autoDetect: boolean) {
  return {
    direction: {
      default: null,
      parseHTML: (element: HTMLElement) => {
        const explicit = parseDirectionValue(element.getAttribute('dir'))
        if (explicit) return explicit
        if (!autoDetect) return null
        const inherited = parseDirectionValue(element.parentElement?.closest('[dir]')?.getAttribute('dir') ?? null)
        if (inherited === 'rtl' || inherited === 'ltr') return inherited
        return detectElementTextDirection(element) ?? null
      },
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
  }
}

export function createDirectionAlignmentExtensions(): Extension[] {
  const textBlocks = Extension.create({
    name: 'textBlockDirectionAlignment',
    addGlobalAttributes() {
      return [{
        types: ['paragraph', 'heading', 'blockquote', 'listItem'],
        attributes: directionAlignmentAttributes(true),
      }]
    },
  })

  const containers = Extension.create({
    name: 'containerDirectionAlignment',
    addGlobalAttributes() {
      return [{
        types: ['bulletList', 'orderedList'],
        attributes: directionAlignmentAttributes(false),
      }]
    },
  })

  return [textBlocks, containers]
}
