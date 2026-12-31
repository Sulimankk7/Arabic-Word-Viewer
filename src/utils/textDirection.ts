import type { DocumentDirection } from '../types/canonicalDocument'

const strongLetterPattern = /\p{L}/u
const rightToLeftLetterPattern = /[\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Syriac}\p{Script=Thaana}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}\p{Script=Adlam}]/u

/**
 * Resolves a paragraph direction from the first strong Unicode letter.
 * Neutral characters, punctuation, whitespace, marks, and digits are ignored.
 * Returns undefined when the text contains no strong directional letter.
 */
export function detectFirstStrongDirection(text: string): Exclude<DocumentDirection, 'auto'> | undefined {
  for (const character of text) {
    if (!strongLetterPattern.test(character)) continue
    return rightToLeftLetterPattern.test(character) ? 'rtl' : 'ltr'
  }
  return undefined
}

function collectDirectionText(node: Node, root: Element, parts: string[]): void {
  for (const child of Array.from(node.childNodes)) {
    if (child.nodeType === 3) {
      parts.push(child.textContent ?? '')
      continue
    }
    if (child.nodeType !== 1) continue
    const element = child as Element
    const tag = element.tagName.toLowerCase()
    if (element !== root && (tag === 'ul' || tag === 'ol' || tag === 'table')) continue
    collectDirectionText(element, root, parts)
  }
}

/**
 * Extracts the text that belongs to a single block for first-strong detection.
 * Nested lists and nested tables are excluded so a parent list item does not
 * inherit direction from a child item when its own text has no strong letter.
 */
export function detectElementTextDirection(element: Element): Exclude<DocumentDirection, 'auto'> | undefined {
  const parts: string[] = []
  collectDirectionText(element, element, parts)
  return detectFirstStrongDirection(parts.join(''))
}
