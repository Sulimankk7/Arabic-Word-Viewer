import JSZip from 'jszip'
import type { CanonicalEquationSource } from '../types/canonicalDocument'
import { convertOmmlElement } from './ommlConverter'
import {
  findRelatedPartPath,
  localName,
  officeMathNamespaces,
  parseXmlDocument,
  wordNamespaceFor,
} from './docxPackage'

const equationMarkerPrefix = 'AWVEQUATIONPLACEHOLDER'

export interface ExtractedDocxEquation {
  display: 'inline' | 'block'
  equation: CanonicalEquationSource
}

export interface DocxEquationExtraction {
  arrayBuffer: ArrayBuffer
  equations: Record<string, ExtractedDocxEquation>
  hasWarnings: boolean
}

function isOfficeMathElement(element: Element): boolean {
  return officeMathNamespaces.has(element.namespaceURI ?? '')
}

function isInsideMathParagraph(element: Element): boolean {
  let ancestor = element.parentNode?.nodeType === 1 ? element.parentNode as Element : null
  while (ancestor) {
    if (isOfficeMathElement(ancestor) && localName(ancestor) === 'oMathPara') return true
    ancestor = ancestor.parentNode?.nodeType === 1 ? ancestor.parentNode as Element : null
  }
  return false
}

function createMarkerRun(documentNode: XMLDocument, wordNamespace: string, marker: string): Element {
  const run = documentNode.createElementNS(wordNamespace, 'w:r')
  const text = documentNode.createElementNS(wordNamespace, 'w:t')
  text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve')
  text.textContent = marker
  run.appendChild(text)
  return run
}

function extractEquationsFromPart(
  documentNode: XMLDocument,
  equations: Record<string, ExtractedDocxEquation>,
  nextEquationNumber: { value: number },
  hasWarnings: { value: boolean },
): boolean {
  const allMathElements = Array.from(documentNode.getElementsByTagName('*')).filter(isOfficeMathElement)
  const equationsInOrder = allMathElements.filter((element) => {
    const name = localName(element)
    return name === 'oMathPara' || (name === 'oMath' && !isInsideMathParagraph(element))
  })
  if (equationsInOrder.length === 0) return false

  const wordNamespace = wordNamespaceFor(documentNode)
  equationsInOrder.forEach((element) => {
    const id = `eq-${nextEquationNumber.value}`
    nextEquationNumber.value += 1
    const display = localName(element) === 'oMathPara' ? 'block' : 'inline'
    const content = localName(element) === 'oMathPara'
      ? Array.from(element.childNodes).find((candidate): candidate is Element =>
        candidate.nodeType === 1
        && isOfficeMathElement(candidate as Element)
        && localName(candidate as Element) === 'oMath') ?? element
      : element
    const converted = convertOmmlElement(content)
    equations[id] = { display, equation: converted.equation }
    hasWarnings.value ||= converted.hasWarnings

    const marker = `${equationMarkerPrefix}${id.slice(3)}END`
    const run = createMarkerRun(documentNode, wordNamespace, marker)
    element.parentNode?.insertBefore(run, element)
    element.parentNode?.removeChild(element)
  })
  return true
}

export async function extractDocxEquations(arrayBuffer: ArrayBuffer): Promise<DocxEquationExtraction> {
  const equations: Record<string, ExtractedDocxEquation> = {}
  const hasWarnings = { value: false }
  try {
    const zip = await JSZip.loadAsync(arrayBuffer)
    const documentFile = zip.file('word/document.xml')
    if (!documentFile) return { arrayBuffer, equations, hasWarnings: false }

    const documentNode = parseXmlDocument(await documentFile.async('string'))
    const nextEquationNumber = { value: 1 }
    const changedParts: string[] = []
    if (extractEquationsFromPart(documentNode, equations, nextEquationNumber, hasWarnings)) {
      zip.file('word/document.xml', new XMLSerializer().serializeToString(documentNode))
      changedParts.push('word/document.xml')
    }

    // Note bodies can also contain genuine OMML equations. Extract them into
    // the same equation table so notes rendered after Mammoth keep their math.
    for (const [partPath, fallbackPath] of [
      [await findRelatedPartPath(zip, 'word/', 'footnotes', 'word/footnotes.xml'), 'word/footnotes.xml'],
      [await findRelatedPartPath(zip, 'word/', 'endnotes', 'word/endnotes.xml'), 'word/endnotes.xml'],
    ] as const) {
      const noteFile = zip.file(partPath) ?? zip.file(fallbackPath)
      if (!noteFile) continue
      try {
        const noteDocument = parseXmlDocument(await noteFile.async('string'))
        if (extractEquationsFromPart(noteDocument, equations, nextEquationNumber, hasWarnings)) {
          zip.file(partPath, new XMLSerializer().serializeToString(noteDocument))
          changedParts.push(partPath)
        }
      } catch {
        hasWarnings.value = true
      }
    }

    if (changedParts.length === 0) {
      return { arrayBuffer, equations, hasWarnings: hasWarnings.value }
    }

    const rewritten = await zip.generateAsync({ type: 'arraybuffer' })
    return { arrayBuffer: rewritten, equations, hasWarnings: hasWarnings.value }
  } catch {
    // If package extraction fails, keep Mammoth's normal conversion path available.
    return { arrayBuffer, equations: {}, hasWarnings: true }
  }
}

export function replaceDocxEquationMarkers(html: string, equations: Record<string, ExtractedDocxEquation>): string {
  let result = html
  for (const [id, equation] of Object.entries(equations)) {
    const marker = `${equationMarkerPrefix}${id.slice(3)}END`
    result = result.split(marker).join(`<a data-awv-equation-id="${id}" data-awv-display="${equation.display}"></a>`)
  }
  return result
}
