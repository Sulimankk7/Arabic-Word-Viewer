import assert from 'node:assert/strict'
import fs from 'node:fs'
import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import JSZip from 'jszip'
import katex from 'katex'
import mammoth from 'mammoth'
import { extractDocxEquations, replaceDocxEquationMarkers } from '../src/utils/docxEquationExtraction.ts'
import { convertOmmlElement } from '../src/utils/ommlConverter.ts'

globalThis.DOMParser = DOMParser
globalThis.XMLSerializer = XMLSerializer

const mathNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

function latexOf(result) {
  return result.equation.format === 'latex' ? result.equation.source : result.equation.fallbackLatex
}

function renderKatex(latex, displayMode = false) {
  return katex.renderToString(latex, {
    displayMode,
    throwOnError: false,
    trust: false,
    strict: 'ignore',
    maxExpand: 500,
    maxSize: 20,
    output: 'htmlAndMathml',
  })
}

function assertRendersWithoutError(latex, displayMode, message) {
  const rendered = renderKatex(latex, displayMode)
  assert.ok(!rendered.includes('cc0000') && !rendered.includes('katex-error'), `${message}: ${latex}`)
  return rendered
}

function assertMathMl(rendered, tag, message) {
  assert.ok(rendered.includes(`<${tag}`), `${message}: missing <${tag}>`)
}

const fixture = fs.readFileSync(new URL('../tests/fixtures/phase4-omml.xml', import.meta.url), 'utf8')
const zip = new JSZip()
zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
zip.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
zip.file('word/document.xml', fixture)

const sourceDocx = await zip.generateAsync({ type: 'arraybuffer' })
const extracted = await extractDocxEquations(sourceDocx)
const supportedEquations = Object.entries(extracted.equations).filter(([id]) => id !== 'eq-25')
assert.equal(Object.keys(extracted.equations).length, 25, 'extracts each inline and display equation in source order')
assert.equal(extracted.hasWarnings, true, 'reports the unsupported equation as a fallback warning')
assert.equal(supportedEquations.length, 24)
for (const [id, imported] of supportedEquations) {
  assert.equal(imported.equation.format, 'latex', `${id} converts to LaTeX without a lossy fallback`)
}
assert.deepEqual(
  Object.values(extracted.equations).map((equation) => equation.display),
  [
    'inline', 'block', 'inline', 'inline', 'inline',
    'inline', 'block', 'block', 'inline',
    'block', 'block', 'block', 'block', 'block', 'block', 'block', 'block', 'block', 'block', 'block',
    'inline', 'inline', 'block', 'block', 'inline',
  ],
)

// Phase 4.1 fixture coverage preserved.
assert.equal(extracted.equations['eq-1'].equation.source, '\\frac{1}{2}')
assert.equal(extracted.equations['eq-2'].equation.source, '{x}_{i}^{2} + \\sqrt[3]{y}')
assert.equal(extracted.equations['eq-3'].equation.source, '\\sum_{i=0}^{n} i\\int f(x)')
assert.ok(!extracted.equations['eq-3'].equation.source.includes('\\intf'), 'does not emit an invalid combined integral command')
assert.equal(extracted.equations['eq-4'].equation.source, '\\begin{matrix}1 & 2 \\\\ 3 & 4\\end{matrix}')
assert.equal(extracted.equations['eq-5'].equation.source, '\\alpha ')
assert.equal(extracted.equations['eq-6'].equation.source, '\\frac{\\sqrt{x}}{2}')
assert.equal(extracted.equations['eq-7'].equation.source, '\\begin{aligned}a+b=c \\\\ x+y=z\\end{aligned}')
assert.equal(extracted.equations['eq-8'].equation.source, '\\left[\\begin{matrix}a & b \\\\ c & d\\end{matrix}\\right]')
assert.equal(extracted.equations['eq-9'].equation.source, '\\int_{0}^{1} f(x)')

// Phase 4.2: structural mathematical fidelity from OMML elements.
assert.equal(extracted.equations['eq-10'].equation.source, '{x}^{2}', 'm:sSup preserves a simple superscript')
assert.equal(extracted.equations['eq-11'].equation.source, '{x}_{i}', 'm:sSub preserves a simple subscript')
assert.equal(extracted.equations['eq-12'].equation.source, '{\\left(a+b\\right)}^{2}', 'm:sSup preserves a parenthesized base')
assert.equal(extracted.equations['eq-13'].equation.source, '\\frac{{x}^{2} - 1}{x + 1}', 'm:f preserves powers in its numerator')
assert.equal(extracted.equations['eq-14'].equation.source, '\\frac{1}{1+\\frac{x}{y}}', 'nested m:f structures remain nested')
assert.equal(extracted.equations['eq-15'].equation.source, '\\sqrt{{a}^{2} + {b}^{2}}', 'm:rad keeps the complete powered radicand')
assert.equal(extracted.equations['eq-16'].equation.source, '\\sqrt[5]{{x}^{3} + {y}^{3}}', 'm:rad preserves the root index and powered radicand')
assert.equal(extracted.equations['eq-17'].equation.source, '\\left[\\begin{matrix}{x}^{2} & \\frac{1}{2} \\\\ \\sqrt{y} & {a}_{i}\\end{matrix}\\right]', 'matrix rows, columns, and cell expressions are preserved')
assert.equal(extracted.equations['eq-18'].equation.source, '\\int_{0}^{1} {x}^{2}dx', 'an n-ary with omitted m:chr defaults to an integral and preserves its powered operand')
assert.equal(extracted.equations['eq-19'].equation.source, '\\sum_{k=1}^{n} {k}^{2}', 'm:nary preserves its operator, limits, and powered operand')
assert.match(extracted.equations['eq-20'].equation.source, /^\{\\alpha \}\^\{2\} \+ \\beta\s+= \\gamma\s*$/, 'Greek symbols inside a powered expression convert correctly')
assert.equal(extracted.equations['eq-21'].equation.source, '\\frac{{x}^{2} - 1}{x + 1} = \\sqrt{{a}^{2} + {b}^{2}}', 'a complex expression inside an Arabic paragraph keeps all structures')

// Genuine Word equations can encode manual superscript/subscript formatting
// as run-level w:vertAlign instead of m:sSup/m:sSub.
assert.equal(extracted.equations['eq-22'].equation.source, '{x}^{2} - 1', 'run-level superscript formatting is not flattened to x2')
assert.equal(extracted.equations['eq-23'].equation.source, '\\sqrt{{a}^{2} + {b}^{2}}', 'run-level superscripts inside a radical keep their structure')
assert.equal(extracted.equations['eq-24'].equation.source, 'E = {mc}^{2}', 'run-level superscripts after a multi-character base keep their structure')
assert.equal(extracted.equations['eq-25'].equation.format, 'omml', 'unsupported OMML remains in fallback form')
assert.equal(extracted.equations['eq-25'].equation.fallbackLatex, '\\text{α kept}')

for (const [id, imported] of Object.entries(extracted.equations)) {
  assertRendersWithoutError(latexOf(imported), imported.display === 'block', `${id} renders cleanly in KaTeX`)
}

const renderedSup = assertRendersWithoutError(extracted.equations['eq-10'].equation.source, false, 'simple superscript renders')
assertMathMl(renderedSup, 'msup', 'simple superscript')
assertMathMl(assertRendersWithoutError(extracted.equations['eq-11'].equation.source, false, 'simple subscript renders'), 'msub', 'simple subscript')
assertMathMl(assertRendersWithoutError(extracted.equations['eq-2'].equation.source, true, 'combined scripts render'), 'msubsup', 'combined scripts')
assertMathMl(assertRendersWithoutError(extracted.equations['eq-15'].equation.source, true, 'square root with powers renders'), 'msqrt', 'square root with powers')
assertMathMl(assertRendersWithoutError(extracted.equations['eq-16'].equation.source, true, 'indexed root renders'), 'mroot', 'indexed root')
assertMathMl(assertRendersWithoutError(extracted.equations['eq-17'].equation.source, true, 'matrix expression renders'), 'mtable', 'matrix expressions')
const renderedRunSup = assertRendersWithoutError(extracted.equations['eq-22'].equation.source, false, 'run-level superscript renders')
assertMathMl(renderedRunSup, 'msup', 'run-level superscript')
assertMathMl(assertRendersWithoutError(extracted.equations['eq-23'].equation.source, true, 'run-level radical renders'), 'msqrt', 'run-level radical')
assertMathMl(assertRendersWithoutError(extracted.equations['eq-24'].equation.source, true, 'run-level physics renders'), 'msup', 'run-level physics')
assert.match(
  assertRendersWithoutError(extracted.equations['eq-7'].equation.source, true, 'multiline equation renders'),
  /class="katex-display"/,
)

const mammothResult = await mammoth.convertToHtml({ buffer: Buffer.from(extracted.arrayBuffer) })
const html = replaceDocxEquationMarkers(mammothResult.value, extracted.equations)
assert.equal((html.match(/data-awv-equation-id=/g) ?? []).length, 25, 'places each equation placeholder into Mammoth HTML')
assert.ok(html.indexOf('عربي قبل') < html.indexOf('data-awv-equation-id="eq-1"'))
assert.ok(html.indexOf('data-awv-equation-id="eq-1"') < html.indexOf('English after'))
assert.match(html, /<table[\s\S]*data-awv-equation-id="eq-5"[\s\S]*data-awv-equation-id="eq-6"[\s\S]*<\/table>/, 'preserves table-cell equation positions')
assert.ok(html.indexOf('التكامل') < html.indexOf('data-awv-equation-id="eq-9"'))
assert.ok(html.indexOf('data-awv-equation-id="eq-9"') < html.indexOf('نهاية'), 'preserves Arabic text after an inline equation')
assert.ok(html.indexOf('المعادلة') < html.indexOf('data-awv-equation-id="eq-21"'))
assert.ok(html.indexOf('data-awv-equation-id="eq-21"') < html.indexOf('صحيحة'), 'preserves a complex inline equation between Arabic words')
assert.ok(html.includes('data-awv-equation-id="eq-22"'), 'run-level superscript equation receives a placeholder')
assert.ok(html.includes('data-awv-equation-id="eq-25"'), 'unsupported equation still receives a visible fallback placeholder')

const rendered = katex.renderToString('\\frac{1}{2} + \\sqrt[3]{x_i^2} + \\sum_{i=0}^{n} i', {
  displayMode: true,
  throwOnError: false,
  trust: false,
  maxExpand: 500,
  maxSize: 20,
  output: 'htmlAndMathml',
})
assert.match(rendered, /class="katex-display"/)
assert.match(rendered, /<math/)

const delimiterXml = new DOMParser().parseFromString(
  `<m:oMath xmlns:m="${mathNamespace}"><m:d><m:dPr><m:begChr m:val=""/><m:endChr m:val=""/><m:sepChr m:val=","/></m:dPr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:d></m:oMath>`,
  'application/xml',
)
const delimiterResult = convertOmmlElement(delimiterXml.documentElement)
assert.equal(delimiterResult.hasWarnings, false)
assert.equal(latexOf(delimiterResult), '\\left.a,b\\right.')
assertRendersWithoutError(latexOf(delimiterResult), false, 'empty delimiters and separator render')

const hiddenLimitsXml = new DOMParser().parseFromString(
  `<m:oMath xmlns:m="${mathNamespace}"><m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide/><m:supHide/></m:naryPr><m:sub><m:r><m:t>i=1</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>x</m:t></m:r></m:e></m:nary></m:oMath>`,
  'application/xml',
)
const hiddenLimits = convertOmmlElement(hiddenLimitsXml.documentElement)
assert.equal(hiddenLimits.hasWarnings, false)
assert.equal(latexOf(hiddenLimits), '\\sum x', 'self-closing subHide/supHide properties hide limits')

const limitXml = new DOMParser().parseFromString(
  `<m:oMath xmlns:m="${mathNamespace}"><m:func><m:fName><m:limLow><m:e><m:r><m:t>lim</m:t></m:r></m:e><m:lim><m:r><m:t>x→0</m:t></m:r></m:lim></m:limLow></m:fName><m:e><m:r><m:t>f(x)</m:t></m:r></m:e></m:func></m:oMath>`,
  'application/xml',
)
const limitResult = convertOmmlElement(limitXml.documentElement)
assert.equal(limitResult.hasWarnings, false)
assert.equal(latexOf(limitResult), '\\lim_{x\\to 0} f(x)')
assertRendersWithoutError(latexOf(limitResult), false, 'limit function renders')

const unsupportedNaryXml = new DOMParser().parseFromString(
  `<m:oMath xmlns:m="${mathNamespace}"><m:nary><m:naryPr><m:chr m:val="⋆"/></m:naryPr><m:sub><m:r><m:t>i=0</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>x_i</m:t></m:r></m:e></m:nary></m:oMath>`,
  'application/xml',
)
const unsupportedNary = convertOmmlElement(unsupportedNaryXml.documentElement)
assert.equal(unsupportedNary.hasWarnings, true, 'unknown n-ary operators warn instead of silently becoming a sum')
assert.equal(unsupportedNary.equation.format, 'omml')
assert.match(unsupportedNary.equation.fallbackLatex, /\\text\{⋆\}/)
assertRendersWithoutError(unsupportedNary.equation.fallbackLatex, false, 'unknown n-ary fallback renders')

const unsupportedXml = new DOMParser().parseFromString(`<m:oMath xmlns:m="${mathNamespace}"><m:unknown><m:r><m:t>α kept</m:t></m:r></m:unknown></m:oMath>`, 'application/xml')
const unsupported = convertOmmlElement(unsupportedXml.documentElement)
assert.equal(unsupported.hasWarnings, true)
assert.equal(unsupported.equation.format, 'omml')
assert.equal(unsupported.equation.fallbackLatex, '\\text{α kept}')
assertRendersWithoutError(unsupported.equation.fallbackLatex, false, 'unsupported content fallback renders')
const nestedUnsupportedXml = new DOMParser().parseFromString(`<m:oMath xmlns:m="${mathNamespace}"><m:f><m:num><m:unknown>partial</m:unknown></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>`, 'application/xml')
assert.equal(convertOmmlElement(nestedUnsupportedXml.documentElement).hasWarnings, true, 'warns when an unsupported construct is nested in a supported structure')

// Strict OOXML uses different namespace URIs but the same OMML element names.
const strictXml = `<m:oMath xmlns:m="http://purl.oclc.org/ooxml/officeDocument/math" xmlns:w="http://purl.oclc.org/ooxml/officeDocument/wordprocessingml/main"><m:r><m:t>x</m:t></m:r><m:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><m:t>2</m:t></m:r></m:oMath>`
const strictResult = convertOmmlElement(new DOMParser().parseFromString(strictXml, 'application/xml').documentElement)
assert.equal(strictResult.hasWarnings, false)
assert.equal(latexOf(strictResult), '{x}^{2}', 'strict OOXML run-level superscripts convert correctly')

const nodeViewSource = fs.readFileSync(new URL('../src/components/document/MathEquationNodeView.vue', import.meta.url), 'utf8')
assert.match(nodeViewSource, /dir="ltr"/, 'equation node views explicitly isolate math in LTR direction')
const viewerSource = fs.readFileSync(new URL('../src/components/document/DocumentViewer.vue', import.meta.url), 'utf8')
assert.match(viewerSource, /direction:\s*ltr;/)
assert.match(viewerSource, /unicode-bidi:\s*isolate;/, 'equation wrappers isolate LTR math from surrounding Arabic RTL text')

console.log('Phase 4.2 equation checks passed: 25 OMML-extracted equations covering structural scripts, run-level vertAlign, fractions, radicals, n-ary limits/operands, delimiters, matrices, Greek symbols, Arabic/table placement, KaTeX structure checks, fallback warnings, strict namespaces, and LTR isolation.')
