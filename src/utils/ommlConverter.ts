import type { CanonicalEquationSource } from '../types/canonicalDocument'

const mathNamespace = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const strictMathNamespace = 'http://purl.oclc.org/ooxml/officeDocument/math'
const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const strictWordNamespace = 'http://purl.oclc.org/ooxml/officeDocument/wordprocessingml/main'
const maximumEquationSourceLength = 10_000

export interface OmmlConversionResult {
  equation: CanonicalEquationSource
  hasWarnings: boolean
}

function childElements(element: Element): Element[] {
  return Array.from(element.childNodes).filter((node): node is Element => node.nodeType === 1)
}

function localName(element: Element): string {
  const pieces = element.tagName.split(':')
  return element.localName || pieces[pieces.length - 1] || element.tagName
}

function child(element: Element, name: string): Element | undefined {
  return childElements(element).find((candidate) => localName(candidate) === name)
}

function children(element: Element, name: string): Element[] {
  return childElements(element).filter((candidate) => localName(candidate) === name)
}

function propertyAttribute(element: Element | undefined, name: string, namespaces: readonly string[], prefix: string): string | undefined {
  if (!element) return undefined
  for (const namespace of namespaces) {
    const present = typeof element.hasAttributeNS === 'function'
      ? element.hasAttributeNS(namespace, name)
      : element.getAttributeNS(namespace, name) !== null
    if (!present) continue
    const value = element.getAttributeNS(namespace, name)
    if (value !== null) return value
  }
  const prefixed = element.getAttribute(`${prefix}:${name}`)
  if (prefixed !== null) return prefixed
  return element.getAttribute(name) ?? undefined
}

function lookupTable(table: Record<string, string>, key: string): string | undefined {
  return Object.prototype.hasOwnProperty.call(table, key) ? table[key] : undefined
}

function attribute(element: Element | undefined, name: string): string | undefined {
  return propertyAttribute(element, name, [mathNamespace, strictMathNamespace], 'm')
}

function wordAttribute(element: Element | undefined, name: string): string | undefined {
  return propertyAttribute(element, name, [wordNamespace, strictWordNamespace], 'w')
}

const symbolNames: Record<string, string> = {
  // Lowercase Greek, including commonly used variants.
  'α': '\\alpha ', 'β': '\\beta ', 'γ': '\\gamma ', 'δ': '\\delta ', 'ε': '\\epsilon ', 'ζ': '\\zeta ',
  'η': '\\eta ', 'θ': '\\theta ', 'ι': '\\iota ', 'κ': '\\kappa ', 'λ': '\\lambda ', 'μ': '\\mu ',
  'ν': '\\nu ', 'ξ': '\\xi ', 'ο': 'o', 'π': '\\pi ', 'ρ': '\\rho ', 'σ': '\\sigma ', 'ς': '\\varsigma ',
  'τ': '\\tau ', 'υ': '\\upsilon ', 'φ': '\\phi ', 'χ': '\\chi ', 'ψ': '\\psi ', 'ω': '\\omega ',
  'ϵ': '\\epsilon ', 'ϑ': '\\vartheta ', 'ϕ': '\\varphi ', 'ϱ': '\\varrho ', 'ϖ': '\\varpi ', 'ϰ': '\\varkappa ',
  // Uppercase Greek.
  'Α': 'A', 'Β': 'B', 'Γ': '\\Gamma ', 'Δ': '\\Delta ', 'Ε': 'E', 'Ζ': 'Z', 'Η': 'H', 'Θ': '\\Theta ',
  'Ι': 'I', 'Κ': 'K', 'Λ': '\\Lambda ', 'Μ': 'M', 'Ν': 'N', 'Ξ': '\\Xi ', 'Ο': 'O', 'Π': '\\Pi ',
  'Ρ': 'P', 'Σ': '\\Sigma ', 'Τ': 'T', 'Υ': '\\Upsilon ', 'Φ': '\\Phi ', 'Χ': 'X', 'Ψ': '\\Psi ', 'Ω': '\\Omega ',
  // Common mathematical operators and relation symbols.
  '∞': '\\infty ', '≤': '\\le ', '≥': '\\ge ', '≠': '\\ne ', '≈': '\\approx ', '≡': '\\equiv ',
  '≅': '\\cong ', '≃': '\\simeq ', '∝': '\\propto ', '∼': '\\sim ', '≪': '\\ll ', '≫': '\\gg ',
  '×': '\\times ', '÷': '\\div ', '·': '\\cdot ', '⋅': '\\cdot ', '±': '\\pm ', '∓': '\\mp ',
  '−': '-', '–': '-', '—': '-', '∘': '\\circ ', '∗': '\\ast ', '⋆': '\\star ', '∙': '\\bullet ', '•': '\\bullet ',
  '⊕': '\\oplus ', '⊗': '\\otimes ', '⊙': '\\odot ', '∖': '\\setminus ', '∈': '\\in ', '∉': '\\notin ',
  '∩': '\\cap ', '∪': '\\cup ', '⊂': '\\subset ', '⊆': '\\subseteq ', '⊃': '\\supset ', '⊇': '\\supseteq ',
  '→': '\\to ', '←': '\\leftarrow ', '↔': '\\leftrightarrow ', '⇒': '\\Rightarrow ', '⇐': '\\Leftarrow ',
  '⇔': '\\Leftrightarrow ', '↦': '\\mapsto ', '∂': '\\partial ', '∇': '\\nabla ', '∅': '\\emptyset ',
  '∀': '\\forall ', '∃': '\\exists ', '¬': '\\neg ', '∧': '\\wedge ', '∨': '\\vee ', '∥': '\\parallel ',
  '⊥': '\\perp ', '∠': '\\angle ', '…': '\\ldots ', '⋯': '\\cdots ', '⋮': '\\vdots ', '⋱': '\\ddots ',
  'ℏ': '\\hbar ', 'ℓ': '\\ell ', 'ℜ': '\\Re ', 'ℑ': '\\Im ', 'ℵ': '\\aleph ',
  'ℝ': '\\mathbb{R}', 'ℕ': '\\mathbb{N}', 'ℤ': '\\mathbb{Z}', 'ℚ': '\\mathbb{Q}', 'ℂ': '\\mathbb{C}',
  '⟨': '\\langle ', '⟩': '\\rangle ', '‖': '\\|', '√': '\\surd ',
  '′': "'", '″': "''",
  // Large operators that occur as ordinary runs instead of m:nary.
  '∑': '\\sum ', '∏': '\\prod ', '∐': '\\coprod ', '∫': '\\int ', '∬': '\\iint ', '∭': '\\iiint ', '∮': '\\oint ',
  '⋃': '\\bigcup ', '⋂': '\\bigcap ', '⋁': '\\bigvee ', '⋀': '\\bigwedge ', '⨁': '\\bigoplus ', '⨂': '\\bigotimes ',
}

const escapedCharacters: Record<string, string> = {
  '\\': '\\backslash ', '{': '\\{', '}': '\\}', '#': '\\#', '%': '\\%', '&': '\\&', '_': '\\_', '$': '\\$',
  '^': '\\wedge ', '~': '\\sim ',
}

const escapedTextCharacters: Record<string, string> = {
  '\\': '\\textbackslash{}', '{': '\\{', '}': '\\}', '#': '\\#', '%': '\\%', '&': '\\&', '_': '\\_', '$': '\\$',
  '^': '\\textasciicircum{}', '~': '\\textasciitilde{}',
}

function escapeLatexText(value: string): string {
  return Array.from(value).map((character) => symbolNames[character] ?? escapedCharacters[character] ?? character).join('')
}

function escapeLatexTextMode(value: string): string {
  return Array.from(value.replace(/\s+/g, ' ').trim())
    .map((character) => escapedTextCharacters[character] ?? character)
    .join('')
}

const naryCommands: Record<string, string> = {
  '∑': '\\sum', '∏': '\\prod', '∐': '\\coprod', '∫': '\\int', '∬': '\\iint', '∭': '\\iiint', '∮': '\\oint',
  '⋃': '\\bigcup', '⋂': '\\bigcap', '⋁': '\\bigvee', '⋀': '\\bigwedge', '⨁': '\\bigoplus', '⨂': '\\bigotimes',
}

const functionCommands: Record<string, string> = {
  sin: '\\sin', cos: '\\cos', tan: '\\tan', cot: '\\cot', sec: '\\sec', csc: '\\csc',
  arcsin: '\\arcsin', arccos: '\\arccos', arctan: '\\arctan',
  sinh: '\\sinh', cosh: '\\cosh', tanh: '\\tanh', coth: '\\coth',
  log: '\\log', ln: '\\ln', lg: '\\lg', exp: '\\exp',
  lim: '\\lim', max: '\\max', min: '\\min', sup: '\\sup', inf: '\\inf',
  det: '\\det', gcd: '\\gcd', dim: '\\dim', ker: '\\ker', hom: '\\hom', deg: '\\deg', arg: '\\arg', Pr: '\\Pr',
}

const delimiterNames: Record<string, string> = {
  '{': '\\{', '}': '\\}', '⟨': '\\langle ', '⟩': '\\rangle ', '〈': '\\langle ', '〉': '\\rangle ',
  '⌊': '\\lfloor ', '⌋': '\\rfloor ', '⌈': '\\lceil ', '⌉': '\\rceil ', '‖': '\\|', '∥': '\\|', '||': '\\|',
  '\\': '\\backslash ',
}

const accentCommands: Record<string, string> = {
  '\u0302': '\\hat', 'ˆ': '\\hat', '^': '\\hat', '\u0303': '\\tilde', '˜': '\\tilde', '~': '\\tilde',
  '\u0304': '\\bar', '\u0305': '\\overline', '¯': '\\bar', '\u0307': '\\dot', '˙': '\\dot',
  '\u0308': '\\ddot', '¨': '\\ddot', '\u20d7': '\\vec', '→': '\\vec', '\u20d6': '\\overleftarrow',
  '←': '\\overleftarrow', '\u20e1': '\\overleftrightarrow', '↔': '\\overleftrightarrow',
}

function delimiterToLatex(value: string, emptyValue: string): string {
  if (value === '') return emptyValue
  return delimiterNames[value] ?? value
}

function onOff(element: Element | undefined): boolean {
  if (!element) return false
  const value = attribute(element, 'val')?.toLowerCase()
  if (value === undefined || value === '') return true
  return value === '1' || value === 'true' || value === 'on'
}

function isPropertyElement(element: Element): boolean {
  const name = localName(element)
  return name.endsWith('Pr') || name === 'ctrlPr' || name === 'rPr'
}

function runScriptKind(run: Element): 'sup' | 'sub' | null {
  for (const property of children(run, 'rPr')) {
    for (const alignment of children(property, 'vertAlign')) {
      const value = wordAttribute(alignment, 'val')?.toLowerCase()
      if (value === 'superscript') return 'sup'
      if (value === 'subscript') return 'sub'
    }
  }
  return null
}

interface ConversionState {
  lossy: boolean
}

interface RunScript {
  kind: 'sup' | 'sub'
  latex: string
}

interface ConvertedNode {
  latex: string
  lossy: boolean
  runScript?: RunScript
}

interface SequenceItem {
  base: string
  sub?: string
  sup?: string
}

function renderSequenceItem(item: SequenceItem): string {
  if (item.sub !== undefined && item.sup !== undefined) return `{${item.base}}_{${item.sub}}^{${item.sup}}`
  if (item.sub !== undefined) return `{${item.base}}_{${item.sub}}`
  if (item.sup !== undefined) return `{${item.base}}^{${item.sup}}`
  return item.base
}

function convertSequence(elements: Element[], state: ConversionState): { latex: string; lossy: boolean } {
  const items: SequenceItem[] = []
  let lossy = false

  for (const element of elements) {
    const converted = convertNode(element, state)
    if (converted.lossy) lossy = true

    if (converted.runScript) {
      const script = converted.runScript
      let target = items[items.length - 1]
      if (!target) {
        target = { base: '' }
        items.push(target)
      }
      if (script.kind === 'sup') {
        target.sup = target.sup === undefined ? script.latex : `${target.sup}${script.latex}`
      } else {
        target.sub = target.sub === undefined ? script.latex : `${target.sub}${script.latex}`
      }
    } else if (converted.latex !== '') {
      items.push({ base: converted.latex })
    }
  }

  return { latex: items.map(renderSequenceItem).join(''), lossy }
}

function mathText(element: Element, state: ConversionState): string {
  return convertSequence(childElements(element), state).latex
}

function functionCommand(name: string): string {
  const trimmed = name.trim()
  if (!trimmed) return ''
  if (trimmed.startsWith('\\')) return trimmed
  return lookupTable(functionCommands, trimmed) ?? `\\operatorname{${trimmed}}`
}

function convertNode(element: Element, state: ConversionState): ConvertedNode {
  const name = localName(element)
  const parts = childElements(element)
  const part = (partName: string): string => {
    const found = child(element, partName)
    return found ? mathText(found, state) : ''
  }
  const joined = (): { latex: string; lossy: boolean } => convertSequence(parts, state)

  if (isPropertyElement(element)) return { latex: '', lossy: false }
  if (name === 't') return { latex: escapeLatexText(element.textContent ?? ''), lossy: false }
  if (name === 'r') {
    // Some Word equations encode manual superscript/subscript formatting as
    // w:rPr/w:vertAlign on math runs instead of m:sSup/m:sSub/m:sSubSup.
    const scriptKind = runScriptKind(element)
    const content = convertSequence(parts.filter((partElement) => !isPropertyElement(partElement)), state)
    if (scriptKind && content.latex) {
      return { latex: '', lossy: content.lossy, runScript: { kind: scriptKind, latex: content.latex } }
    }
    return { latex: content.latex, lossy: content.lossy }
  }
  if (name === 'f') return { latex: `\\frac{${part('num')}}{${part('den')}}`, lossy: false }
  if (name === 'sSup') return { latex: `{${part('e')}}^{${part('sup')}}`, lossy: false }
  if (name === 'sSub') return { latex: `{${part('e')}}_{${part('sub')}}`, lossy: false }
  if (name === 'sSubSup') return { latex: `{${part('e')}}_{${part('sub')}}^{${part('sup')}}`, lossy: false }
  if (name === 'sPre') return { latex: `{}_{${part('sub')}}^{${part('sup')}}{${part('e')}}`, lossy: false }
  if (name === 'rad') {
    const properties = child(element, 'radPr')
    const degree = onOff(child(properties ?? element, 'degHide')) ? '' : part('deg')
    const expression = part('e')
    return { latex: degree.trim() && degree.trim() !== '2' ? `\\sqrt[${degree}]{${expression}}` : `\\sqrt{${expression}}`, lossy: false }
  }
  if (name === 'nary') {
    const properties = child(element, 'naryPr')
    // OMML defaults an omitted n-ary operator character to an integral.
    const operator = attribute(child(properties ?? element, 'chr'), 'val') ?? '∫'
    const command = lookupTable(naryCommands, operator)
    const sub = onOff(child(properties ?? element, 'subHide')) ? '' : part('sub')
    const sup = onOff(child(properties ?? element, 'supHide')) ? '' : part('sup')
    const operands = part('e')
    // A control word needs a delimiter before a following letter: `\int f`, not `\intf`.
    const limits = `${sub ? `_{${sub}}` : ''}${sup ? `^{${sup}}` : ''}`
    if (!command) {
      return { latex: `\\text{${escapeLatexTextMode(operator)}}${limits} ${operands}`, lossy: true }
    }
    return { latex: `${command}${limits} ${operands}`, lossy: false }
  }
  if (name === 'd') {
    const properties = child(element, 'dPr')
    const rawBegin = attribute(child(properties ?? element, 'begChr'), 'val') ?? '('
    const rawEnd = attribute(child(properties ?? element, 'endChr'), 'val') ?? ')'
    const rawSeparator = attribute(child(properties ?? element, 'sepChr'), 'val') ?? '|'
    const begin = delimiterToLatex(rawBegin, '.')
    const end = delimiterToLatex(rawEnd, '.')
    const separator = delimiterToLatex(rawSeparator, '')
    const entries = children(element, 'e').map((entry) => mathText(entry, state)).join(separator)
    return { latex: `\\left${begin}${entries}\\right${end}`, lossy: false }
  }
  if (name === 'm') {
    const rows = children(element, 'mr').map((row) => children(row, 'e').map((entry) => mathText(entry, state)).join(' & '))
    return { latex: `\\begin{matrix}${rows.join(' \\\\ ')}\\end{matrix}`, lossy: false }
  }
  if (name === 'func') {
    const command = functionCommand(part('fName'))
    const expression = part('e')
    if (!command) return { latex: expression, lossy: false }
    return { latex: `${command}${expression ? ` ${expression}` : ''}`, lossy: false }
  }
  if (name === 'acc') {
    const accent = attribute(child(child(element, 'accPr') ?? element, 'chr'), 'val') ?? 'ˆ'
    const command = accentCommands[accent]
    const expression = part('e')
    if (!command) {
      return { latex: `\\overset{${escapeLatexText(accent)}}{${expression}}`, lossy: true }
    }
    return { latex: `${command}{${expression}}`, lossy: false }
  }
  if (name === 'bar') {
    const position = attribute(child(child(element, 'barPr') ?? element, 'pos'), 'val')
    return { latex: `${position === 'bot' ? '\\underline' : '\\overline'}{${part('e')}}`, lossy: false }
  }
  if (name === 'limLow' || name === 'limUpp') {
    const base = part('e').trim()
    const limit = part('lim')
    const command = lookupTable(functionCommands, base)
    if (command) {
      return { latex: `${command}${name === 'limLow' ? '_' : '^'}{${limit}}`, lossy: false }
    }
    return { latex: `${name === 'limLow' ? '\\underset' : '\\overset'}{${limit}}{${base}}`, lossy: false }
  }
  if (name === 'eqArr') return { latex: `\\begin{aligned}${children(element, 'e').map((entry) => mathText(entry, state)).join(' \\\\ ')}\\end{aligned}`, lossy: false }
  if (['oMath', 'oMathPara', 'e', 'mr', 'num', 'den', 'sub', 'sup', 'lim', 'deg', 'fName'].includes(name)) return joined()

  const fallback = element.textContent?.trim() ?? ''
  const visible = fallback ? `\\text{${escapeLatexTextMode(fallback)}}` : '\\text{unsupported equation content}'
  state.lossy = true
  return { latex: visible, lossy: true }
}

export function convertOmmlElement(element: Element): OmmlConversionResult {
  const state: ConversionState = { lossy: false }
  const converted = convertNode(element, state)
  const source = converted.latex.slice(0, maximumEquationSourceLength)
  if (!converted.lossy && !state.lossy) return { equation: { format: 'latex', source }, hasWarnings: false }

  const serialized = new XMLSerializer().serializeToString(element)
  return {
    equation: { format: 'omml', source: serialized.slice(0, maximumEquationSourceLength), fallbackLatex: source || '\\text{unsupported equation}' },
    hasWarnings: true,
  }
}
