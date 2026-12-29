import assert from 'node:assert/strict'
import fs from 'node:fs'
import { JSDOM } from 'jsdom'
import katex from 'katex'

const dom = new JSDOM('<!doctype html><html><body></body></html>')
globalThis.window = dom.window
globalThis.document = dom.window.document
globalThis.DOMParser = dom.window.DOMParser
globalThis.XMLSerializer = dom.window.XMLSerializer
globalThis.Node = dom.window.Node
globalThis.Element = dom.window.Element
globalThis.HTMLElement = dom.window.HTMLElement
globalThis.HTMLAnchorElement = dom.window.HTMLAnchorElement
globalThis.NodeFilter = dom.window.NodeFilter

const { sanitizeDocxHtmlWithWarnings } = await import('../src/utils/htmlSanitizer.ts')
const { htmlToCanonicalDocument, canonicalDocumentToHtml } = await import('../src/utils/canonicalDocumentAdapter.ts')
const { convertDocxToHtml } = await import('../src/utils/docxConverter.ts')

const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Y9Z0uQAAAAASUVORK5CYII='

function clone(value) {
  return JSON.parse(JSON.stringify(value))
}

function normalizeMarks(value) {
  if (Array.isArray(value)) {
    for (const item of value) normalizeMarks(item)
    return
  }
  if (!value || typeof value !== 'object') return
  if (Array.isArray(value.marks)) value.marks = [...value.marks].sort()
  for (const child of Object.values(value)) normalizeMarks(child)
}

function normalizeDocument(document) {
  const normalized = clone(document)
  delete normalized.id
  normalizeMarks(normalized)
  return normalized
}

function normalizeOmmlFallback(document) {
  const normalized = normalizeDocument(document)
  function visitInline(nodes) {
    for (const node of nodes ?? []) {
      if (node.type === 'inline-equation' && node.equation?.format === 'omml') {
        node.equation = { format: 'latex', source: node.equation.fallbackLatex }
      }
      if (node.type === 'hyperlink') visitInline(node.content)
    }
  }
  function visitBlocks(blocks) {
    for (const block of blocks ?? []) {
      if (block.type === 'paragraph' || block.type === 'heading') visitInline(block.content)
      if (block.type === 'equation' && block.equation?.format === 'omml') {
        block.equation = { format: 'latex', source: block.equation.fallbackLatex }
      }
      if (block.type === 'list') for (const item of block.items ?? []) visitBlocks(item.content)
      if (block.type === 'blockquote') visitBlocks(block.content)
      if (block.type === 'table') {
        for (const row of block.rows ?? []) for (const cell of row.cells ?? []) visitBlocks(cell.content)
      }
    }
  }
  visitBlocks(normalized.content)
  for (const note of normalized.footnotes ?? []) visitBlocks(note.content)
  for (const note of normalized.endnotes ?? []) visitBlocks(note.content)
  return normalized
}

function visibleTextFromBlocks(blocks) {
  return (blocks ?? []).map((block) => {
    if (block.type === 'paragraph' || block.type === 'heading') {
      return (block.content ?? []).map((node) => node.type === 'text' ? node.text : '').join('')
    }
    if (block.type === 'table') {
      return (block.rows ?? []).flatMap((row) => (row.cells ?? []).map((cell) => visibleTextFromBlocks(cell.content))).join('')
    }
    return ''
  }).join('')
}

function idsInHtml(html) {
  return Array.from(html.matchAll(/\sid="([^"]+)"/g), (match) => match[1])
}

function fragmentTargetsInHtml(html) {
  return Array.from(html.matchAll(/href="#([^"]+)"/g), (match) => match[1])
}

// ---------------------------------------------------------------------------
// 1. Sanitizer: supported markup must survive without false-positive warnings.
// ---------------------------------------------------------------------------
{
  const clean = [
    `<h2 id="heading-bm" lang="en" dir="ltr"><a id="heading-bm-2"></a>Clean heading</h2>`,
    `<p dir="rtl" lang="ar"><a name="legacy-bm"></a>نص <strong>bold</strong> <em>italic</em> <u>under</u> <s>strike</s> x<sup>2</sup> H<sub>2</sub> <span lang="en" dir="ltr">mixed</span></p>`,
    `<p><a href="https://example.com/a?b=1&amp;c=2">external</a> <a href="mailto:user@example.com">mail</a> <a href="#heading-bm">internal</a> <a id="empty-bm"></a></p>`,
    `<ul><li><p>bullet</p></li></ul><ol start="3"><li><p>third</p></li></ol><blockquote><p>quote</p></blockquote>`,
    `<table lang="en" dir="ltr"><thead><tr><th colspan="2"><p>Head</p></th></tr></thead><tbody><tr><td rowspan="2"><p>cell</p></td><td><table><tr><td><p>nested</p></td></tr></table></td></tr><tr><td><p>more</p></td></tr></tbody></table>`,
    `<p><img src="${png}" alt="pixel" width="10" height="20"></p>`,
    `<p><a data-awv-equation-id="eq-1" data-awv-display="inline"></a><a data-awv-note-placeholder="footnote" data-awv-note-id="1"></a></p>`,
  ].join('')
  const result = sanitizeDocxHtmlWithWarnings(clean)
  assert.equal(result.hasTableWarnings, false, 'valid supported markup must not produce sanitizer warnings')
  assert.match(result.html, /<u>under<\/u>/)
  assert.match(result.html, /<s>strike<\/s>/)
  assert.match(result.html, /<sup>2<\/sup>/)
  assert.match(result.html, /<sub>2<\/sub>/)
  assert.match(result.html, /<span lang="en" dir="ltr">mixed<\/span>/)
  assert.match(result.html, /<blockquote>/)
  assert.match(result.html, /<a id="legacy-bm"><\/a>/, 'named bookmark anchor is normalized to id and preserved')
  assert.match(result.html, /<a href="https:\/\/example.com\/a\?b=1&amp;c=2" target="_blank" rel="noopener noreferrer">/)
  assert.match(result.html, /<a href="mailto:user@example.com" target="_blank" rel="noopener noreferrer">/)
  assert.match(result.html, /<a href="#heading-bm" target="_blank" rel="noopener noreferrer">/)
  assert.match(result.html, /data-awv-equation-id="eq-1" data-awv-display="inline"/)
  assert.match(result.html, /data-awv-note-placeholder="footnote" data-awv-note-id="1"/)
  assert.match(result.html, /<img src="data:image\/png;base64,[^"]+" alt="pixel" width="10" height="20">/)
}

// Unsupported tags/attributes and malformed content warn while preserving readable content.
{
  const unsupportedTags = sanitizeDocxHtmlWithWarnings('<div>kept text</div><marquee>moving text</marquee>')
  assert.equal(unsupportedTags.hasTableWarnings, true, 'unsupported tags produce a warning')
  assert.match(unsupportedTags.html, /kept text/)
  assert.match(unsupportedTags.html, /moving text/)
  assert.ok(!unsupportedTags.html.includes('<div') && !unsupportedTags.html.includes('<marquee'), 'unsupported tags are removed')

  const unsupportedAttrs = sanitizeDocxHtmlWithWarnings('<p style="color:red" data-extra="1" onclick="x()">text</p>')
  assert.equal(unsupportedAttrs.hasTableWarnings, true)
  assert.match(unsupportedAttrs.html, /<p>text<\/p>/)

  const invalidSpans = sanitizeDocxHtmlWithWarnings('<table><tr><td colspan="0" rowspan="1001">x</td><td colspan="1">one</td></tr></table>')
  assert.equal(invalidSpans.hasTableWarnings, true)
  assert.match(invalidSpans.html, /<td>x<\/td>/)
  assert.match(invalidSpans.html, /<td colspan="1">one<\/td>/)

  const unsafeLinks = sanitizeDocxHtmlWithWarnings('<p><a href="javascript:alert(1)">bad</a> <a href="https://example.com">good</a></p>')
  assert.equal(unsafeLinks.hasTableWarnings, true)
  assert.match(unsafeLinks.html, /bad/)
  assert.ok(!unsafeLinks.html.includes('javascript:'))
  assert.match(unsafeLinks.html, /<a href="https:\/\/example.com" target="_blank" rel="noopener noreferrer">good<\/a>/)

  const unsafeImages = sanitizeDocxHtmlWithWarnings(`<p><img src="https://example.com/x.png" width="10"><img src="data:image/png;base64,AAAA" width="10"><img src="${png}" width="0" height="abc"></p>`)
  assert.equal(unsafeImages.hasTableWarnings, true)
  assert.equal((unsafeImages.html.match(/<img/g) ?? []).length, 1, 'only the valid image survives')
  assert.ok(!unsafeImages.html.includes('width=') && !unsafeImages.html.includes('height='), 'invalid dimensions are removed')

  const bookmarks = sanitizeDocxHtmlWithWarnings('<p id="dup">A</p><p id="dup">B</p><a name="bad id">C</a>')
  assert.equal(bookmarks.hasTableWarnings, true)
  assert.equal((bookmarks.html.match(/\sid="dup"/g) ?? []).length, 1, 'duplicate IDs are removed')
  assert.ok(!bookmarks.html.includes('bad id'))
  assert.match(bookmarks.html, /C$/, 'content of invalid bookmark anchor is preserved')

  const badDir = sanitizeDocxHtmlWithWarnings('<p dir="sideways">x</p>')
  assert.equal(badDir.hasTableWarnings, true)
  assert.equal(badDir.html, '<p>x</p>')

  const badMarkers = sanitizeDocxHtmlWithWarnings('<p><span data-awv-equation-id="eq-1" data-awv-display="inline"></span><a data-awv-equation-id="bad" data-awv-display="inline"></a><a data-awv-note-placeholder="bad" data-awv-note-id="x"></a></p>')
  assert.equal(badMarkers.hasTableWarnings, true)
  assert.ok(!badMarkers.html.includes('data-awv-equation-id'))
  assert.ok(!badMarkers.html.includes('data-awv-note'))
}

// ---------------------------------------------------------------------------
// 2. Rich HTML -> CanonicalDocument -> Serialized HTML -> CanonicalDocument.
// ---------------------------------------------------------------------------
const richEquations = {
  'eq-1': { display: 'inline', equation: { format: 'latex', source: '\\frac{1}{2}' } },
  'eq-2': { display: 'block', equation: { format: 'latex', source: 'x^2 + \\sqrt{y}' } },
  'eq-3': { display: 'inline', equation: { format: 'latex', source: 'a+b' } },
}
const importedNotes = {
  footnotes: [
    {
      id: '1',
      html: `<p>Note <strong>bold</strong> <span lang="en" dir="ltr">English <a href="https://example.com/note">link</a></span> <a data-awv-equation-id="eq-1" data-awv-display="inline"></a></p><table><tr><td><p>note table</p></td></tr></table><p><img src="${png}" width="5" height="5"></p>`,
    },
    { id: '2', html: '<p>حاشية عربية</p>' },
  ],
  endnotes: [
    { id: '5', html: '<p>Endnote content</p>' },
  ],
}
const richHtml = [
  `<h2 id="bm-one" lang="en" dir="ltr"><a id="bm-two"></a>Rich <strong>bold</strong> heading</h2>`,
  `<p id="par-bm1" dir="rtl" lang="ar"><a id="par-bm2"></a>نص <em>italic</em> <u>under</u> <s>strike</s> x<sup>2</sup> H<sub>2</sub> <span lang="en" dir="ltr"><strong>nested <a href="https://example.com/a?b=1&amp;c=2">link <u>text</u></a></strong> <img src="${png}" alt="pixel" width="10" height="20"></span></p>`,
  `<p><a href="mailto:test@example.com">mail</a> <a href="#bm-one">internal</a> note<a data-awv-note-placeholder="footnote" data-awv-note-id="1"></a> repeat<a data-awv-note-placeholder="footnote" data-awv-note-id="1"></a> second<a data-awv-note-placeholder="footnote" data-awv-note-id="2"></a> end<a data-awv-note-placeholder="endnote" data-awv-note-id="5"></a></p>`,
  `<p><a data-awv-equation-id="eq-1" data-awv-display="inline"></a> before <a data-awv-equation-id="eq-2" data-awv-display="block"></a> after</p>`,
  `<p><img src="${png}" alt="standalone"></p>`,
  `<p><img src="${png}" alt="inline"> beside text</p>`,
  `<blockquote id="quote-bm" dir="rtl" lang="ar"><a id="quote-bm-2"></a><p>quote</p></blockquote>`,
  `<ol start="3" id="list-bm" dir="ltr" lang="en"><li><a id="list-bm-2"></a><p>one</p><ul><li><p>nested</p></li></ul></li><li><p>two</p></li></ol>`,
  `<table lang="en" dir="ltr"><thead><tr><th colspan="2" id="th-bm1"><a id="th-bm2"></a>Head</th></tr></thead><tbody><tr><td rowspan="2" dir="rtl" lang="ar" id="cell-bm1"><a id="cell-bm2"></a><p>عربي</p><ul><li><p>list in cell</p></li></ul></td><td><p><img src="${png}" width="6" height="7"> <a href="#bm-one">link</a> <a data-awv-equation-id="eq-3" data-awv-display="inline"></a> <a data-awv-note-placeholder="footnote" data-awv-note-id="1"></a></p><table><tr><td><p>nested</p></td></tr></table></td></tr><tr><td><p dir="rtl" lang="ar">more</p></td></tr></tbody></table>`,
  `<p></p>`,
].join('')

const richConversion = htmlToCanonicalDocument(richHtml, richEquations, importedNotes)
assert.equal(richConversion.hasWarnings, false, 'rich supported HTML parses without warnings')
const canonical1 = richConversion.document
assert.equal(JSON.stringify(canonical1).includes('"type":"footnote-reference"'), true)
assert.equal(visibleTextFromBlocks(canonical1.content).includes('Note bold'), false, 'notes are not flattened into document body')

const heading = canonical1.content[0]
assert.equal(heading.type, 'heading')
assert.equal(heading.level, 2)
assert.deepEqual(heading.bookmarkIds, ['bm-one', 'bm-two'], 'multiple bookmark IDs are preserved')
assert.equal(heading.language, 'en')
assert.equal(heading.direction, 'ltr')

const formattedParagraph = canonical1.content[1]
assert.equal(formattedParagraph.type, 'paragraph')
assert.deepEqual(formattedParagraph.bookmarkIds, ['par-bm1', 'par-bm2'])
const runs = formattedParagraph.content.filter((node) => node.type === 'text')
for (const mark of ['italic', 'underline', 'strikethrough', 'superscript', 'subscript']) {
  assert.ok(runs.some((run) => run.marks?.includes(mark)), `mark ${mark} is parsed`)
}
const nestedStrong = formattedParagraph.content.find((node) => node.type === 'text' && node.text?.includes('nested'))
assert.ok(nestedStrong?.marks?.includes('bold'), 'nested strong inside language span keeps bold mark')
assert.equal(nestedStrong?.language, 'en')
assert.equal(nestedStrong?.direction, 'ltr')
const nestedLink = formattedParagraph.content.find((node) => node.type === 'hyperlink' && node.href === 'https://example.com/a?b=1&c=2')
assert.ok(nestedLink, 'nested hyperlink inside language span and strong survives')
assert.ok(nestedLink.content.some((node) => node.type === 'text' && node.marks?.includes('underline')))
const nestedImage = formattedParagraph.content.find((node) => node.type === 'inline-image')
assert.equal(nestedImage.width, 10)
assert.equal(nestedImage.height, 20)
assert.equal(nestedImage.altText, 'pixel')

const noteParagraph = canonical1.content[2]
assert.equal(noteParagraph.content.filter((node) => node.type === 'footnote-reference').length, 3)
assert.equal(noteParagraph.content.filter((node) => node.type === 'endnote-reference').length, 1)
assert.equal(noteParagraph.content.find((node) => node.type === 'hyperlink' && node.href === '#bm-one')?.href, '#bm-one')

const equationParagraph = canonical1.content[3]
assert.ok(equationParagraph.content.some((node) => node.type === 'inline-equation' && node.id === 'eq-1' && node.equation.source === '\\frac{1}{2}'))
assert.ok(!equationParagraph.content.some((node) => node.type === 'inline-equation' && node.id === 'eq-2'), 'block equation is split out of the paragraph')
assert.equal(canonical1.content[4].type, 'equation')
assert.equal(canonical1.content[4].id, 'eq-2')
assert.equal(canonical1.content[4].equation.source, 'x^2 + \\sqrt{y}')
assert.ok(canonical1.content[3].content.some((node) => node.type === 'text' && node.text === ' before '))
assert.ok(canonical1.content[5].content.some((node) => node.type === 'text' && node.text === ' after'))

assert.equal(canonical1.content[6].type, 'image', 'standalone image paragraph becomes an image block')
assert.equal(canonical1.content[6].altText, 'standalone')
assert.equal(canonical1.content[7].type, 'paragraph')
assert.ok(canonical1.content[7].content.some((node) => node.type === 'inline-image' && node.altText === 'inline'))

const blockquote = canonical1.content[8]
assert.equal(blockquote.type, 'blockquote')
assert.deepEqual(blockquote.bookmarkIds, ['quote-bm', 'quote-bm-2'])
assert.equal(blockquote.direction, 'rtl')
assert.equal(blockquote.content[0].content[0].text, 'quote')

const list = canonical1.content[9]
assert.equal(list.type, 'list')
assert.equal(list.kind, 'ordered')
assert.equal(list.start, 3)
assert.deepEqual(list.bookmarkIds, ['list-bm', 'list-bm-2'])
assert.equal(list.items.length, 2)
assert.equal(list.items[0].content[1].type, 'list')
assert.equal(list.items[0].content[1].items[0].content[0].content[0].text, 'nested')

const table = canonical1.content[10]
assert.equal(table.type, 'table')
assert.equal(table.rows.length, 3)
assert.equal(table.rows[0].cells[0].header, true)
assert.equal(table.rows[0].cells[0].columnSpan, 2)
assert.deepEqual(table.rows[0].cells[0].bookmarkIds, ['th-bm1', 'th-bm2'])
assert.equal(table.rows[1].cells[0].rowSpan, 2)
assert.deepEqual(table.rows[1].cells[0].bookmarkIds, ['cell-bm1', 'cell-bm2'])
assert.equal(table.rows[1].cells[0].direction, 'rtl')
assert.equal(table.rows[1].cells[0].content[1].type, 'list')
assert.equal(table.rows[1].cells[1].content.some((block) => block.type === 'table' && block.rows[0].cells[0].content[0].content[0].text === 'nested'), true)
assert.equal(table.rows[1].cells[1].content[0].content.some((node) => node.type === 'inline-equation' && node.id === 'eq-3'), true)
assert.equal(table.rows[1].cells[1].content[0].content.some((node) => node.type === 'footnote-reference' && node.noteId === '1'), true)
assert.equal(table.rows[2].cells[0].columnIndex, 1, 'rowspan continuation cell has the correct column index')
assert.equal(canonical1.content[11].type, 'paragraph')
assert.deepEqual(canonical1.content[11].content, [], 'explicit empty paragraph is preserved')

assert.deepEqual(canonical1.footnotes.map((note) => note.id), ['1', '2'])
assert.deepEqual(canonical1.endnotes.map((note) => note.id), ['5'])
assert.ok(canonical1.footnotes[0].content.some((block) => block.type === 'table'))
assert.ok(canonical1.footnotes[0].content.some((block) => block.type === 'image' && block.width === 5 && block.height === 5))
assert.ok(canonical1.footnotes[0].content[0].content.some((node) => node.type === 'inline-equation' && node.id === 'eq-1'))
assert.equal(canonical1.footnotes[1].content[0].content[0].text, 'حاشية عربية')
assert.equal(canonical1.endnotes[0].content[0].content[0].text, 'Endnote content')

const richSerialization = canonicalDocumentToHtml(canonical1, richConversion.imageResources)
assert.equal(richSerialization.hasWarnings, false, 'rich canonical serialization has no warnings')
for (const id of ['bm-one', 'bm-two', 'par-bm1', 'par-bm2', 'quote-bm', 'quote-bm-2', 'list-bm', 'list-bm-2', 'th-bm1', 'th-bm2', 'cell-bm1', 'cell-bm2']) {
  assert.ok(richSerialization.html.includes(`id="${id}"`), `serialized HTML preserves bookmark ${id}`)
}
assert.match(richSerialization.html, /<u>under<\/u>/)
assert.match(richSerialization.html, /<s>strike<\/s>/)
assert.match(richSerialization.html, /<sup>2<\/sup>/)
assert.match(richSerialization.html, /<sub>2<\/sub>/)
assert.match(richSerialization.html, /<span lang="en" dir="ltr"><strong>nested <\/strong><\/span><a href="https:\/\/example\.com\/a\?b=1&amp;c=2" target="_blank" rel="noopener noreferrer"><span lang="en" dir="ltr"><strong>link <\/strong><\/span><span lang="en" dir="ltr"><u><strong>text<\/strong><\/u><\/span><\/a>/)
assert.match(richSerialization.html, /data-awv-equation="inline" data-latex="\\frac\{1\}\{2\}" data-awv-equation-id="eq-1"/)
assert.match(richSerialization.html, /data-awv-equation="block" data-latex="x\^2 \+ \\sqrt\{y\}" data-awv-equation-id="eq-2"/)
assert.match(richSerialization.html, /data-awv-notes="footnote"/)
assert.match(richSerialization.html, /data-awv-notes="endnote"/)
assert.match(richSerialization.html, /<img src="data:image\/png;base64,[^"]+" alt="pixel" width="10" height="20">/)

const richReparse = htmlToCanonicalDocument(richSerialization.html)
assert.equal(richReparse.hasWarnings, false, 'serialized rich HTML reparses without warnings')
assert.deepEqual(normalizeDocument(richReparse.document), normalizeDocument(canonical1), 'full rich round trip is structurally identical')
assert.deepEqual(richReparse.imageResources, richConversion.imageResources, 'image resources round trip in the same order')
const richReserialization = canonicalDocumentToHtml(richReparse.document, richReparse.imageResources)
assert.equal(richReserialization.hasWarnings, false)
assert.equal(richReserialization.html, richSerialization.html, 'second serialization is byte-stable')

// ---------------------------------------------------------------------------
// 3. Warning, fallback, and malformed-structure behavior.
// ---------------------------------------------------------------------------
{
  const unsafe = canonicalDocumentToHtml({
    schemaVersion: 1,
    id: 'd',
    language: 'und',
    direction: 'auto',
    content: [
      {
        type: 'paragraph',
        content: [
          { type: 'text', text: 'click ', marks: ['bold', 'blink', 'bold'] },
          { type: 'hyperlink', href: 'javascript:alert(1)', content: [{ type: 'text', text: 'bad link' }] },
          { type: 'hyperlink', href: 'mailto:a@b.com', content: [{ type: 'text', text: 'mail' }] },
          { type: 'inline-image', id: 'x', resourceId: 'missing', mimeType: 'image/png' },
          { type: 'inline-equation', equation: { format: 'latex', source: '' } },
          { type: 'footnote-reference', noteId: '99' },
          { type: 'unknown-inline' },
          { type: 'text', text: 'tail', language: 'ar', direction: 'sideways' },
        ],
      },
      { type: 'equation', equation: { format: 'omml', source: '<xml/>', fallbackLatex: '\\text{ok}' } },
      { type: 'image', id: 'b', resourceId: 'missing-block', mimeType: 'image/png' },
      { type: 'unknown-block' },
    ],
    footnotes: [],
    endnotes: [],
  }, {})
  assert.equal(unsafe.hasWarnings, true)
  assert.match(unsafe.html, /<strong>click <\/strong>/)
  assert.match(unsafe.html, /bad link/)
  assert.ok(!unsafe.html.includes('javascript:'))
  assert.match(unsafe.html, /<a href="mailto:a@b.com" target="_blank" rel="noopener noreferrer">mail<\/a>/)
  assert.match(unsafe.html, /\[Image unavailable\]/)
  assert.match(unsafe.html, /\[Equation unavailable\]/)
  assert.match(unsafe.html, /\[Unsupported inline content\]/)
  assert.match(unsafe.html, /data-awv-note-missing="true"[\s\S]*\[\?\]/)
  assert.ok(!unsafe.html.includes('dir="sideways"'))
  assert.match(unsafe.html, /\[Unsupported block content\]/)
  assert.match(unsafe.html, /data-latex="\\text\{ok\}"/, 'OMML fallback still renders its fallback LaTeX')

  const missingNoteReparse = htmlToCanonicalDocument(unsafe.html)
  assert.equal(missingNoteReparse.hasWarnings, true, 'lossy OMML fallback warning remains explicit after reparse')
  const missingNoteRef = missingNoteReparse.document.content[0].content.find((node) => node.type === 'footnote-reference')
  assert.deepEqual(missingNoteRef, { type: 'footnote-reference', noteId: '99' }, 'missing note reference keeps its ID through serialization')
  assert.equal(missingNoteReparse.document.content[1].equation.format, 'omml')
  assert.equal(missingNoteReparse.document.content[1].equation.fallbackLatex, '\\text{ok}')

  const malformed = canonicalDocumentToHtml({
    schemaVersion: 1,
    id: 'malformed',
    language: 5,
    direction: 'sideways',
    content: [
      null,
      { type: 'heading', level: 9, direction: 'sideways', language: 7, content: [{ type: 'text', text: 'heading text' }] },
      { type: 'list', kind: 'ordered', start: 0, items: [] },
      { type: 'list', kind: 'bogus', items: [{ type: 'list-item', content: null }] },
      { type: 'table', rows: [{ cells: [{ columnIndex: 0, header: false, rowSpan: 0, columnSpan: 1001, content: null }] }] },
      { type: 'equation', id: 'bad id', equation: { format: 'latex', source: 'x' } },
      { type: 'blockquote', content: 'not-an-array' },
      { type: 'paragraph', content: 'not-an-array' },
      { type: 'paragraph', content: [{ type: 'text', text: 'ok', marks: 'bold' }] },
    ],
    footnotes: 'not-an-array',
    endnotes: [{ id: '1' }, { id: '1' }, { id: 'bad' }],
  }, null)
  assert.equal(malformed.hasWarnings, true)
  assert.match(malformed.html, /heading text/)
  assert.match(malformed.html, /<td>/)
  assert.ok(!malformed.html.includes('bad id'))
  assert.match(malformed.html, /ok/)

  const unknownHtml = htmlToCanonicalDocument([
    '<div><p>kept <foo>inline</foo></p></div>',
    '<p><a href="javascript:alert(1)">bad link</a></p>',
    '<table><caption>Caption</caption><tr><td colspan="0">cell</td><td colspan="1">one</td></tr></table>',
    '<p><a data-awv-note-placeholder="bad" data-awv-note-id="x"></a><a data-awv-equation-id="eq-1" data-awv-display="sideways"></a></p>',
  ].join(''))
  assert.equal(unknownHtml.hasWarnings, true)
  assert.match(visibleTextFromBlocks(unknownHtml.document.content), /kept inline/)
  const unknownSerialized = canonicalDocumentToHtml(unknownHtml.document, unknownHtml.imageResources)
  assert.equal(unknownSerialized.hasWarnings, false)
  assert.match(unknownSerialized.html, /kept inline/)
  assert.match(unknownSerialized.html, /bad link/)
  assert.match(unknownSerialized.html, /cell/)
  assert.match(unknownSerialized.html, /one/)
  assert.match(unknownSerialized.html, /\[\?\]/)
  assert.match(unknownSerialized.html, /\[Unsupported equation\]/)
  const tableFromUnknown = unknownHtml.document.content.find((block) => block.type === 'table')
  assert.equal(tableFromUnknown.rows[0].cells[0].columnSpan, undefined)
  assert.equal(tableFromUnknown.rows[0].cells[1].columnSpan, undefined)

  const importedBadNotes = htmlToCanonicalDocument('<p>x</p>', {}, {
    footnotes: [{ id: '1', html: '<p>ok</p>' }, { id: '1', html: '<p>dup</p>' }, { id: 'bad', html: '<p>bad</p>' }],
    endnotes: [{ id: '2', html: 42 }],
  })
  assert.equal(importedBadNotes.hasWarnings, true)
  assert.deepEqual(importedBadNotes.document.footnotes.map((note) => note.id), ['1'])
  assert.deepEqual(importedBadNotes.document.endnotes.map((note) => note.id), ['2'])

  const embeddedMalformed = htmlToCanonicalDocument('<p><sup data-awv-note-reference="footnote" data-awv-note-id="1">1</sup></p><section data-awv-notes="footnote"><div>no list</div></section>')
  assert.equal(embeddedMalformed.hasWarnings, true)
  assert.equal(embeddedMalformed.document.content[0].content[0].type, 'footnote-reference')
  assert.equal(embeddedMalformed.document.footnotes.length, 0)
}

// ---------------------------------------------------------------------------
// 4. Comprehensive genuine DOCX integration fixture.
// ---------------------------------------------------------------------------
{
  const fixturePath = new URL('../tests/fixtures/phase6-comprehensive.docx', import.meta.url)
  const buffer = fs.readFileSync(fixturePath)
  const arrayBuffer = buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength)
  const conversion = await convertDocxToHtml(arrayBuffer)
  assert.equal(conversion.hasWarnings, true, 'genuine fixture reports unsupported equation/note fallback warnings')
  assert.deepEqual(Object.keys(conversion.equations), ['eq-1', 'eq-2', 'eq-3', 'eq-4', 'eq-5', 'eq-6', 'eq-7', 'eq-8'])
  assert.deepEqual(
    Object.values(conversion.equations).map((item) => item.display),
    ['inline', 'block', 'block', 'inline', 'inline', 'block', 'inline', 'inline'],
  )
  assert.equal(conversion.equations['eq-1'].equation.source, '{x}_{i}')
  assert.equal(conversion.equations['eq-2'].equation.source, '\\frac{1}{\\sqrt{x}} + {y}^{2}')
  assert.equal(conversion.equations['eq-3'].equation.source, '\\left[\\begin{matrix}a & b \\\\ c & d\\end{matrix}\\right]')
  assert.equal(conversion.equations['eq-4'].equation.format, 'omml')
  assert.equal(conversion.equations['eq-4'].equation.fallbackLatex, '\\text{α kept}')
  assert.equal(conversion.equations['eq-5'].equation.source, 'a+b')
  assert.equal(conversion.equations['eq-6'].equation.source, 'E={mc}^{2}')
  assert.equal(conversion.equations['eq-7'].equation.source, '{x}_{i}')
  assert.equal(conversion.equations['eq-8'].equation.source, '{x}_{i}')
  assert.deepEqual(conversion.notes.footnotes.map((note) => note.id), ['1', '2', '3', '4'])
  assert.deepEqual(conversion.notes.endnotes.map((note) => note.id), ['1', '2'])

  const sanitized = sanitizeDocxHtmlWithWarnings(conversion.html)
  assert.equal(sanitized.hasTableWarnings, false, 'supported extensive Mammoth markup is not falsely warned')
  assert.match(sanitized.html, /<u>underline<\/u>/)
  assert.match(sanitized.html, /<s>strike<\/s>/)
  assert.match(sanitized.html, /<sup>2<\/sup>/)
  assert.match(sanitized.html, /<sub>2<\/sub>/)
  assert.match(sanitized.html, /<a id="phase6_target"><\/a>/)
  const sanitizedNotes = {
    footnotes: conversion.notes.footnotes.map((note) => {
      const result = sanitizeDocxHtmlWithWarnings(note.contentHtml)
      assert.equal(result.hasTableWarnings, false, `valid note ${note.id} content is not falsely warned`)
      return { id: note.id, html: result.html }
    }),
    endnotes: conversion.notes.endnotes.map((note) => {
      const result = sanitizeDocxHtmlWithWarnings(note.contentHtml)
      assert.equal(result.hasTableWarnings, false, `valid endnote ${note.id} content is not falsely warned`)
      return { id: note.id, html: result.html }
    }),
  }

  const canonical = htmlToCanonicalDocument(sanitized.html, conversion.equations, sanitizedNotes)
  assert.equal(canonical.hasWarnings, false)
  const types = canonical.document.content.map((block) => block.type)
  assert.deepEqual(types, ['heading', 'paragraph', 'paragraph', 'paragraph', 'paragraph', 'equation', 'equation', 'paragraph', 'heading', 'table', 'paragraph', 'image', 'paragraph'])
  assert.deepEqual(canonical.document.content[0].bookmarkIds, ['phase6_target'])
  assert.equal(canonical.document.content[0].level, 1)
  const formatted = canonical.document.content[2]
  for (const mark of ['bold', 'italic', 'underline', 'strikethrough', 'superscript', 'subscript']) {
    assert.ok(formatted.content.some((node) => node.type === 'text' && node.marks?.includes(mark)), `fixture preserves ${mark}`)
  }
  const links = canonical.document.content[3]
  assert.ok(links.content.some((node) => node.type === 'hyperlink' && node.href === 'https://example.com/phase6'))
  assert.ok(links.content.some((node) => node.type === 'hyperlink' && node.href === '#phase6_target'))
  assert.equal(links.content.filter((node) => node.type === 'footnote-reference' && node.noteId === '1').length, 2)
  assert.equal(links.content.filter((node) => node.type === 'endnote-reference' && node.noteId === '1').length, 1)
  assert.ok(canonical.document.content[4].content.some((node) => node.type === 'inline-equation' && node.id === 'eq-1'))
  assert.equal(canonical.document.content[5].id, 'eq-2')
  assert.equal(canonical.document.content[6].id, 'eq-3')
  assert.equal(canonical.document.content[7].content.find((node) => node.type === 'inline-equation').equation.format, 'omml')
  const fixtureTable = canonical.document.content[9]
  assert.equal(fixtureTable.rows[0].cells[0].header, true)
  assert.equal(fixtureTable.rows[0].cells[0].columnSpan, 2)
  assert.equal(fixtureTable.rows[1].cells[0].rowSpan, 2)
  assert.ok(fixtureTable.rows[1].cells[1].content[0].content.some((node) => node.type === 'inline-equation' && node.id === 'eq-5'))
  assert.ok(fixtureTable.rows[1].cells[1].content[0].content.some((node) => node.type === 'footnote-reference' && node.noteId === '2'))
  assert.ok(fixtureTable.rows[1].cells[2].content.some((block) => block.type === 'table'))
  assert.ok(fixtureTable.rows[2].cells[1].content.some((block) => block.type === 'equation' && block.id === 'eq-6'))
  assert.ok(canonical.document.content[10].content.some((node) => node.type === 'inline-image'))
  assert.equal(canonical.document.content[11].type, 'image')
  assert.ok(canonical.document.content[12].content.filter((node) => node.type === 'endnote-reference' && node.noteId === '2').length === 2)
  assert.ok(canonical.document.content[12].content.some((node) => node.type === 'footnote-reference' && node.noteId === '4'))

  assert.equal(canonical.document.footnotes.length, 4)
  assert.equal(canonical.document.endnotes.length, 2)
  assert.equal(visibleTextFromBlocks(canonical.document.footnotes[0].content).includes('حاشية عربية'), true)
  assert.ok(canonical.document.footnotes[0].content[0].content.some((node) => node.type === 'hyperlink' && node.href === 'https://example.com/note-link'))
  assert.ok(canonical.document.footnotes[1].content[0].content.some((node) => node.type === 'inline-equation' && node.id === 'eq-7'))
  assert.deepEqual(canonical.document.footnotes[2].content.map((block) => block.type), ['paragraph', 'table', 'image'])
  assert.match(visibleTextFromBlocks(canonical.document.footnotes[3].content), /\[Unsupported note content\]/)
  assert.match(visibleTextFromBlocks(canonical.document.endnotes[0].content), /نهاية مع English endnote/)
  assert.ok(canonical.document.endnotes[1].content[0].content.some((node) => node.type === 'inline-equation' && node.id === 'eq-8' && node.equation.source === '{x}_{i}'))
  assert.equal(Object.keys(canonical.imageResources).length, 3)
  for (const resource of Object.values(canonical.imageResources)) assert.match(resource, /^data:image\/png;base64,/)

  const serialization = canonicalDocumentToHtml(canonical.document, canonical.imageResources)
  assert.equal(serialization.hasWarnings, true, 'serializing the lossy OMML fallback preserves the warning')
  const html = serialization.html
  const ids = idsInHtml(html)
  assert.equal(new Set(ids).size, ids.length, 'all serialized IDs are unique')
  const targets = fragmentTargetsInHtml(html)
  assert.ok(targets.length >= 10)
  for (const target of targets) assert.ok(ids.includes(target), `fragment target ${target} exists`)
  assert.match(html, /<h1 id="phase6_target">/)
  assert.match(html, /<a href="#phase6_target" target="_blank" rel="noopener noreferrer">jump to heading<\/a>/)
  assert.match(html, /<a href="https:\/\/example.com\/phase6" target="_blank" rel="noopener noreferrer">Example external<\/a>/)
  assert.match(html, /<u>underline<\/u>/)
  assert.match(html, /<s>strike<\/s>/)
  assert.match(html, /x<sup>2<\/sup>/)
  assert.match(html, /H<sub>2<\/sub>/)
  assert.match(html, /data-awv-equation="inline" data-latex="\{x\}_\{i\}" data-awv-equation-id="eq-1"/)
  assert.match(html, /data-awv-equation="block" data-latex="\\frac\{1\}\{\\sqrt\{x\}\} \+ \{y\}\^\{2\}" data-awv-equation-id="eq-2"/)
  assert.match(html, /data-awv-equation="block" data-latex="\\left\[\\begin\{matrix\}a &amp; b \\\\ c &amp; d\\end\{matrix\}\\right\]" data-awv-equation-id="eq-3"/)
  assert.match(html, /data-awv-equation="inline" data-latex="\\text\{α kept\}"[^>]*data-awv-equation-source-format="omml"[^>]*data-awv-equation-id="eq-4"/)
  assert.match(html, /data-awv-equation="inline" data-latex="a\+b" data-awv-equation-id="eq-5"/)
  assert.match(html, /data-awv-equation="block" data-latex="E=\{mc\}\^\{2\}" data-awv-equation-id="eq-6"/)
  assert.match(html, /<th colspan="2"[^>]*>.*?Feature/)
  assert.match(html, /<td rowspan="2"[^>]*>.*?Merged across rows/)
  assert.match(html, /<table[^>]*><tbody><tr><td[^>]*><p>Nested A<\/p>/)
  assert.equal((html.match(/data-awv-notes=/g) ?? []).length, 2)
  assert.equal((html.match(/class="document-note"/g) ?? []).length, 6)
  assert.equal((html.match(/data-awv-note-missing="true"/g) ?? []).length, 0)
  assert.match(html, /\[Unsupported note content\]/)
  assert.match(html, /حاشية مختلطة مع English text/)
  assert.match(html, /نهاية مع <strong>English endnote<\/strong> ونص عربي/)
  assert.equal((html.match(/<img /g) ?? []).length, 3, 'two body images plus the note image are serialized')
  assert.ok(!/<a[^>]*data-awv-equation-id/.test(html), 'serialized equations use span/div markers, not raw extraction anchors')

  for (const [id, imported] of Object.entries(conversion.equations)) {
    const latex = imported.equation.format === 'latex' ? imported.equation.source : imported.equation.fallbackLatex
    const rendered = katex.renderToString(latex, {
      displayMode: imported.display === 'block',
      throwOnError: false,
      trust: false,
      strict: 'ignore',
      maxExpand: 500,
      maxSize: 20,
      output: 'htmlAndMathml',
    })
    assert.ok(!rendered.includes('katex-error') && !rendered.includes('cc0000'), `${id} renders cleanly in KaTeX`)
  }

  const reparsed = htmlToCanonicalDocument(html)
  assert.equal(reparsed.hasWarnings, true, 'lossy OMML fallback warning remains explicit after reparse')
  assert.deepEqual(
    normalizeDocument(reparsed.document),
    normalizeDocument(canonical.document),
    'comprehensive fixture round trip preserves all supported canonical semantics including OMML fallback source',
  )
  const reserialization = canonicalDocumentToHtml(reparsed.document, reparsed.imageResources)
  assert.equal(reserialization.hasWarnings, true, 'second serialization still reports the lossy OMML fallback')
  const third = htmlToCanonicalDocument(reserialization.html)
  assert.deepEqual(normalizeDocument(third.document), normalizeDocument(reparsed.document))
  assert.equal(canonicalDocumentToHtml(third.document, third.imageResources).html, reserialization.html)
  assert.deepEqual(reparsed.imageResources, canonical.imageResources)
}

console.log('Phase 6 integrity checks passed: sanitizer warning/fallback behavior, supported markup preservation, rich canonical round trips, marks, nested lang/dir spans, multiple bookmark IDs, equations with IDs, embedded note sections, missing resources/notes, unsafe links, malformed/unknown structures, and the comprehensive genuine DOCX integration fixture.')
