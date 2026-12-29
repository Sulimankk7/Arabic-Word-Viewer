import assert from 'node:assert/strict'
import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import JSZip from 'jszip'
import mammoth from 'mammoth'
import { extractDocxEquations, replaceDocxEquationMarkers } from '../src/utils/docxEquationExtraction.ts'
import { extractDocxNotes, replaceDocxNoteMarkers } from '../src/utils/docxNoteExtraction.ts'
import { canonicalDocumentToHtml, htmlToCanonicalDocument } from '../src/utils/canonicalDocumentAdapter.ts'

globalThis.DOMParser = DOMParser
globalThis.XMLSerializer = XMLSerializer

const wordNamespaces = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"',
].join(' ')

const relationshipsNamespace = 'http://schemas.openxmlformats.org/package/2006/relationships'
const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

function escapeXml(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

function textRun(text, runProperties = '') {
  const properties = runProperties ? `<w:rPr>${runProperties}</w:rPr>` : ''
  return `<w:r>${properties}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`
}

function footnoteReference(id) {
  const idAttribute = id === undefined ? '' : ` w:id="${escapeXml(id)}"`
  return `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference${idAttribute}/></w:r>`
}

function endnoteReference(id) {
  const idAttribute = id === undefined ? '' : ` w:id="${escapeXml(id)}"`
  return `<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference${idAttribute}/></w:r>`
}

function paragraph(content = '') {
  return `<w:p>${content}</w:p>`
}

function noteBody(kind, paragraphs) {
  const marker = kind === 'footnote' ? '<w:footnoteRef/>' : '<w:endnoteRef/>'
  const referenceRun = `<w:r><w:rPr><w:rStyle w:val="${kind === 'footnote' ? 'FootnoteReference' : 'EndnoteReference'}"/></w:rPr>${marker}</w:r>`
  return `${paragraph(`${referenceRun}${paragraphs[0] ?? ''}`)}${paragraphs.slice(1).map((content) => paragraph(content)).join('')}`
}

function note(kind, id, paragraphs) {
  return `<w:${kind} w:id="${escapeXml(id)}">${noteBody(kind, paragraphs)}</w:${kind}>`
}

const squaredOmml = '<m:oMath><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath>'

function table(rowsXml) {
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>${rowsXml}</w:tbl>`
}

function tableRow(cellsXml) {
  return `<w:tr>${cellsXml}</w:tr>`
}

function tableCell(content) {
  return `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${paragraph(content)}</w:tc>`
}

function partXml(rootName, notes, namespace = wordNamespaces) {
  const separatorEntries = [
    `<w:${rootName} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${rootName}>`,
    `<w:${rootName} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${rootName}>`,
  ].join('')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${rootName}s ${namespace}>${separatorEntries}${notes.join('')}</w:${rootName}s>`
}

function relationship(id, typeSuffix, target, targetMode) {
  const mode = targetMode ? ` TargetMode="${targetMode}"` : ''
  return `<Relationship Id="${id}" Type="${officeRelationships}/${typeSuffix}" Target="${escapeXml(target)}"${mode}/>`
}

function relationshipsXml(relationships) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${relationshipsNamespace}">${relationships.join('')}</Relationships>`
}

async function buildDocx({
  body,
  footnotes = [],
  endnotes = [],
  includeFootnotes = footnotes.length > 0,
  includeEndnotes = endnotes.length > 0,
  footnoteRelationships = [],
  endnoteRelationships = [],
  documentRelationships = [],
}) {
  const zip = new JSZip()
  const overrides = [
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
  ]
  const documentRels = [
    relationship('rIdStyles', 'styles', 'styles.xml'),
    ...documentRelationships,
  ]
  if (includeFootnotes) {
    documentRels.push(relationship('rIdFootnotes', 'footnotes', 'footnotes.xml'))
    overrides.push('<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>')
  }
  if (includeEndnotes) {
    documentRels.push(relationship('rIdEndnotes', 'endnotes', 'endnotes.xml'))
    overrides.push('<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>')
  }

  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${overrides.join('')}</Types>`)
  zip.file('_rels/.rels', relationshipsXml([
    relationship('rId1', 'officeDocument', 'word/document.xml'),
  ]))
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${wordNamespaces}><w:body>${body}</w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', relationshipsXml(documentRels))
  zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${wordNamespaces}>` +
    '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/></w:style>' +
    '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="EndnoteText"><w:name w:val="endnote text"/></w:style>' +
    '<w:style w:type="character" w:styleId="EndnoteReference"><w:name w:val="endnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
    '</w:styles>')

  if (includeFootnotes) {
    zip.file('word/footnotes.xml', partXml('footnote', footnotes))
    if (footnoteRelationships.length > 0) {
      zip.file('word/_rels/footnotes.xml.rels', relationshipsXml(footnoteRelationships))
    }
  }
  if (includeEndnotes) {
    zip.file('word/endnotes.xml', partXml('endnote', endnotes))
    if (endnoteRelationships.length > 0) {
      zip.file('word/_rels/endnotes.xml.rels', relationshipsXml(endnoteRelationships))
    }
  }

  return zip.generateAsync({ type: 'arraybuffer' })
}

async function processDocx(docxBuffer) {
  const equationExtraction = await extractDocxEquations(docxBuffer)
  const noteExtraction = await extractDocxNotes(equationExtraction.arrayBuffer, equationExtraction.equations)
  const mammothResult = await mammoth.convertToHtml({ buffer: Buffer.from(noteExtraction.arrayBuffer) })
  const html = replaceDocxNoteMarkers(
    replaceDocxEquationMarkers(mammothResult.value, equationExtraction.equations),
    noteExtraction,
  )
  const importedNotes = {
    footnotes: noteExtraction.notes.footnotes.map((item) => ({ id: item.id, html: item.contentHtml })),
    endnotes: noteExtraction.notes.endnotes.map((item) => ({ id: item.id, html: item.contentHtml })),
  }
  const conversion = htmlToCanonicalDocument(html, equationExtraction.equations, importedNotes)
  const serialization = canonicalDocumentToHtml(conversion.document, conversion.imageResources)
  const mammothWarnings = mammothResult.messages.some((message) => message.type === 'warning' || message.type === 'error')
  return {
    html,
    equationExtraction,
    noteExtraction,
    conversion,
    serialization,
    warnings: equationExtraction.hasWarnings
      || noteExtraction.hasWarnings
      || mammothWarnings
      || conversion.hasWarnings
      || serialization.hasWarnings,
  }
}

function refAttributes(serializedHtml, type, noteId) {
  const pattern = new RegExp(`data-awv-note-reference="${type}" data-awv-note-id="${noteId}" data-awv-note-number="(\\d+)" data-awv-note-anchor="([^"]+)" data-awv-note-target="([^"]+)"`, 'g')
  return Array.from(serializedHtml.matchAll(pattern), (match) => ({
    number: Number(match[1]),
    anchor: match[2],
    target: match[3],
  }))
}

function noteNumbers(serializedHtml, type) {
  const sectionPattern = new RegExp(`data-awv-notes="${type}"`)
  assert.ok(sectionPattern.test(serializedHtml), `expected a rendered ${type} section`)
  const pattern = new RegExp(`data-awv-note="${type}" data-awv-note-type="${type}" data-awv-note-id="([^"]+)" data-awv-note-number="(\\d+)"`, 'g')
  return Array.from(serializedHtml.matchAll(pattern), (match) => ({ id: match[1], number: Number(match[2]) }))
}

function visibleText(content) {
  return content
    .map((block) => block.type === 'paragraph' || block.type === 'heading'
      ? block.content.map((node) => node.type === 'text' ? node.text : '').join('')
      : '')
    .join('')
}

// 1. A DOCX containing one genuine footnote.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('One footnote ')}${footnoteReference('1')}${textRun('.')}`),
    footnotes: [note('footnote', '1', [textRun('Single footnote content.')])],
  })
  const result = await processDocx(docx)
  assert.equal(result.noteExtraction.references.length, 1)
  assert.deepEqual(result.noteExtraction.notes.footnotes.map((item) => item.id), ['1'])
  assert.match(result.noteExtraction.notes.footnotes[0].contentHtml, /Single footnote content\./)
  assert.equal(result.noteExtraction.hasWarnings, false, 'separator entries are skipped silently')
  const bodyParagraph = result.conversion.document.content[0]
  assert.ok(bodyParagraph.content.some((node) => node.type === 'footnote-reference' && node.noteId === '1'))
  assert.equal(result.conversion.document.footnotes.length, 1)
  assert.equal(visibleText(result.conversion.document.footnotes[0].content), 'Single footnote content.')
  const ref = refAttributes(result.serialization.html, 'footnote', '1')[0]
  assert.deepEqual(ref, { number: 1, anchor: 'awv-footnote-ref-1-1', target: 'awv-footnote-note-1' })
  assert.match(result.serialization.html, /id="awv-footnote-note-1"/)
  assert.match(result.serialization.html, /href="#awv-footnote-ref-1-1"/, 'note backlink returns to the reference')
  assert.equal(result.warnings, false)
}

// 2. A DOCX containing multiple footnotes, formatting, and a note hyperlink.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('First')}${footnoteReference('1')}${textRun(' second')}${footnoteReference('2')}${textRun(' third')}${footnoteReference('3')}`),
    footnotes: [
      note('footnote', '1', [textRun('First note.')]),
      note('footnote', '2', [
        textRun('Bold', '<w:b/>'),
        textRun(' and '),
        textRun('italic', '<w:i/>'),
        textRun(' with '),
        '<w:hyperlink r:id="rId1"><w:r><w:t>Example link</w:t></w:r></w:hyperlink>',
      ]),
      note('footnote', '3', [textRun('Third note.')]),
    ],
    footnoteRelationships: [relationship('rId1', 'hyperlink', 'https://example.com/note', 'External')],
  })
  const result = await processDocx(docx)
  assert.deepEqual(result.noteExtraction.notes.footnotes.map((item) => item.id), ['1', '2', '3'])
  assert.match(result.noteExtraction.notes.footnotes[1].contentHtml, /<strong>Bold<\/strong>/)
  assert.match(result.noteExtraction.notes.footnotes[1].contentHtml, /<em>italic<\/em>/)
  assert.match(result.noteExtraction.notes.footnotes[1].contentHtml, /href="https:\/\/example\.com\/note"/)
  assert.deepEqual(noteNumbers(result.serialization.html, 'footnote'), [
    { id: '1', number: 1 },
    { id: '2', number: 2 },
    { id: '3', number: 3 },
  ])
  assert.match(result.serialization.html, /<strong>Bold<\/strong>/)
  assert.match(result.serialization.html, /<em>italic<\/em>/)
  assert.match(result.serialization.html, /href="https:\/\/example\.com\/note"/)
  assert.equal(result.warnings, false)
}

// 3. A DOCX containing one genuine endnote.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('Endnote body ')}${endnoteReference('2')}`),
    endnotes: [note('endnote', '2', [textRun('Single endnote content.')])],
  })
  const result = await processDocx(docx)
  assert.deepEqual(result.noteExtraction.references, [{ type: 'endnote', noteId: '2' }])
  assert.deepEqual(result.noteExtraction.notes.endnotes.map((item) => item.id), ['2'])
  assert.equal(result.noteExtraction.notes.footnotes.length, 0)
  const endnoteParagraph = result.conversion.document.content[0]
  assert.ok(endnoteParagraph.content.some((node) => node.type === 'endnote-reference' && node.noteId === '2'))
  assert.match(result.serialization.html, /data-awv-notes="endnote"/)
  const ref = refAttributes(result.serialization.html, 'endnote', '2')[0]
  assert.deepEqual(ref, { number: 1, anchor: 'awv-endnote-ref-2-1', target: 'awv-endnote-note-2' })
  assert.match(result.serialization.html, /id="awv-endnote-note-2"/)
  assert.match(result.serialization.html, /href="#awv-endnote-ref-2-1"/)
  assert.match(result.serialization.html, /Single endnote content\./)
  assert.equal(result.warnings, false)
}

// 4. A DOCX containing multiple endnotes with independent endnote numbering.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('Start')}${endnoteReference('10')}${textRun(' middle')}${endnoteReference('20')}${textRun(' end')}`),
    endnotes: [
      note('endnote', '10', [textRun('Endnote ten.')]),
      note('endnote', '20', [textRun('Endnote twenty.')]),
    ],
  })
  const result = await processDocx(docx)
  assert.deepEqual(result.noteExtraction.notes.endnotes.map((item) => item.id), ['10', '20'])
  assert.deepEqual(noteNumbers(result.serialization.html, 'endnote'), [
    { id: '10', number: 1 },
    { id: '20', number: 2 },
  ])
  assert.equal(refAttributes(result.serialization.html, 'endnote', '20')[0].number, 2)
  assert.match(result.serialization.html, /Endnote ten\.[\s\S]*Endnote twenty\./)
  assert.equal(result.warnings, false)
}

// 5. Arabic text with footnote references.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('نص عربي قبل الحاشية')}${footnoteReference('4')}${textRun(' ونص بعدها.')}`),
    footnotes: [note('footnote', '4', [textRun('حاشية عربية للتوضيح.')])],
  })
  const result = await processDocx(docx)
  assert.match(result.html, /نص عربي قبل الحاشية/)
  assert.equal(visibleText(result.conversion.document.footnotes[0].content), 'حاشية عربية للتوضيح.')
  assert.match(result.serialization.html, /نص عربي قبل الحاشية/)
  assert.match(result.serialization.html, /حاشية عربية للتوضيح\./)
  assert.match(result.serialization.html, /data-awv-notes="footnote"[^>]*dir="auto"/)
  assert.match(result.serialization.html, /<li class="document-note"[^>]*dir="auto"/)
  assert.equal(result.warnings, false)
}

// 6. English text with footnote references.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('English body text')}${footnoteReference('6')}${textRun(' continues here.')}`),
    footnotes: [note('footnote', '6', [textRun('English footnote text.')])],
  })
  const result = await processDocx(docx)
  assert.match(result.serialization.html, /English body text/)
  assert.match(result.serialization.html, /English footnote text\./)
  assert.equal(result.warnings, false)
}

// 7. Mixed Arabic and English note content.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('Mixed language note')}${footnoteReference('7')}`),
    footnotes: [note('footnote', '7', [
      textRun('هذا نص عربي '),
      textRun('and this is English', '<w:b/>'),
      textRun(' مع نص عربي إضافي.'),
    ])],
  })
  const result = await processDocx(docx)
  const noteHtml = result.noteExtraction.notes.footnotes[0].contentHtml
  assert.match(noteHtml, /هذا نص عربي/)
  assert.match(noteHtml, /and this is English/)
  assert.match(noteHtml, /مع نص عربي إضافي\./)
  assert.match(result.serialization.html, /هذا نص عربي/)
  assert.match(result.serialization.html, /<strong>and this is English<\/strong>/)
  const noteContent = result.conversion.document.footnotes[0].content
  assert.ok(noteContent.some((block) => block.type === 'paragraph' && block.content.some((node) =>
    node.type === 'text' && node.marks?.includes('bold'))))
  assert.equal(result.warnings, false)
}

// 8. Footnotes inside paragraphs containing equations, including OMML inside a footnote.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('Equation ')}${squaredOmml}${textRun(' has a footnote')}${footnoteReference('8')}${textRun('.')}`),
    footnotes: [note('footnote', '8', [
      textRun('Formula note '),
      squaredOmml,
      textRun(' with explanation.'),
    ])],
  })
  const result = await processDocx(docx)
  assert.deepEqual(Object.keys(result.equationExtraction.equations), ['eq-1', 'eq-2'])
  assert.equal(result.equationExtraction.equations['eq-1'].equation.source, '{x}^{2}')
  assert.equal(result.equationExtraction.equations['eq-2'].equation.source, '{x}^{2}')
  assert.match(result.noteExtraction.notes.footnotes[0].contentHtml, /data-awv-equation-id="eq-2"/)
  const body = result.conversion.document.content[0]
  assert.ok(body.content.some((node) => node.type === 'inline-equation'))
  assert.ok(body.content.some((node) => node.type === 'footnote-reference' && node.noteId === '8'))
  assert.ok(body.content.findIndex((node) => node.type === 'inline-equation') < body.content.findIndex((node) => node.type === 'footnote-reference'))
  const noteBlocks = result.conversion.document.footnotes[0].content
  assert.ok(noteBlocks.some((block) => block.type === 'paragraph' && block.content.some((node) => node.type === 'inline-equation')) ||
    noteBlocks.some((block) => block.type === 'equation'), 'equation inside note content remains represented in canonical blocks')
  assert.match(result.serialization.html, /data-awv-equation="inline" data-latex="\{x\}\^\{2\}"/)
  assert.equal(result.warnings, false)
}

// 9. Notes referenced from table content.
{
  const docx = await buildDocx({
    body: table(tableRow(
      `${tableCell(`${textRun('Table cell ')}${footnoteReference('9')}`)}${tableCell(textRun('Other cell'))}`,
    )),
    footnotes: [note('footnote', '9', [textRun('Footnote from a table cell.')])],
  })
  const result = await processDocx(docx)
  const canonicalTable = result.conversion.document.content[0]
  assert.equal(canonicalTable.type, 'table')
  assert.ok(canonicalTable.rows[0].cells[0].content[0].content.some((node) => node.type === 'footnote-reference' && node.noteId === '9'))
  assert.match(result.serialization.html, /<table[\s\S]*<sup class="document-note-reference"[\s\S]*<\/table>/)
  assert.match(result.serialization.html, /Footnote from a table cell\./)
  assert.match(result.serialization.html, /href="#awv-footnote-note-9"/)
  assert.equal(result.warnings, false)
}

// 10. Missing and invalid note references produce visible fallbacks and warnings.
{
  const docx = await buildDocx({
    body: paragraph(
      `${textRun('Missing ')}${footnoteReference('99')}${textRun(' invalid ')}<w:r><w:footnoteReference/></w:r>${textRun(' missing endnote ')}${endnoteReference('55')}`,
    ),
    includeFootnotes: true,
    footnotes: [],
  })
  const result = await processDocx(docx)
  assert.equal(result.noteExtraction.hasWarnings, true)
  assert.deepEqual(result.noteExtraction.references, [
    { type: 'footnote', noteId: '99' },
    { type: 'endnote', noteId: '55' },
  ])
  assert.match(result.html, /\[\?\]/, 'malformed reference without an id becomes visible fallback text')
  assert.ok(result.conversion.document.content[0].content.some((node) => node.type === 'footnote-reference' && node.noteId === '99'))
  assert.ok(result.conversion.document.content[0].content.some((node) => node.type === 'endnote-reference' && node.noteId === '55'))
  assert.match(result.serialization.html, /data-awv-note-missing="true"[^>]*>.*?\[\?\]/)
  assert.equal((result.serialization.html.match(/data-awv-note-missing="true"/g) ?? []).length, 2)
  assert.equal(result.serialization.hasWarnings, true)
  assert.equal(result.warnings, true)
}

// 11. Special separator and continuation-separator entries are skipped without becoming notes.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('Separator test')}${footnoteReference('1')}${endnoteReference('1')}`),
    footnotes: [note('footnote', '1', [textRun('Real footnote.')])],
    endnotes: [note('endnote', '1', [textRun('Real endnote.')])],
  })
  const result = await processDocx(docx)
  assert.deepEqual(result.noteExtraction.notes.footnotes.map((item) => item.id), ['1'])
  assert.deepEqual(result.noteExtraction.notes.endnotes.map((item) => item.id), ['1'])
  assert.ok(!result.serialization.html.includes('continuationSeparator'))
  assert.ok(!result.serialization.html.includes('separator'))
  assert.equal(result.warnings, false)
}

// 12. Unsupported note content produces a safe fallback and warning.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('Unsupported note ')}${footnoteReference('12')}`),
    footnotes: [note('footnote', '12', [
      '<w:r><w:object><w:pict><w:txbxContent><w:p><w:r><w:t>Embedded object text</w:t></w:r></w:p></w:txbxContent></w:pict></w:object></w:r>',
    ])],
  })
  const result = await processDocx(docx)
  assert.equal(result.noteExtraction.hasWarnings, true)
  assert.match(result.noteExtraction.notes.footnotes[0].contentHtml, /\[Unsupported note content\]/)
  assert.match(result.serialization.html, /\[Unsupported note content\]/)
  assert.equal(result.warnings, true)
}

// 13. Correct note ID mapping, ordering by first reference, repeated references, and unreferenced notes.
{
  const docx = await buildDocx({
    body: paragraph(
      `${textRun('First reference ')}${footnoteReference('5')}${textRun(' then ')}${footnoteReference('3')}${textRun(' repeat ')}${footnoteReference('5')}`,
    ),
    footnotes: [
      note('footnote', '7', [textRun('Unreferenced seven.')]),
      note('footnote', '3', [textRun('Note three.')]),
      note('footnote', '5', [textRun('Note five.')]),
    ],
  })
  const result = await processDocx(docx)
  assert.deepEqual(result.noteExtraction.references, [
    { type: 'footnote', noteId: '5' },
    { type: 'footnote', noteId: '3' },
    { type: 'footnote', noteId: '5' },
  ])
  assert.deepEqual(result.noteExtraction.notes.footnotes.map((item) => item.id), ['5', '3', '7'])
  assert.deepEqual(result.conversion.document.footnotes.map((item) => item.id), ['5', '3', '7'])
  assert.equal(visibleText(result.conversion.document.footnotes[0].content), 'Note five.')
  assert.equal(visibleText(result.conversion.document.footnotes[1].content), 'Note three.')
  assert.equal(visibleText(result.conversion.document.footnotes[2].content), 'Unreferenced seven.')
  const repeatedRefs = refAttributes(result.serialization.html, 'footnote', '5')
  assert.equal(repeatedRefs.length, 2, 'repeated references keep separate inline anchors')
  assert.deepEqual(repeatedRefs.map((item) => item.number), [1, 1], 'repeated references reuse the note number')
  assert.notEqual(repeatedRefs[0].anchor, repeatedRefs[1].anchor, 'repeated reference anchors are unique')
  assert.equal(repeatedRefs[0].target, 'awv-footnote-note-5')
  assert.equal(repeatedRefs[1].target, 'awv-footnote-note-5')
  assert.deepEqual(noteNumbers(result.serialization.html, 'footnote'), [
    { id: '5', number: 1 },
    { id: '3', number: 2 },
    { id: '7', number: 3 },
  ])
  assert.match(result.serialization.html, /href="#awv-footnote-ref-5-1"[^>]*>Footnote 1 ↑<\/a>/)
  assert.match(result.serialization.html, /Note five\.[\s\S]*Note three\.[\s\S]*Unreferenced seven\./)
  assert.equal(result.warnings, false)
}

// 14. Reference-to-note and note-to-reference fragment targets are unique and resolvable.
{
  const docx = await buildDocx({
    body: paragraph(`${textRun('Navigation ')}${footnoteReference('1')}${textRun(' and ')}${endnoteReference('1')}`),
    footnotes: [note('footnote', '1', [textRun('Linked footnote.')])],
    endnotes: [note('endnote', '1', [textRun('Linked endnote.')])],
  })
  const result = await processDocx(docx)
  const html = result.serialization.html
  const ids = Array.from(html.matchAll(/\sid="([^"]+)"/g), (match) => match[1])
  assert.equal(new Set(ids).size, ids.length, 'all serialized navigation IDs are unique')
  const fragmentTargets = Array.from(html.matchAll(/href="#([^"]+)"/g), (match) => match[1])
  assert.ok(fragmentTargets.length >= 4, 'reference and backlink fragments are present')
  for (const target of fragmentTargets) {
    assert.ok(ids.includes(target), `fragment target ${target} exists in the serialized document`)
  }
  assert.match(html, /href="#awv-footnote-note-1"/)
  assert.match(html, /href="#awv-footnote-ref-1-1"/)
  assert.match(html, /href="#awv-endnote-note-1"/)
  assert.match(html, /href="#awv-endnote-ref-1-1"/)
}

console.log('Phase 5 footnote and endnote checks passed: genuine DOCX packages covering single/multiple footnotes, single/multiple endnotes, Arabic, English, mixed-language notes, formatted note content, note hyperlinks, equations in paragraphs and notes, table cell references, missing/invalid references, separator entries, unsupported content fallback, ID mapping, ordering, repeated references, and reference/backlink navigation anchors.')
