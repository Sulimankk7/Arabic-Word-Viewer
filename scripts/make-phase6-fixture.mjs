import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'

const outPath = path.join(path.dirname(fileURLToPath(import.meta.url)), '..', 'tests', 'fixtures', 'phase6-comprehensive.docx')

const wordNamespaces = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
].join(' ')

const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const relNs = 'http://schemas.openxmlformats.org/package/2006/relationships'

function esc(value) {
  return String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}
function textRun(text, rPr = '') {
  return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>`
}
function p(content, pPr = '') {
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${content}</w:p>`
}
function heading(level, content) {
  return p(content, `<w:pStyle w:val="Heading${level}"/>`)
}
function footnoteRef(id) {
  return `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
}
function endnoteRef(id) {
  return `<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="${id}"/></w:r>`
}
function externalLink(relId, text) {
  return `<w:hyperlink r:id="${relId}">${textRun(text)}</w:hyperlink>`
}
function internalLink(anchor, text) {
  return `<w:hyperlink w:anchor="${anchor}">${textRun(text)}</w:hyperlink>`
}
function bookmark(id, name, content) {
  return `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${content}<w:bookmarkEnd w:id="${id}"/>`
}
function note(kind, id, blocks) {
  const marker = kind === 'footnote' ? '<w:footnoteRef/>' : '<w:endnoteRef/>'
  const first = `<w:r><w:rPr><w:rStyle w:val="${kind === 'footnote' ? 'FootnoteReference' : 'EndnoteReference'}"/></w:rPr>${marker}</w:r>`
  const [firstBlock, ...rest] = blocks
  return `<w:${kind} w:id="${id}">${firstBlock.replace('<w:p>', `<w:p>${first}`)}${rest.join('')}</w:${kind}>`
}
function table(rowsXml) {
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>${rowsXml}</w:tbl>`
}
function row(cellsXml, header = false) {
  return `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cellsXml}</w:tr>`
}
function cell(content, tcPr = '') {
  return `<w:tc><w:tcPr><w:tcW w:w="2200" w:type="dxa"/>${tcPr}</w:tcPr>${content}</w:tc>`
}
function gridSpan(span) { return `<w:gridSpan w:val="${span}"/>` }
function verticalMerge(value) { return `<w:vMerge w:val="${value}"/>` }

const inlineEquation = '<m:oMath><m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub></m:oMath>'
const fractionRadicalEquation = '<m:oMathPara><m:oMath><m:f><m:num><m:r><m:t>1</m:t></m:r></m:num><m:den><m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e><m:r><m:t>x</m:t></m:r></m:e></m:rad></m:den></m:f><m:r><m:t> + </m:t></m:r><m:sSup><m:e><m:r><m:t>y</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></m:oMathPara>'
const matrixEquation = '<m:oMathPara><m:oMath><m:d><m:dPr><m:begChr m:val="["/><m:endChr m:val="]"/></m:dPr><m:e><m:m><m:mr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:mr><m:mr><m:e><m:r><m:t>c</m:t></m:r></m:e><m:e><m:r><m:t>d</m:t></m:r></m:e></m:mr></m:m></m:e></m:d></m:oMath></m:oMathPara>'
const unsupportedEquation = '<m:oMath><m:unknown><m:r><m:t>α kept</m:t></m:r></m:unknown></m:oMath>'
const cellEquation = '<m:oMath><m:r><m:t>a</m:t></m:r><m:r><m:t>+</m:t></m:r><m:r><m:t>b</m:t></m:r></m:oMath>'

const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAusB9Y9Z0uQAAAAASUVORK5CYII=', 'base64')
function drawingRun(docPrId = 1) {
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="457200"/><wp:docPr id="${docPrId}" name="Pixel image"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="pixel.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
}

const nestedTable = table(row(
  `${cell(p(textRun('Nested A')))}${cell(p(textRun('Nested B')))}`,
))

const complexTable = table([
  row(
    `${cell(p(textRun('Feature')), gridSpan(2))}${cell(p(textRun('Details')))}`,
    true,
  ),
  row(
    `${cell(p(textRun('Merged across rows')), verticalMerge('restart'))}${cell(p(`${textRun('Cell with equation ')}${cellEquation}${textRun(' and note')}${footnoteRef('2')}`))}${cell(p(textRun('Nested table:')) + nestedTable)}`,
  ),
  row(
    `${cell(p(''), verticalMerge('continue'))}${cell(p(textRun('Footer cell '), '<w:b/>') + `${footnoteRef('3')}`)}${cell(p(`${textRun('Cell display math:')}`) + `<m:oMathPara><m:oMath><m:r><m:t>E</m:t></m:r><m:r><m:t>=</m:t></m:r><m:sSup><m:e><m:r><m:t>mc</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></m:oMathPara>`)}`,
  ),
].join(''))

const body = [
  heading(1, bookmark(42, 'phase6_target', textRun('Phase 6 — مستند شامل / Comprehensive Fixture'))),
  p(textRun('فقرة عربية كاملة لاختبار النص العربي من اليمين إلى اليسار داخل المستند.'), '<w:bidi/>'),
  p(
    textRun('English paragraph with ') +
    textRun('bold', '<w:b/>') + textRun(', ') +
    textRun('italic', '<w:i/>') + textRun(', ') +
    textRun('underline', '<w:u w:val="single"/>') + textRun(', ') +
    textRun('strike', '<w:strike/>') + textRun(', x') +
    textRun('2', '<w:vertAlign w:val="superscript"/>') + textRun(' and H') +
    textRun('2', '<w:vertAlign w:val="subscript"/>') + textRun(' with mixed ') +
    textRun('نص عربي') + textRun('.'),
  ),
  p(
    textRun('Links: ') + externalLink('rIdLink', 'Example external') +
    textRun(', internal ') + internalLink('phase6_target', 'jump to heading') +
    textRun(', footnote one') + footnoteRef('1') +
    textRun(' repeated') + footnoteRef('1') +
    textRun(', endnote one') + endnoteRef('1') + textRun('.'),
  ),
  p(textRun('Inline equation: ') + inlineEquation + textRun(' followed by English and عربي.')),
  p(fractionRadicalEquation),
  p(matrixEquation),
  p(textRun('Unsupported equation fallback: ') + unsupportedEquation),
  heading(2, textRun('Table, image and mixed content')),
  complexTable,
  p(textRun('Inline image: ') + drawingRun(1) + textRun(' beside text.')),
  p(drawingRun(2)),
  p(
    textRun('More notes: second endnote') + endnoteRef('2') +
    textRun(' repeated') + endnoteRef('2') +
    textRun(', and unsupported note fallback') + footnoteRef('4') + textRun('.'),
  ),
].join('')

const footnotes = [
  note('footnote', '1', [
    p(textRun('Footnote one with ') + textRun('bold', '<w:b/>') + textRun(' and ') + textRun('italic', '<w:i/>') + textRun(', Arabic: ') + textRun('حاشية عربية') + textRun(', ' ) + externalLink('rIdNoteLink', 'note link') + textRun('.')),
  ]),
  note('footnote', '2', [
    p(textRun('حاشية مختلطة مع English text and ') + inlineEquation + textRun(' ثم نص عربي.')),
  ]),
  note('footnote', '3', [
    p(textRun('Footnote with table and image:')),
    table(row(`${cell(p(textRun('Note table A')))}${cell(p(textRun('Note table B')))}`)),
    p(drawingRun(3)),
  ]),
  note('footnote', '4', [
    '<w:r><w:object><w:pict><w:txbxContent><w:p><w:r><w:t>Embedded object text</w:t></w:r></w:p></w:txbxContent></w:pict></w:object></w:r>',
  ]),
]

const endnotes = [
  note('endnote', '1', [
    p(textRun('نهاية مع ') + textRun('English endnote', '<w:b/>') + textRun(' ونص عربي.')),
  ]),
  note('endnote', '2', [
    p(textRun('Endnote two with ') + inlineEquation + textRun(' and ' ) + textRun('strike', '<w:strike/>') + textRun('.')),
  ]),
]

function partXml(name, notes) {
  const separators = `<w:${name} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${name}><w:${name} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${name}>`
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${name}s ${wordNamespaces}>${separators}${notes.join('')}</w:${name}s>`
}
function rel(id, suffix, target, mode) {
  return `<Relationship Id="${id}" Type="${officeRelationships}/${suffix}" Target="${esc(target)}"${mode ? ` TargetMode="${mode}"` : ''}/>`
}
function rels(items) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${relNs}">${items.join('')}</Relationships>`
}

const zip = new JSZip()
zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/></Types>`)
zip.file('_rels/.rels', rels([rel('rId1', 'officeDocument', 'word/document.xml')]))
zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${wordNamespaces}><w:body>${body}<w:sectPr/></w:body></w:document>`)
zip.file('word/_rels/document.xml.rels', rels([
  rel('rIdStyles', 'styles', 'styles.xml'),
  rel('rIdFootnotes', 'footnotes', 'footnotes.xml'),
  rel('rIdEndnotes', 'endnotes', 'endnotes.xml'),
  rel('rIdLink', 'hyperlink', 'https://example.com/phase6', 'External'),
  rel('rIdImage', 'image', 'media/image1.png'),
]))
zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${wordNamespaces}>` +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/></w:style>' +
  '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="EndnoteText"><w:name w:val="endnote text"/></w:style>' +
  '<w:style w:type="character" w:styleId="EndnoteReference"><w:name w:val="endnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
  '</w:styles>')
zip.file('word/footnotes.xml', partXml('footnote', footnotes))
zip.file('word/_rels/footnotes.xml.rels', rels([
  rel('rIdNoteLink', 'hyperlink', 'https://example.com/note-link', 'External'),
  rel('rIdImage', 'image', 'media/image1.png'),
]))
zip.file('word/endnotes.xml', partXml('endnote', endnotes))
zip.file('word/media/image1.png', png)

fs.mkdirSync(path.dirname(outPath), { recursive: true })
fs.writeFileSync(outPath, await zip.generateAsync({ type: 'nodebuffer' }))
console.log(outPath)
