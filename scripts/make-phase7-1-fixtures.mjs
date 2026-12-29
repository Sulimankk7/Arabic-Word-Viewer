import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'

const outDir = path.join(path.dirname(fileURLToPath(import.meta.url)), '..', 'tests', 'fixtures')
const wordNamespaces = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
].join(' ')
const officeRelationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const relNs = 'http://schemas.openxmlformats.org/package/2006/relationships'

function esc(value) {
  return String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}
function p(content) { return `<w:p>${content}</w:p>` }
function textRun(text) { return `<w:r><w:t xml:space="preserve">${esc(text)}</w:t></w:r>` }
function rel(id, suffix, target, mode) {
  return `<Relationship Id="${id}" Type="${officeRelationships}/${suffix}" Target="${esc(target)}"${mode ? ` TargetMode="${mode}"` : ''}/>`
}
function rels(items) {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${relNs}">${items.join('')}</Relationships>`
}
function drawingRun(relId, docPrId, name) {
  return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="457200" cy="457200"/><wp:docPr id="${docPrId}" name="${esc(name)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${esc(name)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
}

async function buildDocx({ body, documentRelationships, media = {} }) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>')
  zip.file('_rels/.rels', rels([rel('rId1', 'officeDocument', 'word/document.xml')]))
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${wordNamespaces}><w:body>${body}<w:sectPr/></w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', rels([rel('rIdStyles', 'styles', 'styles.xml'), ...documentRelationships]))
  zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${wordNamespaces}><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>`)
  for (const [name, bytes] of Object.entries(media)) zip.file(`word/media/${name}`, bytes)
  return zip.generateAsync({ type: 'nodebuffer' })
}

// Missing hyperlink relationship with surrounding readable content and a valid link.
{
  const body = [
    p(textRun('Before missing link relationship. ') + '<w:hyperlink r:id="rIdMissing"><w:r><w:t xml:space="preserve">readable link text</w:t></w:r></w:hyperlink>' + textRun(' After missing link relationship.')),
    p(textRun('Valid link: ') + '<w:hyperlink r:id="rIdValid"><w:r><w:t xml:space="preserve">valid example link</w:t></w:r></w:hyperlink>' + textRun('.')),
  ].join('')
  const buffer = await buildDocx({
    body,
    documentRelationships: [rel('rIdValid', 'hyperlink', 'https://example.com/valid', 'External')],
  })
  fs.writeFileSync(path.join(outDir, 'phase7-1-missing-hyperlink-relationship.docx'), buffer)
}

// Image relationship exists, but its media target file is missing.
{
  const body = p(
    textRun('Before missing image target. ') +
    drawingRun('rIdImageMissingTarget', 1, 'missing-target.png') +
    textRun(' After missing image target.'),
  )
  const buffer = await buildDocx({
    body,
    documentRelationships: [rel('rIdImageMissingTarget', 'image', 'media/missing-target.png')],
  })
  fs.writeFileSync(path.join(outDir, 'phase7-1-missing-image-target.docx'), buffer)
}

console.log('Phase 7.1 relationship fixtures generated in', outDir)
