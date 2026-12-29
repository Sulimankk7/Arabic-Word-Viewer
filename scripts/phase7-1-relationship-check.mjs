import assert from 'node:assert/strict'
import fs from 'node:fs'
import { JSDOM } from 'jsdom'

const dom = new JSDOM('<!doctype html><html><body></body></html>')
Object.assign(globalThis, {
  window: dom.window,
  document: dom.window.document,
  DOMParser: dom.window.DOMParser,
  XMLSerializer: dom.window.XMLSerializer,
  Node: dom.window.Node,
  Element: dom.window.Element,
  HTMLElement: dom.window.HTMLElement,
  HTMLAnchorElement: dom.window.HTMLAnchorElement,
  NodeFilter: dom.window.NodeFilter,
})

const { convertDocxToHtml } = await import('../src/utils/docxConverter.ts')
const { sanitizeDocxHtmlWithWarnings } = await import('../src/utils/htmlSanitizer.ts')
const { htmlToCanonicalDocument, canonicalDocumentToHtml } = await import('../src/utils/canonicalDocumentAdapter.ts')

function readFixture(name) {
  const buffer = fs.readFileSync(new URL(`../tests/fixtures/${name}`, import.meta.url))
  return buffer.buffer.slice(buffer.byteOffset, buffer.byteOffset + buffer.byteLength)
}

function normalizeDocument(document) {
  const normalized = JSON.parse(JSON.stringify(document))
  delete normalized.id
  return normalized
}

function inlineTexts(paragraph) {
  return (paragraph?.content ?? []).map((node) => node.type === 'text' ? node.text : `[${node.type}]`)
}

// 1. Original Phase 7 G2 fixture: drawing points to a missing image relationship.
{
  const conversion = await convertDocxToHtml(readFixture('phase7-1-missing-image-relationship.docx'))
  assert.equal(conversion.hasWarnings, true, 'missing image relationship produces a conversion warning')
  assert.match(conversion.html, /data-awv-missing-image="true"/)
  assert.ok(!conversion.html.includes('rIdImageMissing'))
  assert.ok(!/<img(?![^>]*data-awv-missing-image)[^>]*>/.test(conversion.html), 'no broken or fabricated image source is emitted')
  assert.ok(conversion.html.indexOf('Text before broken image reference.') < conversion.html.indexOf('data-awv-missing-image="true"'))
  assert.ok(conversion.html.indexOf('data-awv-missing-image="true"') < conversion.html.indexOf('Text after broken image reference.'))

  const sanitized = sanitizeDocxHtmlWithWarnings(conversion.html)
  assert.equal(sanitized.hasTableWarnings, false, 'controlled missing-image fallback is not treated as unsupported sanitizer markup')
  assert.match(sanitized.html, /<img data-awv-missing-image="true" alt="Image unavailable">/)
  assert.ok(!sanitized.html.includes('src='))

  const canonical = htmlToCanonicalDocument(sanitized.html, conversion.equations, {})
  assert.equal(canonical.hasWarnings, true, 'canonical parsing retains the missing-resource warning')
  const paragraph = canonical.document.content.find((block) => block.type === 'paragraph' && block.content.some((node) => node.type === 'inline-image'))
  assert.ok(paragraph, 'missing image remains represented in canonical content')
  assert.deepEqual(inlineTexts(paragraph), [
    'Text before broken image reference. ',
    '[inline-image]',
    ' Text after broken image reference.',
  ])
  const missingImage = paragraph.content.find((node) => node.type === 'inline-image')
  assert.match(missingImage.resourceId, /^missing-image-\d+$/)
  assert.equal(canonical.imageResources[missingImage.resourceId], undefined, 'no broken image resource is fabricated')
  assert.equal(Object.keys(canonical.imageResources).length, 0)

  const serialization = canonicalDocumentToHtml(canonical.document, canonical.imageResources)
  assert.equal(serialization.hasWarnings, true, 'serialization warns about the missing image resource')
  assert.match(serialization.html, /<span class="document-image-fallback">\[Image unavailable\]<\/span>/)
  assert.ok(!serialization.html.includes('<img'))
  assert.ok(!serialization.html.includes('rIdImageMissing'))
  assert.ok(serialization.html.indexOf('Text before broken image reference.') < serialization.html.indexOf('[Image unavailable]'))
  assert.ok(serialization.html.indexOf('[Image unavailable]') < serialization.html.indexOf('Text after broken image reference.'))

  const reparsed = htmlToCanonicalDocument(serialization.html)
  assert.equal(reparsed.hasWarnings, true, 'reparse retains the fallback warning')
  assert.deepEqual(normalizeDocument(reparsed.document), normalizeDocument(canonical.document), 'canonical round trip preserves the missing-image fallback')
  const reserialization = canonicalDocumentToHtml(reparsed.document, reparsed.imageResources)
  assert.equal(reserialization.hasWarnings, true)
  assert.equal(reserialization.html, serialization.html, 'serialized missing-image fallback is stable across round trips')
}

// 2. Relationship exists but its media target file is missing.
{
  const conversion = await convertDocxToHtml(readFixture('phase7-1-missing-image-target.docx'))
  assert.equal(conversion.hasWarnings, true)
  assert.ok(!conversion.html.includes('rIdImageMissingTarget'))
  assert.match(conversion.html, /data-awv-missing-image="true"/)
  assert.ok(conversion.html.indexOf('Before missing image target.') < conversion.html.indexOf('data-awv-missing-image="true"'))
  assert.ok(conversion.html.indexOf('data-awv-missing-image="true"') < conversion.html.indexOf('After missing image target.'))
  const sanitized = sanitizeDocxHtmlWithWarnings(conversion.html)
  assert.equal(sanitized.hasTableWarnings, false)
  const canonical = htmlToCanonicalDocument(sanitized.html, conversion.equations, {})
  assert.equal(canonical.hasWarnings, true)
  const serialization = canonicalDocumentToHtml(canonical.document, canonical.imageResources)
  assert.equal(serialization.hasWarnings, true)
  assert.match(serialization.html, /Before missing image target\. <span class="document-image-fallback">\[Image unavailable\]<\/span> After missing image target\./)
  const roundTrip = htmlToCanonicalDocument(serialization.html)
  assert.equal(roundTrip.hasWarnings, true)
  assert.equal(canonicalDocumentToHtml(roundTrip.document, roundTrip.imageResources).html, serialization.html)
}

// 3. Hyperlink points to a missing relationship: preserve text, do not fabricate href.
{
  const conversion = await convertDocxToHtml(readFixture('phase7-1-missing-hyperlink-relationship.docx'))
  assert.equal(conversion.hasWarnings, true, 'missing hyperlink relationship produces a conversion warning')
  assert.ok(!conversion.html.includes('rIdMissing'))
  assert.match(conversion.html, /Before missing link relationship\.\s*readable link text\s*After missing link relationship\./)
  assert.match(conversion.html, /<a href="https:\/\/example\.com\/valid"[^>]*>valid example link<\/a>/)
  assert.ok(!/<a[^>]*>readable link text<\/a>/.test(conversion.html), 'missing hyperlink is not emitted as a fabricated link')

  const sanitized = sanitizeDocxHtmlWithWarnings(conversion.html)
  assert.equal(sanitized.hasTableWarnings, false, 'unwrapped readable link text sanitizes cleanly')
  const canonical = htmlToCanonicalDocument(sanitized.html, conversion.equations, {})
  assert.equal(canonical.hasWarnings, false)
  const firstParagraph = canonical.document.content[0]
  assert.equal(firstParagraph.content.some((node) => node.type === 'hyperlink'), false)
  assert.equal(firstParagraph.content.map((node) => node.type === 'text' ? node.text : '').join('').includes('readable link text'), true)
  const links = canonical.document.content.flatMap((block) => block.type === 'paragraph' ? block.content : [])
    .filter((node) => node.type === 'hyperlink')
  assert.deepEqual(links.map((link) => link.href), ['https://example.com/valid'], 'valid hyperlinks remain unaffected')

  const serialization = canonicalDocumentToHtml(canonical.document, canonical.imageResources)
  assert.equal(serialization.hasWarnings, false)
  assert.match(serialization.html, /Before missing link relationship\. readable link text After missing link relationship\./)
  assert.ok(!serialization.html.includes('rIdMissing'))
  assert.match(serialization.html, /<a href="https:\/\/example\.com\/valid" target="_blank" rel="noopener noreferrer">valid example link<\/a>/)
  const reparsed = htmlToCanonicalDocument(serialization.html)
  assert.deepEqual(normalizeDocument(reparsed.document), normalizeDocument(canonical.document))
}

// 4. Valid images, equations, notes, links, tables and bookmarks remain intact.
{
  const conversion = await convertDocxToHtml(readFixture('phase6-comprehensive.docx'))
  assert.equal(conversion.hasWarnings, true, 'existing intentional fallback warnings remain present')
  const sanitized = sanitizeDocxHtmlWithWarnings(conversion.html)
  assert.equal(sanitized.hasTableWarnings, false)
  const canonical = htmlToCanonicalDocument(sanitized.html, conversion.equations, {
    footnotes: conversion.notes.footnotes.map((note) => ({ id: note.id, html: sanitizeDocxHtmlWithWarnings(note.contentHtml).html })),
    endnotes: conversion.notes.endnotes.map((note) => ({ id: note.id, html: sanitizeDocxHtmlWithWarnings(note.contentHtml).html })),
  })
  assert.equal(canonical.hasWarnings, false)
  assert.equal(Object.keys(conversion.equations).length, 8)
  assert.equal(canonical.document.footnotes.length, 4)
  assert.equal(canonical.document.endnotes.length, 2)
  assert.equal(Object.keys(canonical.imageResources).length, 3)
  for (const resource of Object.values(canonical.imageResources)) assert.match(resource, /^data:image\/png;base64,/)
  const serialization = canonicalDocumentToHtml(canonical.document, canonical.imageResources)
  assert.equal((serialization.html.match(/<img src="data:image\/png;base64,/g) ?? []).length, 3, 'valid images survive unchanged')
  assert.ok(!serialization.html.includes('data-awv-missing-image'))
  assert.ok(!serialization.html.includes('document-image-fallback'))
  assert.ok(!serialization.html.includes('document-equation-fallback'))
  assert.equal((serialization.html.match(/data-awv-note-missing="true"/g) ?? []).length, 0)
  assert.equal((serialization.html.match(/class="document-note"/g) ?? []).length, 6)
}

// 5. Unrecoverable/non-DOCX input still rejects rather than being treated as a successful conversion.
{
  await assert.rejects(() => convertDocxToHtml(new Uint8Array([1, 2, 3, 4]).buffer))
}

console.log('Phase 7.1 relationship robustness checks passed: missing image relationship, missing image target, missing hyperlink relationship, canonical fallback/warning round trips, valid-image preservation, and regression checks on the comprehensive fixture.')
