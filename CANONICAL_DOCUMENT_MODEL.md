# Canonical Document Model

## Purpose

The canonical model is a format-neutral TypeScript representation of a document's logical content. It gives DOCX or other import adapters and renderers a shared contract without making Mammoth HTML or Tiptap JSON the application's document format. DOCX table content now passes through this model before read-only Tiptap rendering; the existing upload flow and non-table conversion source remain in place.

The model lives in `src/types/canonicalDocument.ts`, separate from `src/types/document.ts`, which continues to describe the current viewer status and error codes.

## Root and ordering

`CanonicalDocument` contains schema version `1`, a stable document ID, optional title metadata, BCP 47 language, direction (`rtl`, `ltr`, or `auto`), ordered top-level block content, and separate footnote/endnote collections.

Block, inline, list item, table row, and table cell arrays preserve their respective source order. A consumer should not sort them. Table cells also have a zero-based `columnIndex`, so column placement remains explicit when earlier cells span multiple columns.

```ts
const document: CanonicalDocument = {
  schemaVersion: 1,
  id: 'document-123',
  language: 'ar',
  direction: 'rtl',
  content: [
    { type: 'heading', level: 1, content: [{ type: 'text', text: 'عنوان' }] },
    { type: 'paragraph', content: [{ type: 'text', text: 'Text', language: 'en' }] },
  ],
  footnotes: [],
  endnotes: [],
}
```

## Blocks and inline content

`BlockContent` is a discriminated union of paragraph, heading, list, blockquote, table, image, and block equation. Container blocks hold ordered child blocks. Paragraphs/headings hold ordered `InlineContent`, which includes text runs, inline images, hyperlinks, inline equations, and footnote/endnote references.

Text formatting is represented by a list of marks on a text run (`bold`, `italic`, `underline`, `strikethrough`, `superscript`, `subscript`). This avoids wrapper objects for each formatting layer. Text runs can override language or direction for mixed Arabic/English passages. Blocks can also override document language/direction; omitted values inherit from the root.

## Tables

A table contains ordered rows, each with ordered cells. Each cell has a column index, a header flag, optional row/column spans, optional language/direction, and ordered block content. This captures structure and relationships without prescribing borders, sizing, or rendering behavior.

The Phase 2 DOCX adapter reads Mammoth's sanitized `<table>`, row, and cell output into these existing types. Mammoth's `colspan` is retained as `columnSpan`; its computed `rowspan` is retained as `rowSpan`; `columnIndex` accounts for spans already occupying earlier columns. Empty cells remain cells with empty canonical content. Nested Mammoth tables and list markup inside cells are represented recursively. The renderer emits safe table HTML from canonical nodes and parses it with local read-only Tiptap table nodes.

## Images and hyperlinks

Image nodes retain position as inline or block content and refer to image data through `resourceId`. The document composable owns a document-lifetime map of validated Mammoth data URIs; image bytes are not copied into the canonical model. Supported image data is restricted to base64 PNG, JPEG, GIF, and WebP data URIs with matching file signatures.

Hyperlinks are inline nodes with an `href` and ordered inline content, so linked text keeps position and bold/italic marks. HTTP, HTTPS, mailto, and fragment-only destinations are accepted. Serialized links open in a new tab with `rel="noopener noreferrer"`.

The installed Mammoth version is 1.13.1. Its DOCX reader maps `w:gridSpan` to horizontal `colspan` and computes vertical spans from `w:vMerge`; representative fixtures confirmed both in emitted HTML. Its reader does not inspect the legacy `w:hMerge` property, so that form of horizontal merge is not guaranteed. Mammoth also intentionally ignores table styling such as borders, and its output did not include `dir`/`lang` attributes for a fixture with `w:bidiVisual`; absent explicit output metadata, the model leaves language unknown (`und`) and uses automatic direction. Such omissions in the source conversion may not produce Mammoth warnings.

Table HTML is sanitized before canonical parsing. Only document text/heading/formatting tags, table section/row/cell tags, and list tags are retained; allowed attributes are `colspan`, `rowspan`, `dir`, `lang`, and ordered-list `start`. Unexpected table descendants/attributes, changed table/cell/text counts, and invalid spans set the existing localized conversion warning. Serialization then emits only canonical text, approved marks, blocks, tables, and span/direction/language attributes.

## Images

An image block has a stable `id`, MIME type, `resourceId`, optional alternative text and dimensions, and its position in the surrounding block array. The resource ID is resolved by an application-controlled resource store outside the canonical document. The model does not embed data, `Blob`, `File`, DOM objects, or browser URLs. A future adapter can map package media to controlled resource storage and assign IDs.

## Equations

Inline and block equations are distinct canonical nodes: `InlineEquation` appears in a paragraph's ordered inline array, while `EquationBlock` appears in the ordered block array. Both hold a `CanonicalEquationSource`.

Fully converted equations use `{ format: 'latex', source }`. LaTeX is a renderer-neutral mathematical source string, not HTML. If an OMML construct cannot be translated faithfully, the adapter retains `{ format: 'omml', source, fallbackLatex }`; the original Office Math XML stays available and the fallback is used for visible rendering. That path raises the document warning.

The DOCX adapter reads `word/document.xml` from the uploaded package, converts OMML structures into LaTeX where supported, and replaces each equation with a private ordered marker before Mammoth conversion. The markers pass through DOMPurify only as tightly validated `data-awv-equation-id` and `data-awv-display` attributes, then the HTML adapter replaces them with canonical math nodes. This preserves inline order, display boundaries, surrounding text, and equations in table cells without placing OMML or user HTML in the viewer.

The viewer serializes canonical nodes to controlled equation placeholders. Tiptap's read-only equation nodes render them with KaTeX configured with `trust: false`, bounded expansion and size, and no remote resources. Inline nodes stay in the text flow; block nodes get their own display line. Equation source length is capped at 10,000 characters before rendering.

The focused fixture `tests/fixtures/phase4-omml.xml` covers Arabic and English text around inline and display math, fractions, scripts, roots, summation, matrices, Greek symbols, and a table cell. `npm run test:equations` packages it as a small DOCX in memory and checks extraction order, placement markers, KaTeX output, and lossy conversion warnings. It is an XML fixture rather than a hand-authored Word document because the repository has no DOCX authoring tool.

## Footnotes and endnotes

The DOCX adapter extracts notes from `word/footnotes.xml` and `word/endnotes.xml` using package relationships rather than relying on Mammoth's default note output. It rewrites note references in `word/document.xml` to controlled line-preserving markers before Mammoth conversion, then builds a synthetic document per note part so note content keeps its own relationships, formatting, images, hyperlinks, and OMML equations. Equations are collected from the main document and note parts into one table before conversion. Separator, continuation-separator, and continuation-notice entries are skipped; malformed, duplicate, missing, or invalid references produce visible missing-note fallbacks and a document warning.

Canonical note references resolve against the separate `footnotes` and `endnotes` collections. Note numbering is independent per note type and follows first-reference order in the document; repeated references reuse the note number with unique reference anchors, and unreferenced definitions remain available after referenced ones. Unsupported note elements (`altChunk`, `object`, `pict`, and text-box content) are not silently dropped: they produce a warning and a safe `[Unsupported note content]` fallback where needed. Note-body HTML is sanitized before it enters the canonical model.

Serialization emits separate note sections with controlled markup: each note item has a stable target ID, a type label, a backlink to the first reference, and ordered canonical note content. Missing-note references serialize as visible `[?]` markers rather than dead links. Tiptap parses these sections through dedicated read-only note nodes with explicit parse priority so each note remains an independent item while retaining paragraphs, lists, tables, formatting, links, and equations inside its content. Reference-to-note and note-to-reference navigation uses in-viewer fragment scrolling.

This describes structural and semantic note support, not Microsoft Word page-layout fidelity. Exact page placement, floating note layouts, and pagination are outside the model. `npm run test:notes` builds genuine OOXML/DOCX packages covering single and multiple footnotes/endnotes, Arabic/English/mixed content, formatting, note hyperlinks, equations in body and notes, table-cell references, missing/invalid references, separator entries, unsupported-content fallbacks, ordering, repeated references, and resolvable navigation anchors.

## Independence and future adapters

## Phase 6 integrity checks

`tests/fixtures/phase6-comprehensive.docx` is a generated, genuine OOXML package covering mixed Arabic/English text, inline and display OMML, supported and unsupported equations, nested and merged tables, image parts, external and internal links, bookmarks, footnotes, endnotes, repeated references, and note content containing equations, tables, and images. `scripts/make-phase6-fixture.mjs` regenerates it.

`npm run test:integrity` runs the fixture through DOCX extraction, Mammoth conversion, DOMPurify, canonical conversion, controlled serialization, and canonical reparsing. It compares normalized semantic structure, including note/equation IDs and source, image resource mappings, link destinations, bookmark IDs, formatting, table spans, and reading order. The same script exercises invalid table spans, unsafe links, missing image and note references, and unknown canonical nodes to verify visible fallbacks and warnings.

Unsupported OMML is serialized with its original bounded XML source plus the visible LaTeX fallback so the canonical HTML round trip retains both the warning-worthy source and its readable representation. The XML is carried only as an escaped data attribute in controlled serialized markup; KaTeX renders only the fallback with trust disabled.

The model imports no Mammoth, DOMPurify, Vue, Tiptap, ProseMirror, or browser types. It uses plain interfaces, string/number values, arrays, and discriminated unions, so instances are JSON-serializable when they contain valid JSON values.

A conversion adapter reads sanitized Mammoth HTML into `CanonicalDocument`; `canonicalDocumentToHtml` then serializes the supported canonical subset for Tiptap. The model itself imports none of those libraries. Future adapters can use the same boundary while keeping format-specific parsing and renderer-specific schemas outside the model.

## Design decisions

- `schemaVersion: 1` is a literal version marker; future incompatible model changes can introduce an explicit migration/version strategy.
- The root has only a useful optional title rather than copying arbitrary source metadata.
- Node types are discriminated with `type`, and block and inline unions are separate so consumers can safely narrow by level and kind.
- Arrays carry reading order. Table column indices and spans preserve grid relationships without duplicating row indexes already represented by row order.
- Stable IDs are required for documents, images, and notes; equation IDs are optional. Reference nodes point to note IDs instead of duplicating note content.
- Image content stays outside the model behind controlled `resourceId` values, avoiding large embedded payloads and browser coupling.
- `language` uses a string for BCP 47 values rather than limiting the model to Arabic and English. `direction` is a small closed union.
- No extraction, HTML conversion, sanitization, schema validation, rendering, or UI state is included. Those responsibilities belong to adapters and application layers.

The last point describes the model module itself: it contains only types. The DOCX/HTML adapter and rendering extensions live in separate utility/component files and consume those types.
