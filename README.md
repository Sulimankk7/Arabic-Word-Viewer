# Arabic Word Viewer

Arabic Word Viewer is a browser-based, read-only viewer for Microsoft Word (`.docx`) documents, focused on Arabic and mixed Arabic/English content. It preserves supported document structure and formatting, applies paragraph-level RTL/LTR direction and alignment, and renders the result in a safe, sanitized, client-side viewer.

**Repository:** https://github.com/Sulimankk7/Arabic-Word-Viewer

## 1. Project Overview

- Opens `.docx` files selected locally or downloaded from a public HTTP(S) URL.
- Focuses on readable Arabic RTL and English LTR rendering, including mixed-direction documents.
- Performs document validation and conversion entirely in the browser.
- Does not edit, save, export, or accept/reject Track Changes revisions.
- Does not require a backend service, account, or database.

Document content and converted content are kept in browser memory. Only interface preferences (language, theme, layout, split ratio) are stored in `localStorage`.

## 2. Main Features

### Upload and URL loading

- Local `.docx` file picker.
- Drag and drop.
- File replacement and file removal.
- Validation of extension, MIME type (when reported), empty files, ZIP signature, and the 25 MB maximum size.
- Safe rejection of invalid or corrupted files with localized messages.
- Public HTTP(S) URL loading with validation of protocols, private/local/reserved addresses, redirects, response size, and file signature.
- The same validation, conversion, sanitization, CanonicalDocument, and Tiptap pipeline for local and URL documents.
- Duplicate/concurrent request protection while loading or reading.

### Document content

- Paragraphs and headings H1–H6.
- Bold, italic, underline, strikethrough, superscript, and subscript.
- Lists (bulleted, numbered, nested).
- Tables, header cells, row/column spans, nested tables, and multi-paragraph cells.
- Inline and block images using validated data URIs.
- Hyperlinks, email links, internal bookmarks, and fragment navigation.
- Inline and display OMML equations rendered with KaTeX in isolated LTR presentation.
- Footnotes and endnotes rendered as structured navigation sections with references and backlinks.
- Read-only Track Changes visualization for insertions, deletions, move-from, and move-to revisions with author/date tooltips.
- Warnings for unsupported or omitted document content, missing relationships, and malformed fallbacks.

### Direction and alignment

- Paragraph-level RTL/LTR direction from Word OOXML metadata, resolved paragraph styles/defaults, or Unicode first-strong-character fallback.
- Independent paragraph alignment support for `left`, `right`, `center`, `justify`, `start`, and `end`.
- Mixed-direction paragraphs, lists, table cells, notes, headings, and equations.
- Direction-balanced list markers.
- Inline equations and note references remain isolated LTR where required.

### Interface and preferences

- Arabic and English interface with RTL/LTR switching.
- Light and dark themes.
- Stacked and split document layouts.
- Resizable split panels at desktop widths with persisted ratio.
- Responsive layout for desktop, tablet, and narrow/mobile viewports.
- Empty, loading, error, warning, and ready document states.

## 3. Technology Stack

| Technology | Purpose |
|---|---|
| Vue 3 | Application UI and reactive state |
| TypeScript | Type-safe source code |
| Vite | Development server and production build |
| Mammoth.js | DOCX-to-HTML conversion |
| JSZip | Reading and preprocessing OOXML package parts |
| DOMPurify | HTML sanitization and attribute allowlisting |
| Tiptap / ProseMirror | Read-only structured document rendering |
| KaTeX | Mathematical equation rendering |
| `@tiptap/starter-kit`, `@tiptap/vue-3` | Tiptap editor integration |
| JSDOM | Automated test DOM environment |
| `vue-tsc` | Vue/TypeScript type checking |

## 4. Architecture

The actual client-side pipeline is:

```text
Local DOCX file / Public URL
        ↓
File validation and local read/download
        ↓
OOXML preprocessing (JSZip)
  - Track Changes extraction and rendering preparation
  - Direction/alignment extraction and resolution
  - Temporary direction correlation markers
  - Relationship repair
  - OMML equation extraction
  - Footnote / endnote extraction
        ↓
Mammoth conversion to HTML
        ↓
Internal marker replacement and direction-marker removal
        ↓
DOMPurify sanitization with controlled allowlist
        ↓
CanonicalDocument construction
  - Direction and alignment
  - Tables, lists, notes, equations, links, bookmarks
  - Formatting marks and Track Changes nodes
        ↓
Controlled HTML serialization
        ↓
Tiptap read-only extensions
        ↓
Browser DOM rendering + KaTeX math rendering
```

Key modules:

- `src/utils/docxConverter.ts`: orchestrates the conversion stages.
- `src/utils/docxDirectionExtraction.ts` and `src/utils/docxDirectionResolver.ts`: OOXML direction/alignment extraction and inheritance resolution.
- `src/utils/docxDirectionMarkers.ts`: collision-resistant correlation markers and safe cleanup.
- `src/utils/docxTrackChangesExtraction.ts` and `src/utils/docxTrackChangesRendering.ts`: revision extraction and read-only preparation.
- `src/utils/docxEquationExtraction.ts` and `src/utils/ommlConverter.ts`: OMML extraction and LaTeX conversion.
- `src/utils/docxNoteExtraction.ts`: footnote/endnote extraction.
- `src/utils/docxRelationshipRepair.ts`: missing image/link relationship handling.
- `src/utils/htmlSanitizer.ts`: DOMPurify allowlist, direction/alignment attributes, and content warning checks.
- `src/utils/canonicalDocumentAdapter.ts`: HTML ↔ CanonicalDocument parsing and serialization.
- `src/components/document/DocumentViewer.vue`: Tiptap setup, read-only rendering, and viewer styling.

## 5. Project Structure

```text
Arabic-Word-Viewer-main/
├── public/
│   └── favicon.svg
├── sample_word_folder/
│   └── Arabic_Word_Viewer_Test_Document.docx
├── scripts/
│   ├── make-direction-fixtures.mjs
│   ├── make-direction-integration-fixtures.mjs
│   ├── make-phase3-fixtures.mjs
│   ├── make-phase6-fixture.mjs
│   ├── make-phase7-1-fixtures.mjs
│   ├── make-track-changes-fixtures.mjs
│   ├── phase1-direction-check.mjs
│   ├── phase2-direction-integration-check.mjs
│   ├── phase2-1-direction-marker-regression-check.mjs
│   ├── phase3-direction-rendering-check.mjs
│   ├── phase3-track-changes-render-check.mjs
│   ├── phase4-equation-check.mjs
│   ├── phase5-note-check.mjs
│   ├── phase6-integrity-check.mjs
│   ├── phase7-1-relationship-check.mjs
│   ├── track-changes-check.mjs
│   └── url-*.mjs
├── tests/
│   └── fixtures/           # genuine DOCX/XML test fixtures
├── QA/
│   ├── Phase7/             # earlier Word/reference QA assets
│   ├── Phase7.1/
│   └── Final/              # final QA report and browser screenshots
├── src/
│   ├── components/
│   │   ├── document/       # DocumentViewer, Tiptap extensions, equation view
│   │   ├── layout/         # AppHeader, SettingsMenu
│   │   ├── ui/             # BaseButton, StatusMessage
│   │   └── upload/         # FileUploadArea
│   ├── composables/        # file upload, document state, locale, theme, layout
│   ├── constants/          # file constants
│   ├── styles/             # tokens, themes, typography, global styles
│   ├── types/              # canonical document, direction, file, UI, Track Changes
│   ├── utils/              # OOXML processing, sanitizer, canonical adapter, URL security
│   ├── App.vue
│   └── main.ts
├── DESIGN_SYSTEM.md
├── README.md
├── index.html
├── package.json
├── package-lock.json
├── vite.config.ts
└── tsconfig*.json
```

## 6. Installation and Setup

Recommended Node.js: **20.19+ or 22.12+** (Vite 7 requirement). The final QA run used Node.js **24.17.0**.

```bash
npm install
npm run dev
```

Open the local URL printed by Vite, normally:

```text
http://localhost:5173/
```

## 7. Available Scripts

| Command | Description |
|---|---|
| `npm run dev` | Start Vite development server |
| `npm run type-check` | Run Vue/TypeScript checking |
| `npm run build` | Type-check and create production build in `dist/` |
| `npm run test:direction-extraction` | OOXML direction/alignment extraction tests |
| `npm run test:direction-integration` | Direction resolver, correlation, and CanonicalDocument integration tests |
| `npm run test:direction-marker-regression` | Direction marker cleanup and leakage regression tests |
| `npm run test:direction-rendering` | Tiptap direction/alignment rendering tests |
| `npm run test:track-changes` | Track Changes extraction and rendering-integration tests |
| `npm run test:phase3` | Complex Track Changes rendering checks |
| `npm run test:relationships` | Missing image/link relationship robustness tests |
| `npm run test:integrity` | CanonicalDocument/sanitizer integrity and regression checks |
| `npm run test:notes` | Footnote and endnote extraction/navigation tests |
| `npm run test:equations` | OMML extraction, KaTeX, and LTR isolation tests |
| `npm run test:url-loading` | URL validation, download integration, and upload regression tests |
| `npm run test:url-security` | Private/reserved host, redirect, and URL security tests |

Fixture generator scripts are also available as `npm run fixture:phase1-direction`, `fixture:phase2-direction`, `fixture:phase3`, `fixture:phase6`, `fixture:phase7-1`, and `fixture:track-changes`.

## 8. Usage

1. **Upload a local file:** choose “Choose a file” / “أو اختر ملفاً” or drag a `.docx` file into the upload area.
2. **Load from URL:** enter a public HTTP(S) `.docx` URL and activate “Load from URL” / “فتح من رابط”.
3. **Replace/remove:** use “Replace file” to choose another document or “Remove file” to clear the current document.
4. **Language:** open Settings and choose Arabic or English. Interface direction switches between RTL and LTR.
5. **Theme:** open Settings and choose Light Mode or Dark Mode.
6. **Layout:** choose Stacked Layout or Split View. At desktop widths, drag the divider or use Left/Right arrow keys to resize the split panel.
7. **View content:** the document is read-only. Scroll the viewer; interact with bookmarks, links, note references, and revision tooltips where available.

## 9. Limitations

- No DOCX editing, saving, export, or round-trip writing.
- No accept/reject workflow for Track Changes; revisions are visualized read-only.
- No exact Microsoft Word pagination, page breaks, headers/footers, or page-layout simulation.
- Notes render as structured sections below the document rather than at exact Word page bottoms.
- Complex OOXML features may be simplified, omitted, or rendered with warnings/fallbacks.
- Paragraph direction/alignment supports direct OOXML, paragraph styles/basedOn/defaults, and first-strong Unicode fallback; it is not a full Word layout engine.
- Public URL loading is subject to browser CORS and blocked manual redirects; some public hosts cannot be loaded directly from the browser.
- Some external links in documents open in a new tab with `noopener noreferrer`.
- Large documents may take noticeable time to convert/render in the browser.
- Google Fonts are loaded from `fonts.googleapis.com`; document content is not sent there.

## 10. Privacy and Security

- Local files are read with the Browser File API and processed in the browser.
- No application backend receives or stores uploaded document bytes.
- URL loading fetches only the URL entered by the user; that remote host necessarily receives the request. URL validation rejects non-HTTP(S), localhost/private/reserved address patterns, unsafe redirects, and oversized/invalid responses.
- Generated HTML is sanitized with a DOMPurify allowlist before reaching the viewer.
- Images must use validated data URLs; unsafe links are removed while readable text is preserved.
- Tiptap is initialized with `editable: false`.
- `localStorage` stores interface preferences only, not document content.

## 11. QA and Verification

Final verification completed in `QA/Final/FINAL_QA_REPORT.md`.

- All 12 registered automated test suites passed.
- `npm run type-check` passed.
- `npm run build` passed with only the existing large-chunk advisory.
- Real-browser verification covered the attached comprehensive DOCX, `phase6-comprehensive.docx`, direction integration, Track Changes, notes, equations, missing-resource fallbacks, validation errors, real public URL loading, language/theme switching, layout behavior, and responsive widths.
- Evidence screenshots are stored in `QA/Final/`.
