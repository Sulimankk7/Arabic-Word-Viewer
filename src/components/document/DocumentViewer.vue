<script setup lang="ts">
import { onErrorCaptured, ref, watch } from 'vue'
import { EditorContent, useEditor } from '@tiptap/vue-3'
import { Extension, mergeAttributes, Node } from '@tiptap/core'
import { VueNodeViewRenderer } from '@tiptap/vue-3'
import StarterKit from '@tiptap/starter-kit'
import Link from '@tiptap/extension-link'
import type { DocumentDirection } from '../../types/canonicalDocument'
import type { DocumentViewStatus } from '../../types/document'
import type { UiCopy } from '../../types/ui'
import {
  InlineTextMetadata,
  ReadOnlyImage,
  ReadOnlyStrikethrough,
  ReadOnlySubscript,
  ReadOnlySuperscript,
  ReadOnlyTable,
  ReadOnlyTableCell,
  ReadOnlyTableRow,
  ReadOnlyUnderline,
} from './tableExtensions'
import { ReadOnlyDocumentNote, ReadOnlyDocumentNotes, ReadOnlyNoteReference } from './noteExtensions'
import { ReadOnlyTrackChange } from './trackChangeExtensions'
import { createDirectionAlignmentExtensions } from './directionExtensions'
import { isSafeHyperlink } from '../../utils/documentSecurity'
import StatusMessage from '../ui/StatusMessage.vue'
import MathEquationNodeView from './MathEquationNodeView.vue'

const props = defineProps<{
  copy: UiCopy
  status: DocumentViewStatus
  sanitizedHtml: string | null
  warningMessage: string | null
  trackChangesWarningMessage: string | null
  errorMessage: string | null
  documentDirection: DocumentDirection
  documentLanguage: string
}>()

const renderFailed = ref(false)

const BookmarkId = Extension.create({
  name: 'bookmarkId',
  addGlobalAttributes() {
    return [{
      types: ['paragraph', 'heading', 'tableCell', 'tableHeader'],
      attributes: {
        bookmarkId: {
          default: null,
          parseHTML: (element: HTMLElement) => element.getAttribute('id'),
          renderHTML: (attributes: Record<string, unknown>) => attributes['bookmarkId']
            ? { id: String(attributes['bookmarkId']) }
            : {},
        },
      },
    }]
  },
})

function createEquationNode(name: 'inlineEquation' | 'blockEquation', display: 'inline' | 'block') {
  const tag = display === 'inline' ? 'span' : 'div'
  return Node.create({
    name,
    group: display === 'inline' ? 'inline' : 'block',
    inline: display === 'inline',
    atom: true,
    selectable: false,
    addAttributes() {
      return {
        latex: {
          default: '',
          parseHTML: (element: HTMLElement) => element.getAttribute('data-latex') ?? '',
          renderHTML: (attributes: Record<string, unknown>) => {
            const value = attributes['latex']
            return typeof value === 'string' && value.length <= 10_000 ? { 'data-latex': value } : { 'data-latex': '' }
          },
        },
        equationId: {
          default: null,
          parseHTML: (element: HTMLElement) => {
            const value = element.getAttribute('data-awv-equation-id')
            return value && /^[A-Za-z0-9_][A-Za-z0-9_.:-]{0,127}$/.test(value) ? value : null
          },
          renderHTML: (attributes: Record<string, unknown>) =>
            typeof attributes['equationId'] === 'string'
              ? { 'data-awv-equation-id': attributes['equationId'] }
              : {},
        },
        equationSourceFormat: {
          default: 'latex',
          parseHTML: (element: HTMLElement) => element.getAttribute('data-awv-equation-source-format') === 'omml' ? 'omml' : 'latex',
          renderHTML: (attributes: Record<string, unknown>) => attributes['equationSourceFormat'] === 'omml'
            ? { 'data-awv-equation-source-format': 'omml' }
            : {},
        },
        originalOmml: {
          default: null,
          parseHTML: (element: HTMLElement) => {
            if (element.getAttribute('data-awv-equation-source-format') !== 'omml') return null
            const source = element.getAttribute('data-awv-omml-source')
            return source && source.length <= 10_000 ? source : null
          },
          renderHTML: (attributes: Record<string, unknown>) => {
            const source = attributes['originalOmml']
            return attributes['equationSourceFormat'] === 'omml' && typeof source === 'string' && source.length <= 10_000
              ? { 'data-awv-omml-source': source }
              : {}
          },
        },
      }
    },
    parseHTML() {
      return [{ tag: `${tag}[data-awv-equation="${display}"]` }]
    },
    renderHTML({ HTMLAttributes }) {
      return [tag, mergeAttributes(HTMLAttributes, { 'data-awv-equation': display, dir: 'ltr' })]
    },
    addNodeView() {
      return VueNodeViewRenderer(MathEquationNodeView)
    },
  })
}

function handleViewerClick(event: MouseEvent, editorRoot: HTMLElement): boolean {
  const target = event.target
  if (!(target instanceof Element)) return false
  const anchor = target.closest('a[href]')
  if (!(anchor instanceof HTMLAnchorElement) || !editorRoot.contains(anchor)) return false
  const href = anchor.getAttribute('href')
  if (!href?.startsWith('#') || href.length < 2) return false

  event.preventDefault()
  let id: string
  try {
    id = decodeURIComponent(href.slice(1))
  } catch {
    return true
  }
  const bookmark = Array.from(editorRoot.querySelectorAll<HTMLElement>('[id]')).find((element) => element.id === id)
  // Keep the address bar in sync without allowing native fragment scrolling to pick a different scroller.
  window.history.replaceState(window.history.state, '', href)
  if (!bookmark) return true

  // Only select a scrollable ancestor inside this viewer. In split layout this is
  // .document-viewer__page; in stacked layout the document viewport is the scroller.
  let container: HTMLElement | null = editorRoot
  while (container && !container.classList.contains('document-viewer')) {
    const overflowY = window.getComputedStyle(container).overflowY
    if ((overflowY === 'auto' || overflowY === 'scroll' || overflowY === 'overlay')
      && container.scrollHeight > container.clientHeight) {
      const containerBounds = container.getBoundingClientRect()
      const targetBounds = bookmark.getBoundingClientRect()
      container.scrollTo({
        top: container.scrollTop + targetBounds.top - containerBounds.top - container.clientTop,
        behavior: 'smooth',
      })
      return true
    }
    container = container.parentElement
  }

  const scrollRoot = document.scrollingElement
  if (scrollRoot) {
    const targetBounds = bookmark.getBoundingClientRect()
    window.scrollTo({ top: scrollRoot.scrollTop + targetBounds.top, behavior: 'smooth' })
  }
  return true
}

onErrorCaptured(() => {
  renderFailed.value = true
  return false
})

const editor = useEditor({
  extensions: [
    StarterKit.configure({
      heading: { levels: [1, 2, 3, 4, 5, 6] },
      blockquote: {},
      bulletList: {},
      code: false,
      codeBlock: false,
      horizontalRule: false,
      link: false,
      orderedList: {},
      strike: false,
      underline: false,
    }),
    Link.configure({
      openOnClick: true,
      autolink: false,
      linkOnPaste: false,
      protocols: ['http', 'https', 'mailto'],
      isAllowedUri: (url) => isSafeHyperlink(url),
      HTMLAttributes: { target: '_blank', rel: 'noopener noreferrer' },
    }),
    BookmarkId,
    createEquationNode('inlineEquation', 'inline'),
    createEquationNode('blockEquation', 'block'),
    ReadOnlyTable,
    ReadOnlyTableRow,
    ReadOnlyTableCell,
    InlineTextMetadata,
    ReadOnlyTrackChange,
    ReadOnlyUnderline,
    ReadOnlyStrikethrough,
    ReadOnlySuperscript,
    ReadOnlySubscript,
    ReadOnlyImage,
    ReadOnlyNoteReference,
    ReadOnlyDocumentNotes,
    ReadOnlyDocumentNote,
    ...createDirectionAlignmentExtensions(),
  ],
  content: props.sanitizedHtml ?? '',
  editable: false,
  editorProps: {
    attributes: {
      dir: props.documentDirection,
      lang: props.documentLanguage,
      class: 'document-viewer__content',
      'aria-label': props.copy.emptyHeading,
    },
    handleDOMEvents: {
      click: (view, event) => handleViewerClick(event, view.dom),
    },
  },
})

watch(
  [editor, () => props.sanitizedHtml, () => props.documentDirection, () => props.documentLanguage],
  ([currentEditor, html, direction, language]) => {
    if (!currentEditor) return
    currentEditor.setOptions({
      editorProps: {
        ...currentEditor.options.editorProps,
        attributes: {
          ...currentEditor.options.editorProps?.attributes,
          dir: direction,
          lang: language,
        },
      },
    })
    currentEditor.commands.setContent(html ?? '', { emitUpdate: false })
  },
  { immediate: true },
)
</script>

<template>
  <section class="document-viewer" :aria-label="copy.emptyHeading">
    <div class="document-viewer__page">
      <StatusMessage
        v-if="status === 'converting'"
        class="document-viewer__message"
        state="processing"
        :title="copy.documentConverting"
        :message="copy.loadingDetail"
      />
      <StatusMessage
        v-else-if="status === 'error' || renderFailed"
        class="document-viewer__message"
        state="error"
        :title="copy.documentErrorTitle"
        :message="errorMessage ?? copy.documentErrors.unexpected"
      />
      <template v-else-if="status === 'ready' && !renderFailed">
        <p v-if="warningMessage" class="document-viewer__warning" role="status">
          {{ warningMessage }}
        </p>
        <p
          v-if="trackChangesWarningMessage"
          class="document-viewer__warning document-viewer__warning--track-changes"
          role="status"
        >
          {{ trackChangesWarningMessage }}
        </p>
        <EditorContent v-if="editor" class="document-viewer__editor" :editor="editor" />
      </template>
      <div v-else class="document-viewer__empty" role="status">
        <h2>{{ copy.emptyHeading }}</h2>
        <p>{{ copy.emptyDescription }}</p>
      </div>
    </div>
  </section>
</template>

<style scoped>
.document-viewer {
  display: grid;
  min-height: clamp(20.375rem, 25vw, 26rem);
  place-items: center;
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-md);
  padding: var(--space-5);
  background: var(--color-surface);
}

.document-viewer__page {
  width: min(72%, 48rem);
  min-height: clamp(14.5rem, 18vw, 18rem);
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-sm);
  padding: var(--space-6);
  background: var(--color-elevated);
  color: var(--color-primary-text);
  overflow-x: auto;
}

.document-viewer__empty {
  display: grid;
  min-height: inherit;
  align-content: center;
  text-align: center;
}

.document-viewer__empty h2 {
  margin-block-end: var(--space-2);
  color: var(--color-secondary-text);
  font-size: var(--font-size-body);
  font-weight: var(--font-weight-semibold);
}

.document-viewer__empty p {
  color: var(--color-secondary-text);
  font-size: var(--font-size-small);
  line-height: var(--line-height-relaxed);
}

.document-viewer__message {
  min-height: inherit;
  align-items: center;
  justify-content: center;
  border-color: transparent;
  padding: 0;
  background: transparent;
  text-align: center;
}

.document-viewer__warning {
  margin-block-end: var(--space-4);
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-sm);
  padding: var(--space-2) var(--space-3);
  color: var(--color-secondary-text);
  font-size: var(--font-size-small);
}

.document-viewer__warning--track-changes {
  border-inline-start: 3px solid var(--color-revision-insertion-border);
}

.document-viewer__editor {
  width: 100%;
  max-width: 100%;
  min-width: 0;
  overflow-x: auto;
}

.document-viewer__editor :deep(.document-viewer__content) {
  width: 100%;
  max-width: 100%;
  min-width: 0;
  min-height: clamp(14.5rem, 18vw, 18rem);
  color: var(--color-primary-text);
  font-family: inherit;
  font-size: var(--font-size-body);
  line-height: var(--line-height-relaxed);
  text-align: start;
  overflow-wrap: anywhere;
  outline: none;
}

.document-viewer__editor :deep(.document-table) {
  width: 100%;
  min-width: max-content;
  margin-block: var(--space-4);
  border-collapse: collapse;
  color: inherit;
  text-align: start;
}

.document-viewer__editor :deep(.document-table th),
.document-viewer__editor :deep(.document-table td) {
  min-width: 5rem;
  border: var(--border-width-default) solid var(--color-border);
  padding: var(--space-2) var(--space-3);
  vertical-align: top;
}

.document-viewer__editor :deep([data-awv-align="left"]) {
  text-align: left;
}

.document-viewer__editor :deep([data-awv-align="right"]) {
  text-align: right;
}

.document-viewer__editor :deep([data-awv-align="center"]) {
  text-align: center;
}

.document-viewer__editor :deep([data-awv-align="justify"]) {
  text-align: justify;
}

.document-viewer__editor :deep([data-awv-align="start"]) {
  text-align: start;
}

.document-viewer__editor :deep([data-awv-align="end"]) {
  text-align: end;
}

.document-viewer__editor :deep(.document-viewer__content ul),
.document-viewer__editor :deep(.document-viewer__content ol) {
  padding-inline-start: 1.75rem;
  padding-inline-end: 1.75rem;
}

.document-viewer__editor :deep(.document-image) {
  display: inline-block;
  width: auto;
  height: auto;
  max-width: min(100%, 32rem);
  max-height: 20rem;
  object-fit: contain;
  vertical-align: middle;
}

.document-viewer__editor :deep(.document-equation) {
  display: inline;
  margin-inline: 0.18em;
  direction: ltr;
  unicode-bidi: isolate;
}

.document-viewer__editor :deep(.document-equation .katex) {
  font-size: 1.35em;
}

.document-viewer__editor :deep(.document-equation--block) {
  display: block;
  width: 100%;
  max-width: 100%;
  margin-block: var(--space-4);
  padding-block: var(--space-2);
  overflow-x: auto;
  overflow-y: hidden;
  text-align: center;
}

.document-viewer__editor :deep(.document-equation--block .document-equation__rendered) {
  display: block;
  min-width: max-content;
}

.document-viewer__editor :deep(.document-equation--block .katex) {
  font-size: 1.5em;
}

.document-viewer__editor :deep(.document-equation--block .katex-display) {
  margin: 0;
}

.document-viewer__editor :deep(a) {
  color: var(--color-primary);
  text-decoration: underline;
  text-underline-offset: 0.12em;
}

.document-viewer__editor :deep(.document-revision) {
  position: relative;
  border-radius: 2px;
  cursor: help;
}

.document-viewer__editor :deep(.document-revision--insertion),
.document-viewer__editor :deep(.document-revision--moveTo) {
  background: var(--color-revision-insertion-bg);
  border-block-end: 1px solid var(--color-revision-insertion-border);
}

.document-viewer__editor :deep(.document-revision--deletion),
.document-viewer__editor :deep(.document-revision--moveFrom) {
  background: var(--color-revision-deletion-bg);
  border-block-end: 1px solid var(--color-revision-deletion-border);
  text-decoration: line-through;
}

.document-viewer__editor :deep(.document-revision:focus-visible) {
  outline: 2px solid var(--color-focus);
  outline-offset: 1px;
}

.document-viewer__editor :deep(.document-revision:hover::after),
.document-viewer__editor :deep(.document-revision:focus-visible::after) {
  position: absolute;
  z-index: 20;
  inset-block-start: calc(100% + 0.25rem);
  inset-inline-start: 0;
  width: max-content;
  max-width: min(22rem, 70vw);
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-sm);
  padding: var(--space-1) var(--space-2);
  background: var(--color-elevated);
  box-shadow: var(--shadow-menu);
  color: var(--color-primary-text);
  content: attr(data-awv-track-tooltip);
  direction: auto;
  font-family: var(--font-family-english);
  font-size: var(--font-size-small);
  line-height: var(--line-height-normal);
  text-decoration: none;
  white-space: normal;
  pointer-events: none;
}

.document-viewer__editor :deep(.document-note-reference) {
  display: inline;
  margin-inline-start: 0.12em;
  color: var(--color-primary);
  font-size: 0.75em;
  line-height: 0;
  vertical-align: super;
  unicode-bidi: isolate;
}

.document-viewer__editor :deep(.document-note-reference__link) {
  display: inline-block;
  padding-inline: 0.12em;
  border-radius: 3px;
  font-weight: var(--font-weight-semibold);
  text-decoration: none;
}

.document-viewer__editor :deep(.document-note-reference__link:hover),
.document-viewer__editor :deep(.document-note-reference__link:focus-visible) {
  background: var(--color-surface);
  text-decoration: underline;
}

.document-viewer__editor :deep(.document-note-reference--missing) {
  color: var(--color-secondary-text);
}

.document-viewer__editor :deep(.document-note-reference__missing) {
  font-weight: var(--font-weight-semibold);
}

.document-viewer__editor :deep(.document-notes) {
  margin-block-start: var(--space-6);
  border-block-start: var(--border-width-default) solid var(--color-border);
  padding-block-start: var(--space-4);
}

.document-viewer__editor :deep(.document-notes + .document-notes) {
  margin-block-start: var(--space-5);
}

.document-viewer__editor :deep(.document-notes__list) {
  display: grid;
  gap: var(--space-3);
  margin: 0;
  padding: 0;
  list-style: none;
}

.document-viewer__editor :deep(.document-note) {
  display: grid;
  grid-template-columns: minmax(6.5rem, auto) minmax(0, 1fr);
  gap: var(--space-2) var(--space-3);
  align-items: start;
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-sm);
  padding: var(--space-2) var(--space-3);
  background: var(--color-surface);
}

.document-viewer__editor :deep(.document-note__label) {
  color: var(--color-secondary-text);
  font-size: var(--font-size-small);
  line-height: var(--line-height-relaxed);
  text-align: start;
  white-space: nowrap;
}

.document-viewer__editor :deep(.document-note__backlink) {
  font-weight: var(--font-weight-semibold);
  text-decoration: none;
}

.document-viewer__editor :deep(.document-note__backlink:hover),
.document-viewer__editor :deep(.document-note__backlink:focus-visible) {
  text-decoration: underline;
}

.document-viewer__editor :deep(.document-note__content) {
  min-width: 0;
}

.document-viewer__editor :deep(.document-note__content p:last-child) {
  margin-block-end: 0;
}

.document-viewer__editor :deep(.document-note__content .document-table) {
  margin-block: var(--space-2);
}

.document-viewer__editor :deep(.document-note__content .document-equation--block) {
  margin-block: var(--space-2);
}

@media (max-width: 40rem) {
  .document-viewer__editor :deep(.document-note) {
    grid-template-columns: minmax(0, 1fr);
  }
}

.document-viewer__editor :deep(.document-table th) {
  background: var(--color-surface);
  font-weight: var(--font-weight-semibold);
}

.document-viewer__editor :deep(.document-table p:last-child) {
  margin-block-end: 0;
}

.document-viewer__editor :deep(.document-viewer__content h1),
.document-viewer__editor :deep(.document-viewer__content h2),
.document-viewer__editor :deep(.document-viewer__content h3),
.document-viewer__editor :deep(.document-viewer__content h4),
.document-viewer__editor :deep(.document-viewer__content h5),
.document-viewer__editor :deep(.document-viewer__content h6) {
  margin-block: 0 var(--space-3);
  color: var(--color-primary-text);
  font-family: var(--font-family-arabic);
}

.document-viewer__editor :deep(.document-viewer__content p) {
  margin-block-end: var(--space-3);
}

.document-viewer__editor :deep(.document-viewer__content p:last-child) {
  margin-block-end: 0;
}

@media (max-width: 40rem) {
  .document-viewer {
    min-height: 17rem;
    padding: var(--space-3);
  }

  .document-viewer__page {
    width: 100%;
    min-height: 13rem;
    padding: var(--space-4);
  }

  .document-viewer__empty {
    min-height: 13rem;
  }

  .document-viewer__editor :deep(.document-viewer__content) {
    min-height: 13rem;
  }
}
</style>
