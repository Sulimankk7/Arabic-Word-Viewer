<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import AppHeader from './components/layout/AppHeader.vue'
import DocumentViewer from './components/document/DocumentViewer.vue'
import FileUploadArea from './components/upload/FileUploadArea.vue'
import { useFileUpload } from './composables/useFileUpload'
import { useDocxDocument } from './composables/useDocxDocument'
import { useDocumentLayout } from './composables/useDocumentLayout'
import { useLocale } from './composables/useLocale'
import { useTheme } from './composables/useTheme'
import { MAX_FILE_SIZE } from './constants/file'
import type { UploadErrorCode } from './types/file'
import type { DocumentViewErrorCode } from './types/document'
import { formatFileSize } from './utils/fileSize'

const { locale, copy, setLocale } = useLocale()
const { theme, setTheme } = useTheme()
const { layout, documentRatio } = useDocumentLayout()
const {
  status: uploadStatus,
  selectedMetadata,
  arrayBuffer,
  errorCode,
  handleUrlLoad,
  replaceFile,
  clearFile,
} = useFileUpload()
const {
  status: documentStatus,
  renderedHtml,
  canonicalDocument,
  hasConversionWarnings,
  hasTrackChangesWarnings,
  errorCode: documentErrorCode,
  loadDocument,
} = useDocxDocument()

const workspace = ref<HTMLElement | null>(null)
const isResizing = ref(false)
let activePointerId: number | null = null

const uploadErrorMessage = computed(() => {
  const code: UploadErrorCode | null = errorCode.value
  return code
    ? copy.value.fileErrors[code].replace('{maxSize}', formatFileSize(MAX_FILE_SIZE, 'en'))
    : null
})

const maxFileSizeLabel = formatFileSize(MAX_FILE_SIZE, 'en')

const documentErrorMessage = computed(() => {
  const code: DocumentViewErrorCode | null = documentErrorCode.value
  return code ? copy.value.documentErrors[code] : null
})

const documentWarningMessage = computed(() =>
  hasConversionWarnings.value && documentStatus.value === 'ready'
    ? copy.value.documentConversionWarning
    : null,
)

const trackChangesWarningMessage = computed(() =>
  hasTrackChangesWarnings.value && documentStatus.value === 'ready'
    ? copy.value.trackChangesWarning
    : null,
)

watch(arrayBuffer, (buffer) => {
  void loadDocument(buffer)
}, { immediate: true })

function updateDocumentRatio(clientX: number): void {
  const bounds = workspace.value?.getBoundingClientRect()
  if (!bounds) return

  const availableWidth = bounds.width - 12
  const nextRatio = ((bounds.right - clientX) / availableWidth) * 100
  documentRatio.value = Math.min(75, Math.max(40, Math.round(nextRatio)))
}

function startResize(event: PointerEvent): void {
  if (event.button !== 0) return
  event.preventDefault()
  activePointerId = event.pointerId
  isResizing.value = true
  ;(event.currentTarget as HTMLElement).setPointerCapture(event.pointerId)
}

function resizePanels(event: PointerEvent): void {
  if (activePointerId !== event.pointerId) return
  updateDocumentRatio(event.clientX)
}

function stopResize(event: PointerEvent): void {
  if (activePointerId !== event.pointerId) return
  activePointerId = null
  isResizing.value = false
}

function handleDividerKeydown(event: KeyboardEvent): void {
  if (event.key === 'ArrowLeft') {
    event.preventDefault()
    documentRatio.value = Math.min(75, documentRatio.value + 2)
  } else if (event.key === 'ArrowRight') {
    event.preventDefault()
    documentRatio.value = Math.max(40, documentRatio.value - 2)
  }
}
</script>

<template>
  <AppHeader
    :locale="locale"
    :theme="theme"
    :layout="layout"
    :copy="copy"
    @update:locale="setLocale"
    @update:theme="setTheme"
    @update:layout="layout = $event"
  />

  <main
    ref="workspace"
    class="workspace"
    :class="[
      `workspace--${locale}`,
      { 'workspace--split': layout === 'split', 'workspace--resizing': isResizing },
    ]"
    :style="{
      '--workspace-upload-fr': `${100 - documentRatio}fr`,
      '--workspace-document-fr': `${documentRatio}fr`,
    }"
  >
    <div class="workspace__upload-panel" :dir="locale">
      <FileUploadArea
        :copy="copy"
        :locale="locale"
        :max-file-size-label="maxFileSizeLabel"
        :status="uploadStatus"
        :file-name="selectedMetadata?.name ?? null"
        :file-size="selectedMetadata?.size ?? null"
        :error-message="uploadErrorMessage"
        @select-file="replaceFile"
        @load-url="handleUrlLoad"
        @clear="clearFile"
      />
    </div>
    <button
      class="workspace__divider"
      type="button"
      role="separator"
      aria-orientation="vertical"
      :aria-label="copy.resizePanels"
      :aria-valuemin="40"
      :aria-valuemax="75"
      :aria-valuenow="documentRatio"
      @pointerdown="startResize"
      @pointermove="resizePanels"
      @pointerup="stopResize"
      @pointercancel="stopResize"
      @keydown="handleDividerKeydown"
    ></button>
    <div class="workspace__document-panel" :dir="locale">
      <DocumentViewer
        :copy="copy"
        :status="documentStatus"
        :sanitized-html="renderedHtml"
        :document-direction="canonicalDocument?.direction ?? 'auto'"
        :document-language="canonicalDocument?.language ?? 'und'"
        :warning-message="documentWarningMessage"
        :track-changes-warning-message="trackChangesWarningMessage"
        :error-message="documentErrorMessage"
      />
    </div>
  </main>
</template>

<style scoped>
.workspace {
  display: grid;
  width: min(calc(100% - 2.5rem), var(--container-workspace));
  gap: var(--space-5);
  margin: 2.5rem auto 0;
}

.workspace__upload-panel,
.workspace__document-panel {
  min-width: 0;
}

.workspace__divider {
  display: none;
}

@media (max-width: 40rem) {
  .workspace {
    width: calc(100% - 2rem);
    gap: var(--space-3);
    margin-block-start: var(--space-8);
  }
}

@media (min-width: 72rem) {
  .workspace--split {
    width: calc(100% - 2.5rem);
    direction: ltr;
    grid-template-columns:
      minmax(25%, var(--workspace-upload-fr))
      0.75rem
      minmax(40%, var(--workspace-document-fr));
    column-gap: 0;
  }

  .workspace--split {
    grid-template-areas: "upload divider document";
  }

  .workspace--split .workspace__upload-panel,
  .workspace--split .workspace__document-panel {
    height: clamp(32rem, calc(100vh - 12rem), 64rem);
  }

  .workspace--split .workspace__upload-panel {
    grid-area: upload;
  }

  .workspace--split .workspace__document-panel {
    grid-area: document;
    overflow: hidden;
  }

  .workspace--split :deep(.upload-area) {
    height: 100%;
    min-width: 0;
    min-height: 100%;
  }

  .workspace--split :deep(.document-viewer) {
    height: 100%;
    min-width: 0;
    min-height: 0;
    overflow: hidden;
    place-items: stretch;
  }

  .workspace--split :deep(.document-viewer__page) {
    width: 100%;
    height: 100%;
    min-height: 0;
    overflow: auto;
  }

  .workspace--split .workspace__divider {
    display: block;
    grid-area: divider;
    align-self: stretch;
    width: 0.75rem;
    min-height: 100%;
    border: 0;
    border-radius: var(--radius-pill);
    padding: 0;
    background: transparent;
    cursor: col-resize;
    touch-action: none;
  }

  .workspace--split .workspace__divider::after {
    display: block;
    width: 2px;
    height: 100%;
    margin-inline: auto;
    background: var(--color-border);
    content: '';
    transition: background-color 140ms ease, width 140ms ease;
  }

  .workspace--split .workspace__divider:hover::after,
  .workspace--split .workspace__divider:focus-visible::after {
    width: 3px;
    background: var(--color-primary);
  }

  .workspace--resizing,
  .workspace--resizing * {
    user-select: none;
    cursor: col-resize;
  }
}
</style>
