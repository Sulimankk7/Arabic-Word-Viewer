<script setup lang="ts">
import { computed, ref } from 'vue'
import { FILE_INPUT_ACCEPT } from '../../constants/file'
import type { Locale, UiCopy } from '../../types/ui'
import type { UploadStatus } from '../../types/file'
import { formatFileSize } from '../../utils/fileSize'
import BaseButton from '../ui/BaseButton.vue'
import StatusMessage from '../ui/StatusMessage.vue'

const props = defineProps<{
  copy: UiCopy
  locale: Locale
  maxFileSizeLabel: string
  status: UploadStatus
  fileName: string | null
  fileSize: number | null
  errorMessage: string | null
}>()

const emit = defineEmits<{
  'select-file': [file: File]
  'load-url': [url: string]
  clear: []
}>()

const fileInput = ref<HTMLInputElement | null>(null)
const urlInput = ref('')
const isDragging = ref(false)
let dragDepth = 0

const isBusy = computed(() =>
  props.status === 'downloading' || props.status === 'validating' || props.status === 'reading')

function handleUrlSubmit(): void {
  emit('load-url', urlInput.value)
}

function openFilePicker(): void {
  fileInput.value?.click()
}

function handleFileChange(event: Event): void {
  const input = event.currentTarget
  if (!(input instanceof HTMLInputElement)) return

  const file = input.files?.item(0) ?? null
  input.value = ''
  if (file) emit('select-file', file)
}

function handleDragEnter(): void {
  dragDepth += 1
  isDragging.value = true
}

function handleDragLeave(): void {
  dragDepth = Math.max(0, dragDepth - 1)
  isDragging.value = dragDepth > 0
}

function handleDrop(event: DragEvent): void {
  dragDepth = 0
  isDragging.value = false
  const file = event.dataTransfer?.files.item(0) ?? null
  if (file) emit('select-file', file)
}

</script>

<template>
  <section
    class="upload-area"
    :class="{ 'upload-area--dragging': isDragging }"
    :aria-label="copy.dragInstruction"
    @dragenter.prevent="handleDragEnter"
    @dragover.prevent="isDragging = true"
    @dragleave.prevent="handleDragLeave"
    @drop.prevent="handleDrop"
  >
    <input
      ref="fileInput"
      class="upload-area__input"
      type="file"
      :accept="FILE_INPUT_ACCEPT"
      :disabled="isBusy"
      tabindex="-1"
      aria-hidden="true"
      @change="handleFileChange"
    />

    <template v-if="status === 'idle' || status === 'error'">
      <span class="upload-area__icon" aria-hidden="true">
        <svg viewBox="0 0 24 24" fill="none">
          <path d="M13.5 3.75H7.25A1.75 1.75 0 0 0 5.5 5.5v13A1.75 1.75 0 0 0 7.25 20.25h9.5a1.75 1.75 0 0 0 1.75-1.75v-8.5l-5-6.25Z" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round" />
          <path d="M13.5 3.75v6.25h5M12 17v-5m0 0-2 2m2-2 2 2" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" />
        </svg>
      </span>
      <p class="upload-area__instruction">{{ copy.dragInstruction }}</p>
    </template>

    <StatusMessage
      v-else-if="status === 'downloading' || status === 'validating' || status === 'reading'"
      state="processing"
      :title="status === 'downloading' ? copy.downloadingStatus : status === 'validating' ? copy.validatingStatus : copy.readingStatus"
      :message="copy.loadingDetail"
      :file-name="fileName ?? undefined"
    />

    <div v-else-if="status === 'success'" class="upload-area__success" role="status">
      <p class="upload-area__file-name" :title="fileName ?? undefined">{{ fileName }}</p>
      <p class="upload-area__file-size">
        {{ copy.fileSizeLabel }}: {{ fileSize === null ? '' : formatFileSize(fileSize, locale) }}
      </p>
      <p class="upload-area__ready">{{ copy.fileReady }}</p>
      <div class="upload-area__actions">
        <BaseButton :disabled="isBusy" @click="openFilePicker">{{ copy.replaceFile }}</BaseButton>
        <BaseButton @click="emit('clear')">{{ copy.clearFile }}</BaseButton>
      </div>
    </div>

    <StatusMessage
      v-if="status === 'error' && errorMessage"
      state="error"
      :title="copy.fileErrorTitle"
      :message="errorMessage"
    />

    <BaseButton
      v-if="status !== 'success'"
      variant="primary"
      class="upload-area__button"
      :disabled="isBusy"
      @click="openFilePicker"
    >
      {{ copy.chooseFile }}
    </BaseButton>
    <p v-if="status !== 'success'" class="upload-area__meta">
      <span>{{ copy.supportedFormat }}</span>
      <span class="upload-area__separator" aria-hidden="true">·</span>
      <span>{{ copy.maximumSize.replace('{maxSize}', maxFileSizeLabel) }}</span>
    </p>

    <form class="upload-area__url-form" novalidate @submit.prevent="handleUrlSubmit">
      <label class="upload-area__url-label" for="document-url">{{ copy.urlInputLabel }}</label>
      <div class="upload-area__url-row">
        <input
          id="document-url"
          v-model="urlInput"
          class="upload-area__url-input"
          type="url"
          inputmode="url"
          autocomplete="off"
          :placeholder="copy.urlPlaceholder"
          :disabled="isBusy"
        />
        <BaseButton type="submit" :disabled="isBusy || !urlInput.trim()">
          {{ copy.loadFromUrl }}
        </BaseButton>
      </div>
    </form>
  </section>
</template>

<style scoped>
.upload-area {
  display: flex;
  min-height: clamp(12rem, 22vh, 15rem);
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: var(--space-2);
  border: 1px dashed var(--color-border);
  border-radius: var(--radius-md);
  padding: var(--space-6);
  background: var(--color-surface);
  text-align: center;
  transition: border-color 150ms ease, background-color 150ms ease;
}

.upload-area--dragging {
  border-color: var(--color-primary);
  background: color-mix(in srgb, var(--color-primary) 8%, var(--color-surface));
}

.upload-area--dragging .upload-area__icon {
  color: var(--color-primary);
}

.upload-area__input {
  position: absolute;
  width: 1px;
  height: 1px;
  overflow: hidden;
  clip-path: inset(50%);
  white-space: nowrap;
}

.upload-area__icon {
  display: grid;
  width: 3.125rem;
  height: 3.125rem;
  place-items: center;
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-md);
  background: var(--color-elevated);
  color: var(--color-primary-text);
}

.upload-area__icon svg {
  width: 1.375rem;
  height: 1.375rem;
}

.upload-area__instruction {
  margin: 0;
  color: var(--color-primary-text);
  font-size: var(--font-size-body);
  font-weight: var(--font-weight-semibold);
}

.upload-area__button {
  min-height: 2.625rem;
}

.upload-area__meta {
  display: flex;
  flex-wrap: wrap;
  justify-content: center;
  gap: var(--space-2);
  margin: 0;
  color: var(--color-secondary-text);
  font-size: var(--font-size-small);
}

.upload-area__success {
  display: flex;
  width: min(100%, 34rem);
  flex-direction: column;
  align-items: center;
  gap: var(--space-2);
}

.upload-area__file-name {
  max-width: 100%;
  overflow-wrap: anywhere;
  color: var(--color-primary-text);
  font-weight: var(--font-weight-semibold);
}

.upload-area__file-size,
.upload-area__ready {
  margin: 0;
  color: var(--color-secondary-text);
  font-size: var(--font-size-small);
}

.upload-area__ready {
  color: var(--color-success);
}

.upload-area__actions {
  display: flex;
  flex-wrap: wrap;
  justify-content: center;
  gap: var(--space-2);
  margin-block-start: var(--space-1);
}

.upload-area__url-form {
  display: flex;
  width: min(100%, 34rem);
  flex-direction: column;
  gap: var(--space-1);
  margin-block-start: var(--space-3);
  text-align: start;
}

.upload-area__url-label {
  color: var(--color-secondary-text);
  font-size: var(--font-size-small);
}

.upload-area__url-row {
  display: flex;
  gap: var(--space-2);
}

.upload-area__url-input {
  min-width: 0;
  flex: 1;
  min-height: 2.125rem;
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-md);
  padding: 0.45rem 0.75rem;
  background: var(--color-elevated);
  color: var(--color-primary-text);
  font: inherit;
  font-size: var(--font-size-small);
}

.upload-area__url-input:focus-visible {
  border-color: var(--color-primary);
  outline: 2px solid color-mix(in srgb, var(--color-primary) 35%, transparent);
  outline-offset: 1px;
}

.upload-area__url-input:disabled {
  opacity: 0.6;
}

@media (max-width: 30rem) {
  .upload-area__url-row {
    flex-direction: column;
  }
}

@media (prefers-reduced-motion: reduce) {
  .upload-area {
    transition: none;
  }
}
</style>
