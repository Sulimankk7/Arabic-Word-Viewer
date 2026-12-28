<script setup lang="ts">
import { onErrorCaptured, ref, watch } from 'vue'
import { EditorContent, useEditor } from '@tiptap/vue-3'
import StarterKit from '@tiptap/starter-kit'
import type { DocumentViewStatus } from '../../types/document'
import type { UiCopy } from '../../types/ui'
import StatusMessage from '../ui/StatusMessage.vue'

const props = defineProps<{
  copy: UiCopy
  status: DocumentViewStatus
  sanitizedHtml: string | null
  warningMessage: string | null
  errorMessage: string | null
}>()

const renderFailed = ref(false)

onErrorCaptured(() => {
  renderFailed.value = true
  return false
})

const editor = useEditor({
  extensions: [
    StarterKit.configure({
      heading: { levels: [1, 2, 3, 4, 5, 6] },
      blockquote: false,
      bulletList: false,
      code: false,
      codeBlock: false,
      horizontalRule: false,
      link: false,
      orderedList: false,
      strike: false,
      underline: false,
    }),
  ],
  content: props.sanitizedHtml ?? '',
  editable: false,
  editorProps: {
    attributes: {
      dir: 'rtl',
      lang: 'ar',
      class: 'document-viewer__content',
      'aria-label': props.copy.emptyHeading,
    },
  },
})

watch(
  [editor, () => props.sanitizedHtml],
  ([currentEditor, html]) => {
    currentEditor?.commands.setContent(html ?? '', { emitUpdate: false })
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

.document-viewer__editor :deep(.document-viewer__content) {
  min-height: clamp(14.5rem, 18vw, 18rem);
  direction: rtl;
  color: var(--color-primary-text);
  font-family: var(--font-family-arabic);
  font-size: var(--font-size-body);
  line-height: var(--line-height-relaxed);
  text-align: right;
  overflow-wrap: anywhere;
  outline: none;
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
