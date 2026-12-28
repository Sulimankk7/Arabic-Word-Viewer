import { ref, watch } from 'vue'

export type DocumentLayout = 'stacked' | 'split'

const storageKey = 'arabic-word-viewer-document-layout'
const ratioStorageKey = 'arabic-word-viewer-document-ratio'
const layout = ref<DocumentLayout>('stacked')
const documentRatio = ref(65)
let initialized = false

function initializeLayout(): void {
  if (initialized) return

  const savedLayout = localStorage.getItem(storageKey)
  layout.value = savedLayout === 'split' ? 'split' : 'stacked'
  const savedRatio = Number(localStorage.getItem(ratioStorageKey))
  if (Number.isFinite(savedRatio) && savedRatio >= 40 && savedRatio <= 75) {
    documentRatio.value = savedRatio
  }
  initialized = true
  watch(layout, (value) => localStorage.setItem(storageKey, value))
  watch(documentRatio, (value) => localStorage.setItem(ratioStorageKey, String(value)))
}

export function useDocumentLayout() {
  initializeLayout()
  return { layout, documentRatio }
}
