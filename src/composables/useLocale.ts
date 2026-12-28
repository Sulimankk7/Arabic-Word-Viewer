import { computed, ref, watch } from 'vue'
import { uiCopy } from '../types/ui'
import type { Locale } from '../types/ui'

const storageKey = 'arabic-word-viewer-locale'
const locale = ref<Locale>('ar')
let initialized = false

function applyLocale(value: Locale): void {
  locale.value = value
  document.documentElement.lang = value
  document.documentElement.dir = value === 'ar' ? 'rtl' : 'ltr'
}

function initializeLocale(): void {
  if (initialized) return

  const savedLocale = localStorage.getItem(storageKey)
  applyLocale(savedLocale === 'en' ? 'en' : 'ar')
  initialized = true
  watch(locale, (value) => localStorage.setItem(storageKey, value))
}

export function useLocale() {
  initializeLocale()
  const copy = computed(() => uiCopy[locale.value])

  function setLocale(value: Locale): void {
    applyLocale(value)
  }

  return { locale, copy, setLocale }
}
