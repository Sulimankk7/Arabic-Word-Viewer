import { ref, watch } from 'vue'
import type { Theme } from '../types/ui'

const storageKey = 'arabic-word-viewer-theme'
const theme = ref<Theme>('light')
let initialized = false

function applyTheme(value: Theme): void {
  theme.value = value
  document.documentElement.dataset['theme'] = value
}

function initializeTheme(): void {
  if (initialized) return

  const savedTheme = localStorage.getItem(storageKey)
  if (savedTheme === 'light' || savedTheme === 'dark') {
    applyTheme(savedTheme)
  } else {
    applyTheme(window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light')
  }

  initialized = true
  watch(theme, (value) => localStorage.setItem(storageKey, value))
}

export function useTheme() {
  initializeTheme()

  function setTheme(value: Theme): void {
    applyTheme(value)
  }

  return { theme, setTheme }
}
