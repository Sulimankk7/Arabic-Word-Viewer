<script setup lang="ts">
import { ref } from 'vue'
import BaseButton from '../ui/BaseButton.vue'
import SettingsMenu from './SettingsMenu.vue'
import type { DocumentLayout } from '../../composables/useDocumentLayout'
import type { Locale, Theme, UiCopy } from '../../types/ui'

defineProps<{
  locale: Locale
  theme: Theme
  layout: DocumentLayout
  copy: UiCopy
}>()

const emit = defineEmits<{
  'update:locale': [value: Locale]
  'update:theme': [value: Theme]
  'update:layout': [value: DocumentLayout]
}>()

const menuOpen = ref(false)

function changeLocale(value: Locale): void {
  emit('update:locale', value)
  menuOpen.value = false
}

function changeTheme(value: Theme): void {
  emit('update:theme', value)
  menuOpen.value = false
}

function changeLayout(value: DocumentLayout): void {
  emit('update:layout', value)
  menuOpen.value = false
}
</script>

<template>
  <header class="app-header" dir="ltr">
    <div class="app-header__inner">
      <div class="app-header__brand">
        <svg class="app-header__logo" aria-hidden="true" viewBox="0 0 100 100" fill="none">
          <path
            d="M29 13H57L76 32V82C76 85 74 87 71 87H29C26 87 24 85 24 82V18C24 15 26 13 29 13Z"
            stroke="var(--color-primary)"
            stroke-width="5"
            stroke-linejoin="round"
          />
          <path
            d="M57 14V32H75"
            stroke="var(--color-primary)"
            stroke-width="5"
            stroke-linejoin="round"
          />
          <path
            d="M37 47H63M37 58H63M37 69H55"
            stroke="var(--color-primary)"
            stroke-width="4"
            stroke-linecap="round"
          />
        </svg>
        <span>{{ copy.appName }}</span>
      </div>

      <div class="app-header__settings">
        <BaseButton
          class="app-header__trigger"
          :aria-expanded="menuOpen"
          aria-haspopup="true"
          :aria-label="copy.settings"
          @click="menuOpen = !menuOpen"
        >
          <svg aria-hidden="true" viewBox="0 0 20 20" fill="none">
            <path d="M4 6h12M4 10h12M4 14h12" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" />
            <circle cx="8" cy="6" r="1.5" fill="var(--color-elevated)" stroke="currentColor" stroke-width="1.2" />
            <circle cx="12" cy="10" r="1.5" fill="var(--color-elevated)" stroke="currentColor" stroke-width="1.2" />
            <circle cx="7" cy="14" r="1.5" fill="var(--color-elevated)" stroke="currentColor" stroke-width="1.2" />
          </svg>
          <span>{{ copy.settings }}</span>
          <svg class="app-header__chevron" aria-hidden="true" viewBox="0 0 16 16" fill="none">
            <path d="m4 6 4 4 4-4" stroke="currentColor" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round" />
          </svg>
        </BaseButton>

        <SettingsMenu
          v-if="menuOpen"
          :locale="locale"
          :theme="theme"
          :layout="layout"
          :copy="copy"
          @update:locale="changeLocale"
          @update:theme="changeTheme"
          @update:layout="changeLayout"
          @close="menuOpen = false"
        />
      </div>
    </div>
  </header>
</template>

<style scoped>
.app-header {
  min-height: 3.375rem;
  border-block-end: var(--border-width-default) solid var(--color-border);
}

.app-header__inner {
  display: flex;
  width: min(calc(100% - 2.5rem), var(--container-header));
  min-height: 3.375rem;
  align-items: center;
  justify-content: space-between;
  margin-inline: auto;
}

.app-header__brand {
  display: inline-flex;
  align-items: center;
  gap: var(--space-2);
  color: var(--color-primary-text);
  font-size: clamp(1rem, 1.1vw, 1.25rem);
  font-weight: var(--font-weight-bold);
  white-space: nowrap;
}

.app-header__logo {
  width: 2.25rem;
  height: 2.25rem;
  flex: 0 0 auto;
}

.app-header__settings {
  position: relative;
}

.app-header__trigger {
  min-height: 2.125rem;
}

.app-header__trigger svg {
  width: 1rem;
  height: 1rem;
}

.app-header__chevron {
  width: 0.75rem !important;
  height: 0.75rem !important;
  color: var(--color-secondary-text);
}

@media (max-width: 40rem) {
  .app-header__inner {
    width: calc(100% - 2rem);
  }

  .app-header__brand {
    font-size: 1rem;
  }

  .app-header__logo {
    width: 1.75rem;
    height: 1.75rem;
  }
}
</style>
