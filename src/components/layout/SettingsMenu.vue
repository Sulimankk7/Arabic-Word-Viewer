<script setup lang="ts">
import BaseButton from '../ui/BaseButton.vue'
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
  close: []
}>()
</script>

<template>
  <div class="settings-menu" :dir="locale === 'ar' ? 'rtl' : 'ltr'" @keydown.esc="$emit('close')">
    <div class="settings-menu__section" role="group" :aria-label="copy.language">
      <p class="settings-menu__label">{{ copy.language }}</p>
      <BaseButton
        v-for="option in ([['ar', copy.arabic], ['en', copy.english]] as const)"
        :key="option[0]"
        class="settings-menu__option"
        :aria-pressed="locale === option[0]"
        @click="emit('update:locale', option[0])"
      >
        <span>{{ option[1] }}</span>
        <span v-if="locale === option[0]" class="settings-menu__check" aria-hidden="true">✓</span>
      </BaseButton>
    </div>

    <div class="settings-menu__section" role="group" :aria-label="copy.appearance">
      <p class="settings-menu__label">{{ copy.appearance }}</p>
      <BaseButton
        v-for="option in ([['light', copy.lightMode], ['dark', copy.darkMode]] as const)"
        :key="option[0]"
        class="settings-menu__option"
        :aria-pressed="theme === option[0]"
        @click="emit('update:theme', option[0])"
      >
        <span>{{ option[1] }}</span>
        <span v-if="theme === option[0]" class="settings-menu__check" aria-hidden="true">✓</span>
      </BaseButton>
    </div>

    <div class="settings-menu__section" role="group" :aria-label="copy.documentLayout">
      <p class="settings-menu__label">{{ copy.documentLayout }}</p>
      <BaseButton
        v-for="option in ([['stacked', copy.stackedLayout], ['split', copy.splitLayout]] as const)"
        :key="option[0]"
        class="settings-menu__option"
        :aria-pressed="layout === option[0]"
        @click="emit('update:layout', option[0])"
      >
        <span>{{ option[1] }}</span>
        <span v-if="layout === option[0]" class="settings-menu__check" aria-hidden="true">✓</span>
      </BaseButton>
    </div>
  </div>
</template>

<style scoped>
.settings-menu {
  position: absolute;
  z-index: 2;
  inset-block-start: calc(100% + var(--space-2));
  right: 0;
  display: grid;
  width: 13rem;
  gap: var(--space-3);
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-md);
  padding: var(--space-3);
  background: var(--color-elevated);
  box-shadow: var(--shadow-menu);
}

.settings-menu__section {
  display: grid;
  gap: var(--space-1);
}

.settings-menu__label {
  margin: 0;
  padding: var(--space-1) var(--space-2);
  color: var(--color-secondary-text);
  font-size: var(--font-size-small);
  font-weight: var(--font-weight-medium);
  text-align: start;
}

.settings-menu__option {
  width: 100%;
  justify-content: space-between;
  border-color: transparent;
  text-align: start;
}

.settings-menu__option[aria-pressed="true"] {
  background: var(--color-surface);
}

.settings-menu__check {
  color: var(--color-success);
}
</style>
