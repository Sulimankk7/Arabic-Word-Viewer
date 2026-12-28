<script setup lang="ts">
import type { MessageState } from '../../types/ui'

defineProps<{
  state: MessageState
  title: string
  message: string
  fileName?: string
}>()
</script>

<template>
  <section
    class="status-message"
    :class="`status-message--${state}`"
    :role="state === 'error' ? 'alert' : 'status'"
    :aria-live="state === 'error' ? 'assertive' : 'polite'"
  >
    <span v-if="state === 'processing'" class="status-message__spinner" aria-hidden="true"></span>
    <span v-else class="status-message__error-icon" aria-hidden="true">!</span>
    <div class="status-message__content">
      <span v-if="fileName" class="status-message__file">{{ fileName }}</span>
      <p class="status-message__title">{{ title }}</p>
      <p class="status-message__detail">{{ message }}</p>
      <div v-if="state === 'processing'" class="status-message__track" aria-hidden="true">
        <span class="status-message__indeterminate"></span>
      </div>
    </div>
  </section>
</template>

<style scoped>
.status-message {
  display: flex;
  align-items: flex-start;
  gap: var(--space-3);
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-md);
  padding: var(--space-4);
  background: var(--color-surface);
}

.status-message--error {
  border-color: var(--color-error);
}

.status-message__spinner,
.status-message__error-icon {
  display: grid;
  width: 1.25rem;
  height: 1.25rem;
  flex: 0 0 auto;
  place-items: center;
  color: var(--color-error);
}

.status-message__spinner {
  border: 2px solid var(--color-border);
  border-block-start-color: var(--color-primary);
  border-radius: 50%;
  animation: status-spin 800ms linear infinite;
}

.status-message__error-icon {
  border: var(--border-width-default) solid currentColor;
  border-radius: 50%;
  font-size: var(--font-size-small);
  font-weight: var(--font-weight-bold);
}

.status-message__content {
  min-width: 0;
  flex: 1;
}

.status-message__file,
.status-message__title,
.status-message__detail {
  display: block;
  overflow-wrap: anywhere;
}

.status-message__file,
.status-message__detail {
  color: var(--color-secondary-text);
  font-size: var(--font-size-small);
}

.status-message__title {
  color: var(--color-primary-text);
  font-size: var(--font-size-body);
  font-weight: var(--font-weight-medium);
}

.status-message__track {
  height: 0.25rem;
  overflow: hidden;
  margin-block-start: var(--space-3);
  border-radius: var(--radius-pill);
  background: var(--color-border);
}

.status-message__indeterminate {
  display: block;
  width: 35%;
  height: 100%;
  border-radius: inherit;
  background: var(--color-primary);
  animation: status-progress 1.2s ease-in-out infinite alternate;
}

@keyframes status-spin {
  to { transform: rotate(360deg); }
}

@keyframes status-progress {
  from { transform: translateX(-20%); }
  to { transform: translateX(200%); }
}

@media (prefers-reduced-motion: reduce) {
  .status-message__spinner,
  .status-message__indeterminate {
    animation: none;
  }
}
</style>
