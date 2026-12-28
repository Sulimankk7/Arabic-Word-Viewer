<script setup lang="ts">
withDefaults(
  defineProps<{
    variant?: 'primary' | 'secondary' | 'icon'
    type?: 'button' | 'submit' | 'reset'
    ariaLabel?: string
  }>(),
  { variant: 'secondary', type: 'button' },
)
</script>

<template>
  <button :class="['base-button', `base-button--${variant}`]" :type="type" :aria-label="ariaLabel">
    <slot />
  </button>
</template>

<style scoped>
.base-button {
  display: inline-flex;
  min-height: 2.125rem;
  align-items: center;
  justify-content: center;
  gap: var(--space-2);
  border: var(--border-width-default) solid var(--color-border);
  border-radius: var(--radius-md);
  padding: 0.45rem 0.875rem;
  background: var(--color-elevated);
  color: var(--color-primary-text);
  font-size: var(--font-size-button);
  font-weight: var(--font-weight-medium);
  line-height: var(--line-height-normal);
  transition: background-color 140ms ease, border-color 140ms ease;
}

.base-button:hover {
  background: var(--color-surface);
}

.base-button--primary {
  border-color: var(--color-primary);
  background: var(--color-primary);
  color: var(--color-on-primary);
}

.base-button--primary:hover {
  border-color: var(--color-primary-hover);
  background: var(--color-primary-hover);
}

.base-button--icon {
  width: 2.125rem;
  padding: 0;
}
</style>
