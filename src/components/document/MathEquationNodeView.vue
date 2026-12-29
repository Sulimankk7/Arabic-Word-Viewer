<script setup lang="ts">
import { nextTick, onMounted, ref, watch } from 'vue'
import type { NodeViewProps } from '@tiptap/core'
import katex from 'katex'
import 'katex/dist/katex.min.css'
import { NodeViewWrapper } from '@tiptap/vue-3'

const props = defineProps<NodeViewProps>()

const renderer = ref<HTMLElement | null>(null)
const displayMode = props.node.type.name === 'blockEquation'

function renderEquation(): void {
  const element = renderer.value
  if (!element) return
  const latex = props.node.attrs['latex']
  element.replaceChildren()
  if (typeof latex !== 'string' || latex.length === 0 || latex.length > 10_000) {
    element.textContent = 'Equation unavailable'
    return
  }

  try {
    katex.render(latex, element, {
      displayMode,
      throwOnError: false,
      trust: false,
      strict: 'warn',
      maxExpand: 500,
      maxSize: 20,
      output: 'htmlAndMathml',
    })
  } catch {
    element.textContent = latex
  }
}

onMounted(renderEquation)
watch(() => props.node.attrs['latex'], async () => {
  await nextTick()
  renderEquation()
})
</script>

<template>
  <NodeViewWrapper
    :as="displayMode ? 'div' : 'span'"
    class="document-equation"
    :class="{ 'document-equation--block': displayMode }"
    dir="ltr"
    :data-awv-equation="displayMode ? 'block' : 'inline'"
    :data-awv-equation-source-format="node.attrs['equationSourceFormat'] === 'omml' ? 'omml' : undefined"
    :data-awv-omml-source="typeof node.attrs['originalOmml'] === 'string' ? node.attrs['originalOmml'] : undefined"
    :data-awv-equation-id="typeof node.attrs['equationId'] === 'string' ? node.attrs['equationId'] : undefined"
    contenteditable="false"
  >
    <span ref="renderer" class="document-equation__rendered" :aria-label="String(node.attrs['latex'] ?? 'Equation')"></span>
  </NodeViewWrapper>
</template>
