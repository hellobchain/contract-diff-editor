<script setup lang="ts">
import '@docx-editor.dev/core/styles/editor.css';
import { DocxEditor } from '@docx-editor.dev/vue';
import type { DocxEditorInstance } from '@docx-editor.dev/core';
import { computed, onBeforeUnmount, onMounted, ref, watch } from 'vue';
import { t } from '../i18n';
import { useLang } from '../i18nVue';
import EditorBridge from './EditorBridge.vue';
import type { ReviewMeta } from '../docx/review';

const { Root, Viewport, Content } = DocxEditor;

const props = defineProps<{
  side: 'left' | 'right';
  title: string;
  hint: string;
  fileName: string | null;
  bytes: ArrayBuffer | null;
  documentKey: number;
  reviewMeta?: ReviewMeta | null;
}>();

const emit = defineEmits<{
  (event: 'instance', editor: DocxEditorInstance | null): void;
  (event: 'changed'): void;
  (event: 'pane-el', element: HTMLElement | null): void;
}>();

const lang = useLang();
const ready = ref(false);
const paneEl = ref<HTMLElement | null>(null);

const reviewText = computed(() => {
  const meta = props.reviewMeta;
  if (!meta || (meta.revisions <= 0 && meta.comments <= 0)) return null;
  const parts: string[] = [];
  if (meta.revisions > 0) parts.push(t('pane.revisions', { count: meta.revisions }));
  if (meta.comments > 0) parts.push(t('pane.comments', { count: meta.comments }));
  return parts.join(' · ');
});

watch(
  () => props.documentKey,
  () => {
    ready.value = false;
  },
);

onMounted(() => {
  emit('pane-el', paneEl.value);
});

onBeforeUnmount(() => {
  emit('pane-el', null);
});
</script>

<template>
  <section ref="paneEl" class="pane" :data-side="props.side">
    <header class="pane-head">
      <div class="pane-title">
        <span class="pane-name">{{ props.title }}</span>
        <span v-if="props.fileName" class="pane-file" :title="props.fileName">
          {{ props.fileName }}
        </span>
        <span v-if="reviewText" class="pane-review" :title="t('pane.reviewTitle')">
          {{ reviewText }}
        </span>
      </div>
      <span :class="ready ? 'pane-badge pane-badge--ready' : 'pane-badge'">
        {{ ready ? t('pane.ready') : t('pane.notLoaded') }}
      </span>
    </header>
    <div class="pane-body">
      <Root
        v-if="props.bytes"
        :key="props.documentKey"
        :document="props.bytes"
        mode="edit"
        zoom-mode="auto"
        :locale="lang === 'zh' ? 'zh-CN' : 'en-US'"
        :author="t('pane.author')"
        @ready="ready = true"
        @change="emit('changed')"
      >
        <EditorBridge @instance="emit('instance', $event)" />
        <Viewport class="pane-viewport">
          <Content />
        </Viewport>
      </Root>
      <div v-else class="pane-empty">{{ props.hint }}</div>
      <div v-if="props.bytes && !ready" class="pane-loading" role="status">
        <span class="sr-only">{{ t('pane.loading') }}</span>
        <div class="pane-skeleton" aria-hidden="true">
          <span
            v-for="line in 9"
            :key="line"
            :class="['skeleton-line', { 'skeleton-line--short': line % 3 === 0 }]"
          ></span>
        </div>
      </div>
    </div>
  </section>
</template>
