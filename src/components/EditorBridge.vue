<script lang="ts">
import { defineComponent, watch } from 'vue';
import { useDocxEditor } from '@docx-editor.dev/vue';
import type { DocxEditorInstance } from '@docx-editor.dev/core';

export default defineComponent({
  name: 'EditorBridge',
  emits: {
    instance: (_editor: DocxEditorInstance | null) => true,
  },
  setup(_props, { emit }) {
    const editor = useDocxEditor();
    watch(
      editor,
      (value) => {
        if (value) emit('instance', value);
      },
      { immediate: true },
    );
    return () => null;
  },
});
</script>
