import '@docx-editor.dev/core/styles/editor.css';
import { createDocxEditor } from '@docx-editor.dev/core';

export function mountEditor(options) {
  let ready = false;
  const markReady = () => {
    if (ready) return;
    ready = true;
    options.onReady();
  };

  const editor = createDocxEditor({
    document: options.bytes,
    mode: 'edit',
    zoomMode: 'auto',
    locale: options.locale,
    author: options.author,
  });

  const offChange = editor.on('change', () => {
    markReady();
    options.onChange();
  });

  editor.attach(options.container);
  if (!editor.snapshot().isOpening) markReady();

  return {
    instance: editor,
    setLanguage(locale, author) {
      editor.setLocale(locale);
      editor.setAuthor(author);
    },
    destroy() {
      offChange();
      editor.detach();
      editor.destroy();
    },
  };
}
