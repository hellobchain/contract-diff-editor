import '@docx-editor.dev/core/styles/editor.css';
import { createDocxEditor } from '@docx-editor.dev/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core';

export interface MountOptions {
  bytes: ArrayBuffer;
  /** Element the paginated surface is painted into; must already be connected. */
  container: HTMLElement;
  locale: string;
  author: string;
  onReady(): void;
  onChange(): void;
}

export interface MountedEditor {
  instance: DocxEditorInstance;
  setLanguage(locale: string, author: string): void;
  destroy(): void;
}

export function mountEditor(options: MountOptions): MountedEditor {
  let ready = false;
  const markReady = (): void => {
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
    setLanguage(locale: string, author: string): void {
      editor.setLocale(locale);
      editor.setAuthor(author);
    },
    destroy(): void {
      offChange();
      editor.detach();
      editor.destroy();
    },
  };
}
