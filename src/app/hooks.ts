import type { DocxEditorInstance } from '@docx-editor.dev/core';
import type { Side } from '../diff/locate';

/**
 * Cross-module callbacks. `app.ts` installs the implementations once the shell and panes
 * exist; the other modules only call them, which keeps the import graph acyclic.
 */
export interface AppHooks {
  /** The pane created (or tore down) an editor instance. */
  onEditor(side: Side, editor: DocxEditorInstance | null): void;
  /** The document finished opening and the pane badge can flip to ready. */
  onReady(side: Side): void;
  /** The editor reported a document change on the given side. */
  onChange(side: Side): void;
  /** The pane DOM changed, so scroll sync and card anchors must be re-resolved. */
  onPaneLayout(): void;
  /** Mounts a document into a pane. */
  loadDocument(side: Side, bytes: ArrayBuffer): Promise<void>;
  /** Recomputes both card positions on the next frame. */
  scheduleCards(): void;
  closeCards(): void;
}

export function createHooks(): AppHooks {
  return {
    onEditor: () => {},
    onReady: () => {},
    onChange: () => {},
    onPaneLayout: () => {},
    loadDocument: async () => {},
    scheduleCards: () => {},
    closeCards: () => {},
  };
}
