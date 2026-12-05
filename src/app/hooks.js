/**
 * Cross-module callbacks. `app.js` installs the implementations once the shell and panes
 * exist; the other modules only call them, which keeps the import graph acyclic.
 */

export function createHooks() {
  return {
    onEditor: () => {},
    onReady: () => {},
    onChange: () => {},
    onPaneLayout: () => {},
    onDiffComputed: () => {},
    onClickBlock: () => {},
    loadDocument: async () => {},
    scheduleCards: () => {},
    closeCards: () => {},
  };
}
