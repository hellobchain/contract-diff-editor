import type { Side } from '../diff/locate';
import { getLang, subscribeLang } from '../i18n';
import {
  handleAcceptAll,
  handleAcceptRight,
  handleExport,
  handleExportReport,
  handleKeepAll,
  handleKeepLeft,
  onCompanyInput,
  onLangChange,
  onRuleChange,
  openFile,
  recompute,
  scheduleRecompute,
  step,
  switchPane,
} from './actions';
import { renderCards, scheduleCardUpdate } from './cards';
import { hooks } from './hooks';
import { createPane, loadPaneDocument, renderPane, setPaneLanguage, type Pane } from './pane';
import { createShell } from './shell';
import { notify, runtime, state, subscribe } from './state';
import { rebindScrollSync } from './sync';

export function mountApp(root: HTMLElement): void {
  const shell = createShell({
    onFile: (side, file) => {
      void openFile(side, file);
    },
    onExport: () => {
      void handleExport();
    },
    onLang: onLangChange,
    onStep: step,
    onAcceptRight: () => {
      void handleAcceptRight();
    },
    onAcceptAll: () => {
      void handleAcceptAll();
    },
    onKeepLeft: handleKeepLeft,
    onKeepAll: handleKeepAll,
    onRecompute: () => recompute(true),
    onReport: handleExportReport,
    onRule: onRuleChange,
    onCompany: onCompanyInput,
    onSwitchPane: switchPane,
  });

  const panes: Record<Side, Pane> = { left: createPane('left'), right: createPane('right') };
  runtime.paneEls.left = panes.left.root;
  runtime.paneEls.right = panes.right.root;
  shell.panes.append(panes.left.root, panes.right.root);

  const closeCards = (): void => {
    state.cardOpen = false;
    notify();
  };

  hooks.scheduleCards = () => scheduleCardUpdate(shell.root, closeCards);
  hooks.closeCards = closeCards;
  hooks.loadDocument = (side, bytes) => loadPaneDocument(panes[side], bytes);
  hooks.onEditor = (side, editor) => {
    if (side === 'left') {
      state.leftEditor = editor;
      state.leftReady = false;
    } else {
      state.rightEditor = editor;
      state.rightReady = false;
    }
    recompute();
  };
  hooks.onReady = (side) => {
    if (side === 'left') state.leftReady = true;
    else state.rightReady = true;
    notify();
  };
  hooks.onChange = () => scheduleRecompute();
  hooks.onPaneLayout = () => {
    rebindScrollSync();
    notify();
  };

  subscribeLang(() => {
    state.lang = getLang();
    setPaneLanguage(panes.left);
    setPaneLanguage(panes.right);
    recompute();
  });

  const debug = import.meta.env.DEV || import.meta.env.VITE_E2E === '1';

  subscribe(() => {
    shell.render(state);
    renderPane(panes.left);
    renderPane(panes.right);
    renderCards(shell.root, closeCards);
    if (debug) {
      (window as unknown as { __cd?: unknown }).__cd = {
        left: state.leftEditor,
        right: state.rightEditor,
        paraIds: runtime.paraIdMaps,
        diff: state.diff,
      };
    }
  });

  state.editorModuleReady = true;
  root.replaceChildren(shell.root);
  notify();
}
