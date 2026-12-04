import type { Side } from '../diff/locate';
import { formatSimilarity } from '../diff/similarity';
import { LANGS, type Lang } from '../i18n';
import { renderMessage } from '../i18nMessage';
import type { AppContext } from './context';
import { activeChunk, activeIndex, activeLabel, snippet } from './derive';
import { h, replaceChildren, setClass, setDisabled, setText } from './dom';
import type { AppState } from './state';

export type RuleName = 'whitespace' | 'fullwidth' | 'dates' | 'companyNames' | 'headersFooters';

export interface ShellHandlers {
  onFile(side: Side, file: File | null): void;
  onExport(side: Side): void;
  onExportRev(side: Side): void;
  onLang(code: Lang): void;
  onStep(direction: 1 | -1): void;
  onAcceptRight(): void;
  onAcceptAll(): void;
  onKeepLeft(): void;
  onKeepAll(): void;
  onRecompute(): void;
  onReport(): void;
  onToggleSync(): void;
  onToggleAutosave(): void;
  onRule(name: RuleName, checked: boolean): void;
  onCompany(value: string): void;
  onSwitchPane(side: Side): void;
}

export interface Shell {
  root: HTMLElement;
  panes: HTMLElement;
  fallback: HTMLElement;
  detailHost: HTMLElement;
  render(current: AppState): void;
}

interface RuleControl {
  name: RuleName;
  label: HTMLElement;
  text: HTMLElement;
  input: HTMLInputElement;
}

function ruleControl(name: RuleName, handlers: ShellHandlers): RuleControl {
  const text = h('span');
  const input = h('input', {
    attrs: { type: 'checkbox' },
    on: {
      change: (event) => handlers.onRule(name, (event.currentTarget as HTMLInputElement).checked),
    },
  });
  const label = h('label', { children: [input, text] });
  return { name, label, text, input };
}

export function createShell(ctx: AppContext, handlers: ShellHandlers): Shell {
  const title = h('h1');
  const subtitle = h('p');

  const leftInput = h('input', {
    attrs: { type: 'file', accept: '.docx,.doc' },
    on: {
      change: (event) => {
        const input = event.currentTarget as HTMLInputElement;
        handlers.onFile('left', input.files?.[0] ?? null);
        input.value = '';
      },
    },
  });
  const rightInput = h('input', {
    attrs: { type: 'file', accept: '.docx,.doc' },
    on: {
      change: (event) => {
        const input = event.currentTarget as HTMLInputElement;
        handlers.onFile('right', input.files?.[0] ?? null);
        input.value = '';
      },
    },
  });
  const openLeftText = h('span');
  const openRightText = h('span');

  const exportButtons = (['left', 'right'] as const).map((side) => ({
    side,
    button: h('button', {
      class: 'primary',
      on: { click: () => handlers.onExport(side) },
    }),
  }));
  const exportRevButtons = (['left', 'right'] as const).map((side) => ({
    side,
    button: h('button', {
      class: 'primary',
      on: { click: () => handlers.onExportRev(side) },
    }),
  }));

  const langButtons = LANGS.map((code) => ({
    code,
    button: h('button', {
      class: 'lang-btn',
      on: { click: () => handlers.onLang(code) },
    }),
  }));
  const langGroup = h('div', {
    class: 'lang-switch',
    attrs: { role: 'group' },
    children: langButtons.map((entry) => entry.button),
  });

  const header = h('header', {
    class: 'app-header',
    children: [
      h('div', { class: 'brand', children: [title, subtitle] }),
      h('div', {
        class: 'file-bar',
        children: [
          h('label', { class: 'file-button', children: [openLeftText, leftInput] }),
          h('label', { class: 'file-button', children: [openRightText, rightInput] }),
          ...exportButtons.map((entry) => entry.button),
          ...exportRevButtons.map((entry) => entry.button),
          langGroup,
        ],
      }),
    ],
  });

  const chips = {
    modified: h('span', { class: 'chip chip--modified' }),
    added: h('span', { class: 'chip chip--added' }),
    deleted: h('span', { class: 'chip chip--deleted' }),
    formatted: h('span', { class: 'chip chip--format' }),
    total: h('span', { class: 'chip' }),
    groups: h('span', { class: 'chip chip--muted' }),
    kept: h('span', { class: 'chip chip--kept' }),
    similarity: h('span', { class: 'chip chip--similarity' }),
  };

  const prevButton = h('button', { on: { click: () => handlers.onStep(-1) } });
  const nextButton = h('button', { on: { click: () => handlers.onStep(1) } });
  const navCount = h('span', { class: 'nav-count' });

  const acceptButton = h('button', {
    class: 'primary',
    on: { click: () => handlers.onAcceptRight() },
  });
  const acceptAllButton = h('button', { on: { click: () => handlers.onAcceptAll() } });
  const keepButton = h('button', { on: { click: () => handlers.onKeepLeft() } });
  const keepAllButton = h('button', { on: { click: () => handlers.onKeepAll() } });
  const recomputeButton = h('button', { on: { click: () => handlers.onRecompute() } });
  const reportButton = h('button', { on: { click: () => handlers.onReport() } });
  const syncButton = h('button', {
    class: 'toggle',
    attrs: { type: 'button' },
    on: { click: () => handlers.onToggleSync() },
  });
  const autosaveButton = h('button', {
    class: 'toggle',
    attrs: { type: 'button' },
    on: { click: () => handlers.onToggleAutosave() },
  });

  const ruleControls = [
    ruleControl('whitespace', handlers),
    ruleControl('fullwidth', handlers),
    ruleControl('dates', handlers),
    ruleControl('companyNames', handlers),
  ];
  const companyInput = h('input', {
    class: 'company-input',
    on: {
      input: (event) => handlers.onCompany((event.currentTarget as HTMLInputElement).value),
    },
  });
  const storyControl = ruleControl('headersFooters', handlers);

  const toolbar = h('div', {
    class: 'toolbar',
    children: [
      h('div', {
        class: 'toolbar-row toolbar-row--main',
        children: [
          h('div', { class: 'stats', children: Object.values(chips) }),
          h('div', { class: 'toolbar-sep', attrs: { 'aria-hidden': 'true' } }),
          h('div', { class: 'nav-group', children: [prevButton, navCount, nextButton] }),
          h('div', { class: 'toolbar-sep', attrs: { 'aria-hidden': 'true' } }),
          h('div', {
            class: 'action-group',
            children: [
              acceptButton,
              acceptAllButton,
              keepButton,
              keepAllButton,
              recomputeButton,
              reportButton,
              syncButton,
              autosaveButton,
            ],
          }),
        ],
      }),
      h('div', {
        class: 'toolbar-row toolbar-row--rules',
        children: [
          h('div', {
            class: 'rules',
            children: [
              ...ruleControls.map((control) => control.label),
              companyInput,
              storyControl.label,
            ],
          }),
        ],
      }),
    ],
  });

  const detailHost = h('div');

  const tabButtons = (['left', 'right'] as const).map((side) => ({
    side,
    button: h('button', { on: { click: () => handlers.onSwitchPane(side) } }),
  }));
  const tabsGroup = h('div', {
    class: 'mobile-pane-tabs',
    attrs: { role: 'group' },
    children: tabButtons.map((entry) => entry.button),
  });

  const fallback = h('div', { class: 'panes-fallback' });
  const panes = h('main', { class: 'panes panes--mobile-left', children: [fallback] });

  const statusMessage = h('span', {
    class: 'status-message',
    attrs: { role: 'status', 'aria-live': 'polite' },
  });
  const statusMeta = h('span', { class: 'status-meta' });

  const root = h('div', {
    class: 'app',
    children: [header, toolbar, detailHost, tabsGroup, panes, h('footer', {
      class: 'status-bar',
      children: [statusMessage, statusMeta],
    })],
  });

  const shell: Shell = { root, panes, fallback, detailHost, render: () => {} };

  const render = (current: AppState): void => {
    const t = ctx.i18n.t;
    document.documentElement.lang = current.lang === 'zh' ? 'zh-CN' : 'en';
    document.title = t('app.title');

    setText(title, t('app.title'));
    setText(subtitle, t('app.subtitle'));
    setText(openLeftText, t('file.openLeft'));
    setText(openRightText, t('file.openRight'));
    for (const entry of exportButtons) {
      const editor = entry.side === 'left' ? current.leftEditor : current.rightEditor;
      setText(entry.button, t(entry.side === 'left' ? 'file.exportLeft' : 'file.exportRight'));
      setDisabled(entry.button, current.busy || !editor);
    }
    for (const entry of exportRevButtons) {
      const editor = entry.side === 'left' ? current.leftEditor : current.rightEditor;
      setText(
        entry.button,
        t(entry.side === 'left' ? 'file.exportLeftRev' : 'file.exportRightRev'),
      );
      setDisabled(entry.button, current.busy || !editor);
    }

    langGroup.setAttribute('aria-label', t('app.langTitle'));
    for (const entry of langButtons) {
      const active = current.lang === entry.code;
      setText(entry.button, entry.code === 'zh' ? '中文' : 'EN');
      setClass(entry.button, 'lang-btn--active', active);
      entry.button.setAttribute('aria-pressed', String(active));
      entry.button.setAttribute('title', t('app.langTitle'));
    }

    const stats = current.diff?.stats;
    setText(chips.modified, t('stats.modified', { count: stats?.modified ?? 0 }));
    setText(chips.added, t('stats.added', { count: stats?.added ?? 0 }));
    setText(chips.deleted, t('stats.deleted', { count: stats?.deleted ?? 0 }));
    setText(chips.formatted, t('stats.formatted', { count: stats?.formatted ?? 0 }));
    setText(chips.total, t('stats.total', { count: stats?.total ?? 0 }));
    setText(chips.groups, t('stats.groups', { count: stats?.groups ?? 0 }));
    setText(chips.kept, t('stats.kept', { count: current.keptLeft.size }));
    chips.kept.hidden = current.keptLeft.size === 0;
    setText(
      chips.similarity,
      t('stats.similarity', { value: formatSimilarity(current.similarity?.ratio ?? 1) }),
    );
    chips.similarity.hidden = current.similarity === null;

    const hasChunks = Boolean(current.diff && current.diff.chunks.length > 0);
    const chunk = activeChunk(current);
    const index = activeIndex(current);

    setText(prevButton, t('nav.prev'));
    setText(nextButton, t('nav.next'));
    setDisabled(prevButton, !hasChunks);
    setDisabled(nextButton, !hasChunks);
    setText(
      navCount,
      current.diff && index >= 0
        ? `${index + 1} / ${current.diff.chunks.length}`
        : t('nav.placeholder'),
    );

    setText(acceptButton, t('action.accept'));
    setDisabled(acceptButton, !chunk || current.busy);
    setText(acceptAllButton, t('action.acceptAll'));
    acceptAllButton.setAttribute('title', t('action.acceptAllTitle'));
    setDisabled(acceptAllButton, !hasChunks || current.busy);
    setText(keepButton, t('action.keep'));
    setDisabled(keepButton, !chunk || current.busy);
    setText(keepAllButton, t('action.keepAll'));
    keepAllButton.setAttribute('title', t('action.keepAllTitle'));
    setDisabled(keepAllButton, !hasChunks || current.busy);
    setText(recomputeButton, t('action.recompute'));
    setDisabled(recomputeButton, !current.leftEditor || !current.rightEditor);
    setText(reportButton, t('action.report'));
    setDisabled(reportButton, !hasChunks || current.busy);

    setText(syncButton, t(current.syncScroll ? 'action.syncScrollOn' : 'action.syncScrollOff'));
    syncButton.setAttribute('aria-pressed', String(current.syncScroll));
    syncButton.setAttribute('title', t('action.syncScrollTitle'));

    setText(
      autosaveButton,
      t(current.autosaveEnabled ? 'action.autosaveOn' : 'action.autosaveOff'),
    );
    autosaveButton.setAttribute('aria-pressed', String(current.autosaveEnabled));
    autosaveButton.setAttribute('title', t('action.autosaveTitle'));

    const ruleText: Record<RuleName, string> = {
      whitespace: t('rules.whitespace'),
      fullwidth: t('rules.fullwidth'),
      dates: t('rules.dates'),
      companyNames: t('rules.companyNames'),
      headersFooters: t('rules.headersFooters'),
    };
    for (const control of [...ruleControls, storyControl]) {
      setText(control.text, ruleText[control.name]);
      const checked =
        control.name === 'headersFooters'
          ? current.includeHeadersFooters
          : current.rules[control.name];
      if (control.input.checked !== checked) control.input.checked = checked;
    }
    companyInput.setAttribute('placeholder', t('rules.companyPlaceholder'));
    if (companyInput.value !== current.companyText) companyInput.value = current.companyText;

    if (chunk) {
      const detail = h('div', {
        class: `detail-bar detail-bar--${chunk.kind}`,
        attrs: { 'aria-live': 'polite' },
        children: [
          h('span', { class: 'detail-kind', text: activeLabel(current, t) ?? '' }),
          h('div', {
            class: 'detail-texts',
            children: [
              chunk.left
                ? h('span', {
                    class: 'detail-left',
                    children: [h('em', { text: t('detail.left') }), ` ${snippet(chunk.left.text, t)}`],
                  })
                : null,
              chunk.right
                ? h('span', {
                    class: 'detail-right',
                    children: [h('em', { text: t('detail.right') }), ` ${snippet(chunk.right.text, t)}`],
                  })
                : null,
              chunk.formatChanged
                ? h('span', {
                    class: 'detail-format',
                    text: t('detail.formatWith', {
                      summary: chunk.formatSummary || t('detail.formatFallback'),
                    }),
                  })
                : null,
            ],
          }),
        ],
      });
      replaceChildren(detailHost, [detail]);
    } else {
      replaceChildren(detailHost, []);
    }

    tabsGroup.setAttribute('aria-label', t('mobile.tabsTitle'));
    for (const entry of tabButtons) {
      const active = current.activePane === entry.side;
      setText(entry.button, entry.side === 'left' ? t('mobile.left') : t('mobile.right'));
      setClass(entry.button, 'active', active);
      entry.button.setAttribute('aria-pressed', String(active));
    }

    panes.className = `panes panes--mobile-${current.activePane}`;
    setText(fallback, t('pane.editorLoading'));
    fallback.hidden = current.editorModuleReady;

    setText(statusMessage, renderMessage(current.statusMessage, t));
    setText(
      statusMeta,
      t('status.paragraphs', {
        left: current.paragraphCounts.left,
        right: current.paragraphCounts.right,
        state: current.syncEnabled ? t('status.syncOn') : t('status.syncOff'),
      }),
    );
  };

  shell.render = render;
  return shell;
}
