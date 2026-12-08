import { formatSimilarity } from '../diff/similarity.js';
import { LANGS } from '../i18n.js';
import { renderMessage } from '../i18nMessage.js';
import { activeChunk, activeIndex, activeLabel, snippet } from './derive.js';
import { h, replaceChildren, setClass, setDisabled, setText } from './dom.js';
import { createFormattingPanel } from './formatting.js';
import { createCommentsPanel } from './comments-panel.js';

function ruleControl(name, handlers) {
  const text = h('span');
  const input = h('input', {
    attrs: { type: 'checkbox' },
    on: {
      change: (event) => handlers.onRule(name, event.currentTarget.checked),
    },
  });
  const label = h('label', { children: [input, text] });
  return { name, label, text, input };
}

export function createShell(ctx, handlers) {
  const { capabilities } = ctx;
  const title = h('h1');
  const subtitle = h('p');

  const exportButtons = ['left', 'right'].map((side) => ({
    side,
    button: h('button', {
      class: 'primary',
      on: { click: () => handlers.onExport(side) },
    }),
  }));
  const exportRevButtons = ['left', 'right'].map((side) => ({
    side,
    button: h('button', {
      class: 'primary',
      on: { click: () => handlers.onExportRev(side) },
    }),
  }));
  const exportTextButtons = ['left', 'right'].map((side) => ({
    side,
    button: h('button', {
      class: 'primary',
      on: { click: () => handlers.onExportText(side) },
    }),
  }));
  const exportPdfButtons = ['left', 'right'].map((side) => ({
    side,
    button: h('button', {
      class: 'primary',
      on: { click: () => handlers.onExportPdf(side) },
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

  const fileBar = h('div', {
    class: 'file-bar',
    children: [
      ...exportButtons.map((entry) => entry.button),
      ...exportRevButtons.map((entry) => entry.button),
      ...exportTextButtons.map((entry) => entry.button),
      ...exportPdfButtons.map((entry) => entry.button),
      langGroup,
    ],
  });

  const header = h('header', {
    class: 'app-header',
    children: [
      h('div', { class: 'brand', children: [title, subtitle] }),
      fileBar,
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

  const ruleControls = [
    ruleControl('whitespace', handlers),
    ruleControl('fullwidth', handlers),
    ruleControl('dates', handlers),
    ruleControl('companyNames', handlers),
  ];
  const companyInput = h('input', {
    class: 'company-input',
    on: {
      input: (event) => handlers.onCompany(event.currentTarget.value),
    },
  });
  const storyControl = ruleControl('headersFooters', handlers);

  const actionGroup = h('div', {
    class: 'action-group',
    children: [
      acceptButton,
      acceptAllButton,
      keepButton,
      keepAllButton,
      recomputeButton,
      reportButton,
      syncButton,
    ],
  });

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
          actionGroup,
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

  // The formatting sidebar sits between the (comparison) toolbar and the panes. In `edit` mode
  // the comparison toolbar is hidden, so this panel becomes the primary editing chrome.
  const formatting = createFormattingPanel(
    {
      onCommand: (intent) => handlers.onFormat(intent),
      getEditor: () => {
        const side = ctx.runtime.fmtTarget ?? 'left';
        return side === 'left' ? ctx.state.leftEditor : ctx.state.rightEditor;
      },
      getDisabled: () => {
        const side = ctx.runtime.fmtTarget ?? 'left';
        const editor = side === 'left' ? ctx.state.leftEditor : ctx.state.rightEditor;
        return !capabilities.editable || !editor || ctx.state.busy;
      },
    },
    ctx,
  );

  // The comments sidebar mirrors the formatting panel and targets the same active pane.
  const comments = createCommentsPanel(
    {
      onCommand: (intent) => handlers.onComment(intent),
      getSide: () => ctx.runtime.fmtTarget ?? 'left',
      getEditor: () => {
        const side = ctx.runtime.fmtTarget ?? 'left';
        return side === 'left' ? ctx.state.leftEditor : ctx.state.rightEditor;
      },
      getDisabled: () => {
        const side = ctx.runtime.fmtTarget ?? 'left';
        const editor = side === 'left' ? ctx.state.leftEditor : ctx.state.rightEditor;
        return !capabilities.editable || !editor || ctx.state.busy;
      },
    },
    ctx,
  );

  // Both sidebars are hidden by default so the document editor keeps the full height; these
  // header toggles reveal them on demand (available in both compare and edit modes).
  const fmtToggle = h('button', {
    class: 'toggle panel-toggle',
    attrs: { type: 'button', 'aria-pressed': 'false' },
    on: {
      click: () => {
        const next = formatting.root.hidden;
        formatting.setVisible(next);
        fmtToggle.setAttribute('aria-pressed', String(next));
      },
    },
  });
  const cmToggle = h('button', {
    class: 'toggle panel-toggle',
    attrs: { type: 'button', 'aria-pressed': 'false' },
    on: {
      click: () => {
        const next = comments.root.hidden;
        comments.setVisible(next);
        cmToggle.setAttribute('aria-pressed', String(next));
      },
    },
  });
  fileBar.append(fmtToggle, cmToggle);

  const tabButtons = ['left', 'right'].map((side) => ({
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
    children: [
      header,
      toolbar,
      detailHost,
      formatting.root,
      comments.root,
      tabsGroup,
      panes,
      h('footer', {
        class: 'status-bar',
        children: [statusMessage, statusMeta],
      }),
    ],
  });

  const shell = { root, panes, fallback, detailHost, formatting, comments, render: () => {} };

  const render = (current) => {
    const t = ctx.i18n.t;
    const editMode = current.mode === 'edit';
    document.documentElement.lang = current.lang === 'zh' ? 'zh-CN' : 'en';
    document.title = t('app.title');

    // In single-document editing the whole comparison chrome is hidden: stats, diff
    // navigation, accept/keep/recompute/report, rule controls and the mobile pane tabs.
    toolbar.hidden = editMode;
    detailHost.hidden = editMode;
    tabsGroup.hidden = editMode;

    setText(title, t('app.title'));
    setText(subtitle, t('app.subtitle'));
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
    for (const entry of exportTextButtons) {
      const editor = entry.side === 'left' ? current.leftEditor : current.rightEditor;
      setText(
        entry.button,
        t(entry.side === 'left' ? 'file.exportLeftText' : 'file.exportRightText'),
      );
      setDisabled(entry.button, current.busy || !editor);
    }
    for (const entry of exportPdfButtons) {
      const editor = entry.side === 'left' ? current.leftEditor : current.rightEditor;
      setText(
        entry.button,
        t(entry.side === 'left' ? 'file.exportLeftPdf' : 'file.exportRightPdf'),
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

    // A chunk is "navigable" only when it is not kept-left. When every chunk has been kept
    // (or the diff is empty), prev/next and the batch actions are disabled instead of silently
    // doing nothing on click.
    const hasChunks = Boolean(
      current.diff && current.diff.chunks.some((c) => !current.keptLeft.has(c.id)),
    );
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
    setDisabled(acceptButton, !capabilities.resolve || !chunk || current.busy);
    setText(acceptAllButton, t('action.acceptAll'));
    acceptAllButton.setAttribute('title', t('action.acceptAllTitle'));
    setDisabled(acceptAllButton, !capabilities.resolve || !hasChunks || current.busy);
    setText(keepButton, t('action.keep'));
    setDisabled(keepButton, !capabilities.resolve || !chunk || current.busy);
    setText(keepAllButton, t('action.keepAll'));
    keepAllButton.setAttribute('title', t('action.keepAllTitle'));
    setDisabled(keepAllButton, !capabilities.resolve || !hasChunks || current.busy);
    setText(recomputeButton, t('action.recompute'));
    setDisabled(
      recomputeButton,
      !capabilities.recompute || !current.leftEditor || !current.rightEditor,
    );
    setText(reportButton, t('action.report'));
    setDisabled(reportButton, !hasChunks || current.busy);

    setText(syncButton, t(current.syncScroll ? 'action.syncScrollOn' : 'action.syncScrollOff'));
    syncButton.setAttribute('aria-pressed', String(current.syncScroll));
    syncButton.setAttribute('title', t('action.syncScrollTitle'));

    setText(fmtToggle, t('action.toggleFormat'));
    fmtToggle.setAttribute('title', t('action.toggleFormatTitle'));
    setText(cmToggle, t('action.toggleComments'));
    cmToggle.setAttribute('title', t('action.toggleCommentsTitle'));

    const ruleText = {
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
                    children: [
                      h('em', { text: t('detail.left') }),
                      ` ${snippet(chunk.left.text, t)}`,
                    ],
                  })
                : null,
              chunk.right
                ? h('span', {
                    class: 'detail-right',
                    children: [
                      h('em', { text: t('detail.right') }),
                      ` ${snippet(chunk.right.text, t)}`,
                    ],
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

    formatting.render(current);
    comments.render(current);

    setText(statusMessage, renderMessage(current.statusMessage, t));
    setText(
      statusMeta,
      editMode
        ? t('status.paragraphsEdit', { count: current.paragraphCounts.left })
        : t('status.paragraphs', {
            left: current.paragraphCounts.left,
            right: current.paragraphCounts.right,
            state: current.syncEnabled ? t('status.syncOn') : t('status.syncOff'),
          }),
    );
  };

  shell.render = render;
  return shell;
}
