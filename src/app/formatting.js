import { h, setClass, setDisabled, setText } from './dom.js';

/**
 * Font sizes offered in the WPS-style size dropdown, in points.
 */
const FONT_SIZES = [9, 10, 11, 12, 14, 16, 18, 22, 26, 36, 48];

/**
 * A short common font palette; the engine resolves families by name and falls back to the
 * document font when the family is unavailable, so an unavailable entry is harmless.
 */
const FONT_FAMILIES = [
  'SimSun',
  'SimHei',
  'KaiTi',
  'FangSong',
  'Microsoft YaHei',
  'Arial',
  'Calibri',
  'Times New Roman',
];

/** Preset `multiple` line-spacing factors (the unit the engine's dialog uses: lines). */
const LINE_SPACINGS = [
  { label: '1.0', value: 1 },
  { label: '1.15', value: 1.15 },
  { label: '1.5', value: 1.5 },
  { label: '2.0', value: 2 },
];

/** Align cells in DOM order, aligned left-to-right. */
const ALIGNS = ['left', 'center', 'right', 'justify'];

/**
 * The collapsible "开始/插入/布局" formatting sidebar.
 *
 * It renders from the same `current` truth as the rest of the shell, applies commands through
 * the active surface editor's `exec`, and mirrors the live selection formatting back onto the
 * controls on `editor.on('selectionChange')`.
 *
 * `opts.getEditor()` returns the editor the panel should target (called per-use so it always
 * reflects the active pane); `opts.getDisabled()` gates the controls (no document loaded, or
 * editing locked); `opts.onCommand(intent)` hands the intent to the caller (actions) to apply.
 */
export function createFormattingPanel(opts, ctx) {
  const t = ctx.i18n.t;
  let editor = null;
  let offSelection = null;
  let expanded = false;
  // The whole panel is hidden by default so the document editor keeps the full height; the
  // host reveals it via `setVisible(true)` (e.g. a toolbar toggle). `expanded` only controls
  // whether the body is shown once the panel is visible.
  let visible = false;

  const makeToggle = (label, kind) =>
    h('button', {
      class: 'fmt-btn',
      attrs: { type: 'button', 'aria-pressed': 'false', title: label },
      on: { click: () => opts.onCommand({ toggle: kind }) },
    });

  const boldBtn = makeToggle(t('fmt.bold'), 'bold');
  const italicBtn = makeToggle(t('fmt.italic'), 'italic');
  const underlineBtn = makeToggle(t('fmt.underline'), 'underline');
  const strikeBtn = makeToggle(t('fmt.strike'), 'strike');

  const fontSizeSelect = h('select', {
    class: 'fmt-select fmt-select--size',
    attrs: { title: t('fmt.size') },
    on: { change: () => opts.onCommand({ fontSizePt: Number(fontSizeSelect.value) }) },
  });
  fontSizeSelect.append(
    ...FONT_SIZES.map((size) =>
      h('option', { attrs: { value: String(size) }, text: String(size) }),
    ),
  );

  const fontFamilySelect = h('select', {
    class: 'fmt-select fmt-select--font',
    attrs: { title: t('fmt.font') },
    on: { change: () => opts.onCommand({ fontFamily: fontFamilySelect.value }) },
  });
  fontFamilySelect.append(
    ...FONT_FAMILIES.map((family) => h('option', { attrs: { value: family }, text: family })),
  );

  const alignButtons = {};
  for (const align of ALIGNS) {
    alignButtons[align] = h('button', {
      class: 'fmt-btn fmt-btn--align',
      attrs: { type: 'button', 'data-align': align, 'aria-pressed': 'false', title: t(`fmt.align.${align}`) },
      on: { click: () => opts.onCommand({ align }) },
    });
  }

  const indentUpBtn = h('button', {
    class: 'fmt-btn',
    attrs: { type: 'button', title: t('fmt.indentIncrease') },
    on: { click: () => opts.onCommand({ indent: 'increase' }) },
  });
  const indentDownBtn = h('button', {
    class: 'fmt-btn',
    attrs: { type: 'button', title: t('fmt.indentDecrease') },
    on: { click: () => opts.onCommand({ indent: 'decrease' }) },
  });

  const lineSpacingSelect = h('select', {
    class: 'fmt-select fmt-select--spacing',
    attrs: { title: t('fmt.lineSpacing') },
    on: {
      change: () =>
        opts.onCommand({ lineSpacing: { rule: 'multiple', value: Number(lineSpacingSelect.value) } }),
    },
  });
  lineSpacingSelect.append(
    ...LINE_SPACINGS.map((entry) =>
      h('option', { attrs: { value: String(entry.value) }, text: entry.label }),
    ),
  );

  const bulletBtn = h('button', {
    class: 'fmt-btn',
    attrs: { type: 'button', 'aria-pressed': 'false', title: t('fmt.listBullet') },
    on: { click: () => opts.onCommand({ list: 'bullet' }) },
  });
  const orderedBtn = h('button', {
    class: 'fmt-btn',
    attrs: { type: 'button', 'aria-pressed': 'false', title: t('fmt.listOrdered') },
    on: { click: () => opts.onCommand({ list: 'ordered' }) },
  });

  const colorInput = h('input', {
    class: 'fmt-color',
    attrs: { type: 'color', title: t('fmt.color') },
    on: { input: () => opts.onCommand({ color: colorInput.value }) },
  });

  const clearBtn = h('button', {
    class: 'fmt-btn fmt-btn--clear',
    attrs: { type: 'button', title: t('fmt.clear') },
    on: { click: () => opts.onCommand({ clear: true }) },
  });

  const row = (label, controls) =>
    h('div', {
      class: 'fmt-group',
      children: [
        h('span', { class: 'fmt-label', text: label }),
        h('div', { class: 'fmt-controls', children: controls }),
      ],
    });

  const content = h('div', {
    class: 'fmt-panel__body',
    children: [
      row(t('fmt.char'), [boldBtn, italicBtn, underlineBtn, strikeBtn, colorInput, clearBtn]),
      row(t('fmt.font'), [fontFamilySelect, fontSizeSelect]),
      row(t('fmt.para'), [
        alignButtons.left,
        alignButtons.center,
        alignButtons.right,
        alignButtons.justify,
        indentDownBtn,
        indentUpBtn,
        lineSpacingSelect,
      ]),
      row(t('fmt.list'), [bulletBtn, orderedBtn]),
    ],
  });

  const toggleBtn = h('button', {
    class: 'fmt-toggle',
    attrs: { type: 'button', 'aria-expanded': 'false' },
    on: { click: togglePanel },
  });

  const root = h('div', {
    class: 'fmt-panel',
    attrs: { 'data-testid': 'formatting-panel', hidden: '' },
    children: [h('div', { class: 'fmt-panel__head', children: [toggleBtn] }), content],
  });

  function togglePanel() {
    expanded = !expanded;
    setClass(root, 'fmt-panel--open', expanded);
    toggleBtn.setAttribute('aria-expanded', String(expanded));
  }

  /** Show/hide the whole panel; the host wires this to a toolbar toggle. */
  function setVisible(next) {
    visible = Boolean(next);
    root.hidden = !visible;
  }

  /** Reflect the live selection formatting onto the controls (no re-render needed). */
  function syncSelection() {
    if (!editor) return;

    const active = (mark) => {
      try {
        return Boolean(editor.isActive({ type: 'toggleMark', mark }));
      } catch {
        return false;
      }
    };
    const setToggle = (button, mark) => {
      const on = active(mark);
      setClass(button, 'fmt-btn--active', on);
      button.setAttribute('aria-pressed', String(on));
    };
    setToggle(boldBtn, 'bold');
    setToggle(italicBtn, 'italic');
    setToggle(underlineBtn, 'underline');
    setToggle(strikeBtn, 'strike');

    let fmt = null;
    try {
      fmt = editor.query({ type: 'selectionFormatting' }) ?? null;
    } catch {
      fmt = null;
    }
    if (!fmt) return;

    if (typeof fmt.fontSizePt === 'number' && Number.isFinite(fmt.fontSizePt)) {
      if ([...fontSizeSelect.options].some((o) => o.value === String(fmt.fontSizePt))) {
        fontSizeSelect.value = String(fmt.fontSizePt);
      }
    }
    if (typeof fmt.fontFamily === 'string') {
      if ([...fontFamilySelect.options].some((o) => o.value === fmt.fontFamily)) {
        fontFamilySelect.value = fmt.fontFamily;
      }
    }
    if (typeof fmt.color === 'string' && /^#[0-9a-fA-F]{6}$/.test(fmt.color)) {
      colorInput.value = fmt.color;
    }
    for (const align of ALIGNS) alignButtons[align].setAttribute('aria-pressed', 'false');
    if (typeof fmt.alignment === 'string' && alignButtons[fmt.alignment]) {
      alignButtons[fmt.alignment].setAttribute('aria-pressed', 'true');
    }
  }

  /** Bind/unbind the live selection listener when the target editor changes. */
  function attachEditor(next) {
    if (next === editor) return;
    if (offSelection) offSelection();
    offSelection = null;
    editor = next;
    if (editor) offSelection = editor.on('selectionChange', syncSelection);
    syncSelection();
  }

  function render(_current) {
    setText(toggleBtn, t('fmt.toggle'));
    attachEditor(opts.getEditor?.() ?? null);
    const disabled = opts.getDisabled?.() ?? false;
    for (const control of root.querySelectorAll('button, select, input')) {
      setDisabled(control, disabled);
    }
    syncSelection();
  }

  function dispose() {
    if (offSelection) offSelection();
    offSelection = null;
    editor = null;
  }

  return { root, render, dispose, setVisible };
}