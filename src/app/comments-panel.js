import { h, replaceChildren, setClass, setDisabled, setText } from './dom.js';

/**
 * The collapsible "批注" (comments) sidebar — mirror of `createFormattingPanel`.
 *
 * It lists the comments for the active pane, lets the user add/reply/resolve/delete, and locates
 * a comment's anchor on click. Data comes from `current.comments[side]` and the app-side
 * `current.commentResolved[side]` set; mutations go through `opts.onCommand(intent)` to actions.
 *
 * opts:
 *   getEditor()     -> active editor
 *   getSide()       -> 'left' | 'right' the panel targets
 *   getDisabled()   -> bool gate
 *   onCommand(intent) -> {add:text} | {reply:{id,text}} | {resolve:id} | {delete:id} | {locate:id}
 */
export function createCommentsPanel(opts, ctx) {
  const t = ctx.i18n.t;

  const fmtDate = (value) => {
    if (!value) return '';
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) return '';
    try {
      return date.toLocaleString(ctx.lang === 'zh' ? 'zh-CN' : 'en-US');
    } catch {
      return value;
    }
  };

  let expanded = false;
  // Hidden by default so the editor keeps the full height; revealed via `setVisible(true)`.
  let visible = false;

  const toggleBtn = h('button', {
    class: 'cm-toggle',
    attrs: { type: 'button', 'aria-expanded': 'false' },
    on: { click: togglePanel },
  });
  const countBadge = h('span', { class: 'cm-count-badge' });

  const addInput = h('textarea', {
    class: 'cm-add-input',
    attrs: { rows: 2, placeholder: '', 'aria-label': '' },
  });
  const addButton = h('button', {
    class: 'primary cm-add-btn',
    attrs: { type: 'button' },
    on: { click: submitAdd },
  });
  const addSection = h('div', { class: 'cm-add', children: [addInput, addButton] });

  const empty = h('div', { class: 'cm-empty' });
  const list = h('div', { class: 'cm-list' });

  const head = h('div', { class: 'cm-panel__head', children: [toggleBtn, countBadge] });

  const body = h('div', {
    class: 'cm-panel__body',
    children: [addSection, empty, list],
  });

  const root = h('div', {
    class: 'cm-panel',
    attrs: { 'data-testid': 'comments-panel', hidden: '' },
    children: [head, body],
  });

  function togglePanel() {
    expanded = !expanded;
    setClass(root, 'cm-panel--open', expanded);
    toggleBtn.setAttribute('aria-expanded', String(expanded));
  }

  /** Show/hide the whole panel; the host wires this to a toolbar toggle. */
  function setVisible(next) {
    visible = Boolean(next);
    root.hidden = !visible;
  }

  function submitAdd() {
    const value = addInput.value.trim();
    if (!value) return;
    opts.onCommand({ add: value });
    addInput.value = '';
  }

  /**
   * Build a visible comment (top-level or reply). Owns its reply input and action buttons; the
   * whole node is re-created on each render so labels always reflect the current locale.
   */
  function makeCommentNode(comment, resolved, isReply) {
    const replyInput = h('input', {
      class: 'cm-reply-input',
      attrs: { type: 'text', placeholder: t('cm.replyPlaceholder') },
    });
    const replySend = h('button', {
      class: 'cm-reply-send',
      attrs: { type: 'button' },
      on: { click: () => submitReply(replyInput, comment.id) },
    });
    const replyRow = h('div', { class: 'cm-reply-row hidden', children: [replyInput, replySend] });

    const replyBtn = h('button', {
      class: 'cm-act',
      attrs: { type: 'button' },
      on: { click: () => replyRow.classList.toggle('hidden') },
    });
    const resolveBtn = h('button', {
      class: 'cm-act cm-act--resolve',
      attrs: { type: 'button' },
      on: { click: () => opts.onCommand({ resolve: comment.id }) },
    });
    const deleteBtn = h('button', {
      class: 'cm-act cm-act--danger',
      attrs: { type: 'button' },
      on: { click: () => opts.onCommand({ delete: comment.id }) },
    });

    setText(replyBtn, isReply ? '' : t('cm.reply'));
    setText(
      resolveBtn,
      resolved ? t('cm.unresolve') : t('cm.resolve'),
    );
    setText(deleteBtn, isReply ? '' : t('cm.delete'));
    if (isReply) {
      // Replies only expose resolve; reply/delete on a reply thread happen on the parent.
      replyBtn.hidden = true;
      deleteBtn.hidden = true;
    }
    setText(replySend, t('cm.reply'));

    const node = h('div', {
      class: `cm-item${isReply ? ' cm-item--reply' : ''}`,
      attrs: { 'data-comment-id': String(comment.id) },
      children: [
        h('div', {
          class: 'cm-item__head',
          children: [
            h('span', { class: 'cm-item__author', text: comment.author || '—' }),
            h('span', { class: 'cm-item__date', text: fmtDate(comment.date) }),
            resolved
              ? h('span', { class: 'cm-item__resolved', text: t('cm.resolved') })
              : null,
          ],
        }),
        h('p', { class: 'cm-item__text', text: comment.text || '' }),
        h('div', { class: 'cm-item__actions', children: [replyBtn, resolveBtn, deleteBtn] }),
        replyRow,
      ],
    });
    node.onclick = (event) => {
      if (event.target.closest('.cm-act, .cm-reply-input, .cm-reply-send')) return;
      opts.onCommand({ locate: comment.id });
    };
    return node;
  }

  function submitReply(input, commentId) {
    const value = input.value.trim();
    if (!value) return;
    opts.onCommand({ reply: { id: commentId, text: value } });
  }

  function render(current) {
    const side = opts.getSide?.() ?? current.fmtTarget ?? 'left';
    const comments = current.comments?.[side] ?? [];
    const resolved = current.commentResolved?.[side] ?? new Set();

    setText(toggleBtn, t('cm.title'));
    setText(addButton, t('cm.add'));
    addInput.setAttribute('placeholder', t('cm.addPlaceholder'));
    addInput.setAttribute('aria-label', t('cm.addPlaceholder'));
    setText(countBadge, comments.length ? t('cm.status', { count: comments.length }) : '');
    setClass(empty, 'cm-empty--visible', comments.length === 0);
    setText(empty, t('cm.empty'));

    const disabled = opts.getDisabled?.() ?? false;
    for (const control of root.querySelectorAll('button, textarea, input')) {
      setDisabled(control, disabled);
    }

    const fragments = [];
    for (const comment of comments) {
      if (comment.parentId != null) continue;
      fragments.push(makeCommentNode(comment, resolved.has(String(comment.id)), false));
      for (const reply of comments) {
        if (String(reply.parentId) !== String(comment.id)) continue;
        fragments.push(makeCommentNode(reply, resolved.has(String(reply.id)), true));
      }
    }
    replaceChildren(list, fragments);
  }

  function dispose() {}

  return { root, render, dispose, setVisible };
}