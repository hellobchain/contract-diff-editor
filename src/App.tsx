import { lazy, Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { ChangeEvent } from 'react';
import type { DocxEditorInstance } from '@docx-editor.dev/core';
import type { ChunkKind, DiffChunk, DiffResult } from './diff/types';
import { computeDiff, toParaInfos } from './diff/engine';
import { DEFAULT_RULES, type IgnoreRules } from './diff/normalize';
import { acceptAllChunks, acceptChunkRight, findInsertAnchor } from './diff/accept';
import { bindScrollSync, findScrollContainer, type ScrollSyncHandle } from './diff/scrollSync';
import { isBodyBlockId } from './docx/body';
import type { FormatMap } from './docx/formatCompare';
import { buildParaIdMap, type ParaIdMap } from './docx/paraIds';
import type { ReviewMeta } from './docx/review';
import { LANGS, setLang, t, type I18nKey } from './i18n';
import { useLang } from './i18nReact';

const PaneEditor = lazy(() =>
  import('./components/PaneEditor').then((module) => ({ default: module.PaneEditor })),
);

const KIND_KEY: Record<ChunkKind, I18nKey> = {
  modified: 'kind.modified',
  added: 'kind.added',
  deleted: 'kind.deleted',
};

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

function snippet(text: string | undefined): string {
  if (!text) return t('detail.empty');
  const flat = text.replace(/\s+/g, ' ').trim();
  if (flat.length === 0) return t('detail.empty');
  return flat.length > 90 ? `${flat.slice(0, 90)}…` : flat;
}

function nearestRightBlockId(chunks: readonly DiffChunk[], index: number): string | null {
  for (let i = index; i >= 0; i -= 1) {
    if (chunks[i].right) return chunks[i].right!.blockId;
  }
  for (let i = index + 1; i < chunks.length; i += 1) {
    if (chunks[i].right) return chunks[i].right!.blockId;
  }
  return null;
}

export function App() {
  const lang = useLang();
  const [leftBytes, setLeftBytes] = useState<ArrayBuffer | null>(null);
  const [rightBytes, setRightBytes] = useState<ArrayBuffer | null>(null);
  const [leftName, setLeftName] = useState<string | null>(null);
  const [rightName, setRightName] = useState<string | null>(null);
  const [docKeys, setDocKeys] = useState({ left: 0, right: 0 });
  const [leftEditor, setLeftEditor] = useState<DocxEditorInstance | null>(null);
  const [rightEditor, setRightEditor] = useState<DocxEditorInstance | null>(null);
  const [rules, setRules] = useState<IgnoreRules>(() => ({ ...DEFAULT_RULES }));
  const [companyText, setCompanyText] = useState('');
  const [diff, setDiff] = useState<DiffResult | null>(null);
  const [activeId, setActiveId] = useState<string | null>(null);
  const [keptLeft, setKeptLeft] = useState<Set<string>>(() => new Set());
  const [message, setMessage] = useState(() => t('msg.initial'));
  const [busy, setBusy] = useState(false);
  const [paragraphCounts, setParagraphCounts] = useState({ left: 0, right: 0 });
  const [syncEnabled, setSyncEnabled] = useState(false);
  const [activePane, setActivePane] = useState<'left' | 'right'>('left');
  const [reviewMeta, setReviewMeta] = useState<{ left: ReviewMeta | null; right: ReviewMeta | null }>(
    { left: null, right: null },
  );

  const leftPaneRef = useRef<HTMLElement | null>(null);
  const rightPaneRef = useRef<HTMLElement | null>(null);
  const syncRef = useRef<ScrollSyncHandle | null>(null);
  const debounceRef = useRef<number | null>(null);
  const recomputeRef = useRef<(announceEmpty?: boolean) => void>(() => {});
  const keptLeftRef = useRef(keptLeft);
  keptLeftRef.current = keptLeft;
  const firstLangRef = useRef(true);
  const paraIdMapsRef = useRef<{ left: ParaIdMap; right: ParaIdMap }>({
    left: new Map(),
    right: new Map(),
  });
  const formatMapsRef = useRef<{ left: FormatMap | null; right: FormatMap | null }>({
    left: null,
    right: null,
  });

  const activeChunk = useMemo(() => {
    if (!diff || !activeId) return null;
    return diff.chunks.find((chunk) => chunk.id === activeId) ?? null;
  }, [diff, activeId]);

  const activeIndex = useMemo(() => {
    if (!diff || !activeId) return -1;
    return diff.chunks.findIndex((chunk) => chunk.id === activeId);
  }, [diff, activeId]);

  const recompute = useCallback((announceEmpty = true) => {
    if (!leftEditor || !rightEditor) {
      setDiff(null);
      paraIdMapsRef.current = { left: new Map(), right: new Map() };
      return;
    }
    const leftParas = toParaInfos(
      leftEditor.getParagraphs().filter((para) => isBodyBlockId(para.blockId)),
    );
    const rightParas = toParaInfos(
      rightEditor.getParagraphs().filter((para) => isBodyBlockId(para.blockId)),
    );
    setParagraphCounts({ left: leftParas.length, right: rightParas.length });
    paraIdMapsRef.current = {
      left: buildParaIdMap(leftEditor, leftParas),
      right: buildParaIdMap(rightEditor, rightParas),
    };
    const formats = formatMapsRef.current;
    const result = computeDiff(
      leftParas,
      rightParas,
      rules,
      formats.left && formats.right ? { left: formats.left, right: formats.right } : undefined,
    );
    setDiff(result);
    setKeptLeft((prev) => {
      const alive = new Set(result.chunks.map((chunk) => chunk.id));
      const next = new Set([...prev].filter((id) => alive.has(id)));
      return next.size === prev.size ? prev : next;
    });
    setActiveId((prev) => {
      if (prev && result.chunks.some((chunk) => chunk.id === prev)) return prev;
      const nextChunk = result.chunks.find((chunk) => !keptLeftRef.current.has(chunk.id));
      return nextChunk?.id ?? result.chunks[0]?.id ?? null;
    });
    setMessage((prev) =>
      announceEmpty && result.chunks.length === 0 && leftParas.length > 0 && rightParas.length > 0
        ? t('msg.noDiff')
        : prev,
    );
    // The current language participates through t() in computeDiff (format summaries).
  }, [leftEditor, rightEditor, rules, lang]);

  recomputeRef.current = recompute;

  useEffect(() => {
    document.documentElement.lang = lang === 'zh' ? 'zh-CN' : 'en';
    document.title = t('app.title');
  }, [lang]);

  useEffect(() => {
    if (firstLangRef.current) {
      firstLangRef.current = false;
      return;
    }
    setMessage(t('msg.langSwitched'));
  }, [lang]);

  useEffect(() => {
    recompute();
  }, [recompute]);

  useEffect(() => {
    if (!leftEditor || !rightEditor) return;
    let cancelled = false;
    void import('./diff/highlight')
      .then(({ applyDiffHighlights, clearDiffHighlights }) => {
        if (cancelled) return;
        try {
          if (!diff) {
            clearDiffHighlights(leftEditor);
            clearDiffHighlights(rightEditor);
          } else {
            applyDiffHighlights(leftEditor, rightEditor, diff, activeId);
          }
        } catch (error) {
          setMessage(error instanceof Error ? error.message : String(error));
        }
      })
      .catch(() => {
        // Highlighting is best-effort; a failed chunk load leaves the panes usable.
      });
    return () => {
      cancelled = true;
    };
  }, [diff, activeId, leftEditor, rightEditor]);

  useEffect(() => {
    if (!leftEditor || !rightEditor) return;
    const leftEl = findScrollContainer(leftPaneRef.current);
    const rightEl = findScrollContainer(rightPaneRef.current);
    if (!leftEl || !rightEl) return;
    const handle = bindScrollSync(leftEl, rightEl);
    syncRef.current = handle;
    setSyncEnabled(true);
    return () => {
      handle.dispose();
      if (syncRef.current === handle) syncRef.current = null;
      setSyncEnabled(false);
    };
  }, [leftEditor, rightEditor]);

  useEffect(
    () => () => {
      if (debounceRef.current) window.clearTimeout(debounceRef.current);
    },
    [],
  );

  useEffect(() => {
    if (!import.meta.env.DEV) return;
    (window as unknown as { __cd?: unknown }).__cd = {
      left: leftEditor,
      right: rightEditor,
      paraIds: paraIdMapsRef.current,
      diff,
    };
  }, [leftEditor, rightEditor, diff]);

  const scheduleRecompute = useCallback(() => {
    if (debounceRef.current) window.clearTimeout(debounceRef.current);
    debounceRef.current = window.setTimeout(() => recomputeRef.current(false), 350);
  }, []);

  const goTo = useCallback(
    (index: number) => {
      if (!diff || diff.chunks.length === 0) return;
      const count = diff.chunks.length;
      const target = ((index % count) + count) % count;
      const chunk = diff.chunks[target];
      setActiveId(chunk.id);
      syncRef.current?.disable();
      const leftBlockId = chunk.left
        ? chunk.left.blockId
        : (() => {
            const anchor = findInsertAnchor(diff.chunks, target);
            return anchor.afterBlockId ?? anchor.beforeBlockId;
          })();
      const leftParaId = leftBlockId
        ? paraIdMapsRef.current.left.get(leftBlockId) ?? null
        : null;
      if (leftParaId && leftEditor) {
        leftEditor.scrollToAnchor({ paraId: leftParaId }, { block: 'start', behavior: 'smooth' });
      }
      const rightBlockId = chunk.right?.blockId ?? nearestRightBlockId(diff.chunks, target);
      const rightParaId = rightBlockId
        ? paraIdMapsRef.current.right.get(rightBlockId) ?? null
        : null;
      if (rightParaId && rightEditor) {
        rightEditor.scrollToAnchor(
          { paraId: rightParaId },
          { block: 'start', behavior: 'smooth' },
        );
      }
      window.setTimeout(() => syncRef.current?.enable(), 500);
    },
    [diff, leftEditor, rightEditor],
  );

  const step = useCallback(
    (direction: 1 | -1) => {
      if (!diff || diff.chunks.length === 0) return;
      const start = activeIndex >= 0 ? activeIndex : direction > 0 ? -1 : diff.chunks.length;
      for (let offset = 1; offset <= diff.chunks.length; offset += 1) {
        const index =
          (((start + direction * offset) % diff.chunks.length) + diff.chunks.length) %
          diff.chunks.length;
        if (!keptLeft.has(diff.chunks[index].id)) {
          goTo(index);
          return;
        }
      }
    },
    [diff, activeIndex, keptLeft, goTo],
  );

  const handleAcceptRight = useCallback(async () => {
    if (!leftEditor || !diff || !activeChunk || activeIndex < 0) return;
    if (activeChunk.formatChanged && activeChunk.edits.length === 0) {
      setMessage(t('msg.formatOnly'));
      return;
    }
    setBusy(true);
    try {
      const outcome = await acceptChunkRight(
        leftEditor,
        activeChunk,
        diff.chunks,
        activeIndex,
        paraIdMapsRef.current.left,
      );
      setMessage(
        outcome.ok ? outcome.message : t('msg.acceptFailed', { error: outcome.message }),
      );
      if (outcome.ok) {
        if (activeChunk.kind !== 'modified') {
          formatMapsRef.current.left = null;
        }
        setKeptLeft((prev) => {
          if (!prev.has(activeChunk.id)) return prev;
          const next = new Set(prev);
          next.delete(activeChunk.id);
          return next;
        });
        recompute(false);
      }
    } catch (error) {
      setMessage(
        t('msg.acceptFailed', {
          error: error instanceof Error ? error.message : String(error),
        }),
      );
    } finally {
      setBusy(false);
    }
  }, [leftEditor, diff, activeChunk, activeIndex, recompute]);

  const handleKeepLeft = useCallback(() => {
    if (!activeChunk) return;
    setKeptLeft((prev) => {
      const next = new Set(prev);
      next.add(activeChunk.id);
      return next;
    });
    setMessage(
      t('msg.kept', { snippet: snippet(activeChunk.left?.text ?? activeChunk.right?.text) }),
    );
    step(1);
  }, [activeChunk, step]);

  const handleAcceptAll = useCallback(async () => {
    if (!leftEditor || !diff || diff.chunks.length === 0) return;
    setBusy(true);
    try {
      const outcome = await acceptAllChunks(
        leftEditor,
        diff.chunks,
        paraIdMapsRef.current.left,
        keptLeft,
      );
      if (outcome.inserted > 0 || outcome.deleted > 0) {
        formatMapsRef.current.left = null;
      }
      if (outcome.changed) recompute(false);
      setMessage(outcome.message);
    } catch (error) {
      setMessage(
        t('msg.batchFailed', {
          error: error instanceof Error ? error.message : String(error),
        }),
      );
    } finally {
      setBusy(false);
    }
  }, [leftEditor, diff, keptLeft, recompute]);

  const handleKeepAll = useCallback(() => {
    if (!diff || diff.chunks.length === 0) return;
    setKeptLeft(new Set(diff.chunks.map((chunk) => chunk.id)));
    setMessage(t('msg.keptAll', { count: diff.chunks.length }));
  }, [diff]);

  const openFile = useCallback(async (side: 'left' | 'right', file: File | null | undefined) => {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setMessage(t('msg.onlyDocx'));
      return;
    }
    try {
      const bytes = await file.arrayBuffer();
      const [{ inspectReview }, { readParagraphFormats }] = await Promise.all([
        import('./docx/review'),
        import('./docx/format'),
      ]);
      const meta = inspectReview(bytes);
      const hasRevisions = meta.revisions > 0;
      const formats = hasRevisions ? null : readParagraphFormats(bytes);
      if (side === 'left') {
        setLeftBytes(bytes);
        setLeftName(file.name);
        setLeftEditor(null);
        setDocKeys((prev) => ({ ...prev, left: prev.left + 1 }));
        formatMapsRef.current.left = formats;
        setReviewMeta((prev) => ({ ...prev, left: meta }));
      } else {
        setRightBytes(bytes);
        setRightName(file.name);
        setRightEditor(null);
        setDocKeys((prev) => ({ ...prev, right: prev.right + 1 }));
        formatMapsRef.current.right = formats;
        setReviewMeta((prev) => ({ ...prev, right: meta }));
      }
      setDiff(null);
      setActiveId(null);
      setKeptLeft(new Set());
      setMessage(
        t('msg.loaded', {
          side: t(side === 'left' ? 'msg.side.left' : 'msg.side.right'),
          name: file.name,
          note: hasRevisions ? t('msg.revisionNote') : '',
        }),
      );
    } catch (error) {
      setMessage(
        t('msg.readFailed', {
          error: error instanceof Error ? error.message : String(error),
        }),
      );
    }
  }, []);

  const handleExport = useCallback(async () => {
    if (!leftEditor) {
      setMessage(t('msg.needLeft'));
      return;
    }
    setBusy(true);
    try {
      const saved = await leftEditor.save();
      const { inspectReview, stripRevisions } = await import('./docx/review');
      const cleaned = stripRevisions(saved);
      const bytes = cleaned.bytes;
      const blob = new Blob([bytes.slice().buffer], { type: DOCX_MIME });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = leftName
        ? `${leftName.replace(/\.docx$/i, '')}-${t('export.suffix')}.docx`
        : `${t('export.defaultName')}.docx`;
      link.click();
      URL.revokeObjectURL(url);
      const meta = inspectReview(bytes);
      setReviewMeta((prev) => ({ ...prev, left: meta }));
      const notes: string[] = [];
      notes.push(
        cleaned.removed > 0
          ? t('note.revisionsAccepted', { count: cleaned.removed })
          : t('note.noRevisions'),
      );
      if (cleaned.structural > 0) {
        notes.push(t('note.structural', { count: cleaned.structural }));
      }
      if (cleaned.error) notes.push(t('note.cleanFailed', { error: cleaned.error }));
      if (meta.revisions > 0) notes.push(t('note.remaining', { count: meta.revisions }));
      if (meta.comments > 0) notes.push(t('note.comments', { count: meta.comments }));
      setMessage(t('msg.exported', { notes: notes.join(t('note.sep')) }));
    } catch (error) {
      setMessage(
        t('msg.exportFailed', {
          error: error instanceof Error ? error.message : String(error),
        }),
      );
    } finally {
      setBusy(false);
    }
  }, [leftEditor, leftName]);

  const updateRule = useCallback(<K extends keyof IgnoreRules>(key: K, value: IgnoreRules[K]) => {
    setRules((prev) => ({ ...prev, [key]: value }));
  }, []);

  const handleCompanyText = useCallback(
    (event: ChangeEvent<HTMLInputElement>) => {
      const text = event.target.value;
      setCompanyText(text);
      const keywords = text
        .split(/[,，;；\s]+/)
        .map((word) => word.trim())
        .filter(Boolean);
      setRules((prev) => ({ ...prev, companyKeywords: keywords }));
    },
    [],
  );

  const handleLeftInstance = useCallback((editor: DocxEditorInstance | null) => {
    setLeftEditor(editor);
  }, []);

  const handleRightInstance = useCallback((editor: DocxEditorInstance | null) => {
    setRightEditor(editor);
  }, []);

  const stats = diff?.stats;
  const activeLabel = activeChunk
    ? t(KIND_KEY[activeChunk.kind]) +
      (activeChunk.sensitiveOnly ? ` · ${t('detail.sensitive')}` : '') +
      (activeChunk.formatChanged ? ` · ${t('detail.formatTag')}` : '')
    : null;

  return (
    <div className="app">
      <header className="app-header">
        <div className="brand">
          <h1>{t('app.title')}</h1>
          <p>{t('app.subtitle')}</p>
        </div>
        <div className="file-bar">
          <label className="file-button">
            {t('file.openLeft')}
            <input
              type="file"
              accept=".docx"
              onChange={(event) => {
                void openFile('left', event.target.files?.[0]);
                event.target.value = '';
              }}
            />
          </label>
          <label className="file-button">
            {t('file.openRight')}
            <input
              type="file"
              accept=".docx"
              onChange={(event) => {
                void openFile('right', event.target.files?.[0]);
                event.target.value = '';
              }}
            />
          </label>
          <button className="primary" onClick={() => void handleExport()} disabled={!leftEditor || busy}>
            {t('file.exportLeft')}
          </button>
          <div className="lang-switch" role="group" aria-label={t('app.langTitle')}>
            {LANGS.map((code) => (
              <button
                key={code}
                className={lang === code ? 'lang-btn lang-btn--active' : 'lang-btn'}
                onClick={() => setLang(code)}
                aria-pressed={lang === code}
                title={t('app.langTitle')}
              >
                {code === 'zh' ? '中文' : 'EN'}
              </button>
            ))}
          </div>
        </div>
      </header>

      <div className="toolbar">
        <div className="stats">
          <span className="chip chip--modified">
            {t('stats.modified', { count: stats?.modified ?? 0 })}
          </span>
          <span className="chip chip--added">{t('stats.added', { count: stats?.added ?? 0 })}</span>
          <span className="chip chip--deleted">
            {t('stats.deleted', { count: stats?.deleted ?? 0 })}
          </span>
          <span className="chip chip--format">
            {t('stats.formatted', { count: stats?.formatted ?? 0 })}
          </span>
          <span className="chip">{t('stats.total', { count: stats?.total ?? 0 })}</span>
          <span className="chip chip--muted">{t('stats.groups', { count: stats?.groups ?? 0 })}</span>
          {keptLeft.size > 0 && (
            <span className="chip chip--kept">{t('stats.kept', { count: keptLeft.size })}</span>
          )}
        </div>

        <div className="nav-group">
          <button onClick={() => step(-1)} disabled={!diff || diff.chunks.length === 0}>
            {t('nav.prev')}
          </button>
          <span className="nav-count">
            {diff && activeIndex >= 0
              ? `${activeIndex + 1} / ${diff.chunks.length}`
              : t('nav.placeholder')}
          </span>
          <button onClick={() => step(1)} disabled={!diff || diff.chunks.length === 0}>
            {t('nav.next')}
          </button>
        </div>

        <div className="action-group">
          <button
            className="primary"
            onClick={() => void handleAcceptRight()}
            disabled={!activeChunk || busy}
          >
            {t('action.accept')}
          </button>
          <button
            onClick={() => void handleAcceptAll()}
            disabled={!diff || diff.chunks.length === 0 || busy}
            title={t('action.acceptAllTitle')}
          >
            {t('action.acceptAll')}
          </button>
          <button onClick={handleKeepLeft} disabled={!activeChunk || busy}>
            {t('action.keep')}
          </button>
          <button
            onClick={handleKeepAll}
            disabled={!diff || diff.chunks.length === 0 || busy}
            title={t('action.keepAllTitle')}
          >
            {t('action.keepAll')}
          </button>
          <button
            onClick={() => recomputeRef.current(true)}
            disabled={!leftEditor || !rightEditor}
          >
            {t('action.recompute')}
          </button>
        </div>

        <div className="rules">
          <label>
            <input
              type="checkbox"
              checked={rules.whitespace}
              onChange={(event) => updateRule('whitespace', event.target.checked)}
            />
            {t('rules.whitespace')}
          </label>
          <label>
            <input
              type="checkbox"
              checked={rules.fullwidth}
              onChange={(event) => updateRule('fullwidth', event.target.checked)}
            />
            {t('rules.fullwidth')}
          </label>
          <label>
            <input
              type="checkbox"
              checked={rules.dates}
              onChange={(event) => updateRule('dates', event.target.checked)}
            />
            {t('rules.dates')}
          </label>
          <label>
            <input
              type="checkbox"
              checked={rules.companyNames}
              onChange={(event) => updateRule('companyNames', event.target.checked)}
            />
            {t('rules.companyNames')}
          </label>
          <input
            className="company-input"
            placeholder={t('rules.companyPlaceholder')}
            value={companyText}
            onChange={handleCompanyText}
          />
        </div>
      </div>

      {activeChunk && (
        <div className={`detail-bar detail-bar--${activeChunk.kind}`}>
          <span className="detail-kind">{activeLabel}</span>
          <div className="detail-texts">
            {activeChunk.left && (
              <span className="detail-left">
                <em>{t('detail.left')}</em> {snippet(activeChunk.left.text)}
              </span>
            )}
            {activeChunk.right && (
              <span className="detail-right">
                <em>{t('detail.right')}</em> {snippet(activeChunk.right.text)}
              </span>
            )}
            {activeChunk.formatChanged && (
              <span className="detail-format">
                {t('detail.formatWith', {
                  summary: activeChunk.formatSummary || t('detail.formatFallback'),
                })}
              </span>
            )}
          </div>
        </div>
      )}

      <div className="mobile-pane-tabs" role="group" aria-label={t('mobile.tabsTitle')}>
        <button
          className={activePane === 'left' ? 'active' : ''}
          onClick={() => setActivePane('left')}
          aria-pressed={activePane === 'left'}
        >
          {t('mobile.left')}
        </button>
        <button
          className={activePane === 'right' ? 'active' : ''}
          onClick={() => setActivePane('right')}
          aria-pressed={activePane === 'right'}
        >
          {t('mobile.right')}
        </button>
      </div>

      <main className={`panes panes--mobile-${activePane}`}>
        <Suspense fallback={<div className="panes-fallback">{t('pane.editorLoading')}</div>}>
          <PaneEditor
            side="left"
            title={t('pane.leftTitle')}
            hint={t('pane.leftHint')}
            fileName={leftName}
            bytes={leftBytes}
            documentKey={docKeys.left}
            paneRef={leftPaneRef}
            reviewMeta={reviewMeta.left}
            onInstance={handleLeftInstance}
            onChanged={scheduleRecompute}
          />
          <PaneEditor
            side="right"
            title={t('pane.rightTitle')}
            hint={t('pane.rightHint')}
            fileName={rightName}
            bytes={rightBytes}
            documentKey={docKeys.right}
            paneRef={rightPaneRef}
            reviewMeta={reviewMeta.right}
            onInstance={handleRightInstance}
            onChanged={scheduleRecompute}
          />
        </Suspense>
      </main>

      <footer className="status-bar">
        <span className="status-message">{message}</span>
        <span className="status-meta">
          {t('status.paragraphs', {
            left: paragraphCounts.left,
            right: paragraphCounts.right,
            state: syncEnabled ? t('status.syncOn') : t('status.syncOff'),
          })}
        </span>
      </footer>
    </div>
  );
}
