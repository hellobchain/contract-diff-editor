import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { ChangeEvent } from 'react';
import type { DocxEditorInstance } from '@docx-editor.dev/core';
import { PaneEditor } from './components/PaneEditor';
import type { ChunkKind, DiffChunk, DiffResult } from './diff/types';
import { computeDiff, toParaInfos } from './diff/engine';
import { DEFAULT_RULES, type IgnoreRules } from './diff/normalize';
import { applyDiffHighlights, clearDiffHighlights } from './diff/highlight';
import { acceptAllChunks, acceptChunkRight, findInsertAnchor } from './diff/accept';
import { bindScrollSync, findScrollContainer, type ScrollSyncHandle } from './diff/scrollSync';
import { buildParaIdMap, type ParaIdMap } from './docx/paraIds';
import { isBodyBlockId, readParagraphFormats, type FormatMap } from './docx/format';
import { inspectReview, stripRevisions, type ReviewMeta } from './docx/review';

const KIND_LABEL: Record<ChunkKind, string> = {
  modified: '修改',
  added: '新增',
  deleted: '删除',
};

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

function snippet(text: string | undefined): string {
  if (!text) return '（空）';
  const flat = text.replace(/\s+/g, ' ').trim();
  if (flat.length === 0) return '（空）';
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
  const [message, setMessage] = useState('请分别加载旧版与新版合同（.docx）');
  const [busy, setBusy] = useState(false);
  const [paragraphCounts, setParagraphCounts] = useState({ left: 0, right: 0 });
  const [syncEnabled, setSyncEnabled] = useState(false);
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
        ? '两侧文档在当前忽略规则下没有差异'
        : prev,
    );
  }, [leftEditor, rightEditor, rules]);

  recomputeRef.current = recompute;

  useEffect(() => {
    recompute();
  }, [recompute]);

  useEffect(() => {
    if (!leftEditor || !rightEditor) return;
    if (!diff) {
      clearDiffHighlights(leftEditor);
      clearDiffHighlights(rightEditor);
      return;
    }
    try {
      applyDiffHighlights(leftEditor, rightEditor, diff, activeId);
    } catch (error) {
      setMessage(error instanceof Error ? error.message : String(error));
    }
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

  const handleAcceptRight = useCallback(() => {
    if (!leftEditor || !diff || !activeChunk || activeIndex < 0) return;
    if (activeChunk.formatChanged && activeChunk.edits.length === 0) {
      setMessage('该处仅存在格式差异，暂不支持自动接受，请在 Word 中手动调整');
      return;
    }
    setBusy(true);
    try {
      const outcome = acceptChunkRight(
        leftEditor,
        activeChunk,
        diff.chunks,
        activeIndex,
        paraIdMapsRef.current.left,
      );
      setMessage(outcome.ok ? outcome.message : `操作失败：${outcome.message}`);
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
      setMessage(`操作失败：${error instanceof Error ? error.message : String(error)}`);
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
    setMessage(`已保留左版：${snippet(activeChunk.left?.text ?? activeChunk.right?.text)}`);
    step(1);
  }, [activeChunk, step]);

  const handleAcceptAll = useCallback(() => {
    if (!leftEditor || !diff || diff.chunks.length === 0) return;
    setBusy(true);
    try {
      const outcome = acceptAllChunks(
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
      setMessage(`批量接受失败：${error instanceof Error ? error.message : String(error)}`);
    } finally {
      setBusy(false);
    }
  }, [leftEditor, diff, keptLeft, recompute]);

  const handleKeepAll = useCallback(() => {
    if (!diff || diff.chunks.length === 0) return;
    setKeptLeft(new Set(diff.chunks.map((chunk) => chunk.id)));
    setMessage(`已全部保留左版（${diff.chunks.length} 处差异）`);
  }, [diff]);

  const openFile = useCallback(async (side: 'left' | 'right', file: File | null | undefined) => {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setMessage('第一版仅支持 .docx 文件');
      return;
    }
    try {
      const bytes = await file.arrayBuffer();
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
      const revisionNote = hasRevisions ? '；含修订，按最终稿比对，格式检测已暂停' : '';
      setMessage(`已加载${side === 'left' ? '左' : '右'}侧文档：${file.name}${revisionNote}`);
    } catch (error) {
      setMessage(`读取文件失败：${error instanceof Error ? error.message : String(error)}`);
    }
  }, []);

  const handleExport = useCallback(async () => {
    if (!leftEditor) {
      setMessage('请先加载左侧文档');
      return;
    }
    setBusy(true);
    try {
      const saved = await leftEditor.save();
      const cleaned = stripRevisions(saved);
      const bytes = cleaned.bytes;
      const blob = new Blob([bytes.slice().buffer], { type: DOCX_MIME });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = leftName
        ? leftName.replace(/\.docx$/i, '') + '-比对结果.docx'
        : '比对结果.docx';
      link.click();
      URL.revokeObjectURL(url);
      const meta = inspectReview(bytes);
      setReviewMeta((prev) => ({ ...prev, left: meta }));
      const notes: string[] = [];
      notes.push(cleaned.removed > 0 ? `已接受 ${cleaned.removed} 处修订` : '无修订痕迹');
      if (cleaned.structural > 0) {
        notes.push(`${cleaned.structural} 处段落/表格结构修订需在 Word 中确认`);
      }
      if (cleaned.error) notes.push(`修订清理失败：${cleaned.error}`);
      if (meta.revisions > 0) notes.push(`仍有 ${meta.revisions} 处修订未清理`);
      if (meta.comments > 0) notes.push(`保留 ${meta.comments} 条批注`);
      setMessage(`已导出左文档（${notes.join('，')}）`);
    } catch (error) {
      setMessage(`导出失败：${error instanceof Error ? error.message : String(error)}`);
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
    ? KIND_LABEL[activeChunk.kind] +
      (activeChunk.sensitiveOnly ? ' · 敏感字段' : '') +
      (activeChunk.formatChanged ? ' · 格式' : '')
    : null;

  return (
    <div className="app">
      <header className="app-header">
        <div className="brand">
          <h1>合同差异性比对</h1>
          <p>双屏 DOCX 对照 · 差异定位 · 接受/拒绝闭环</p>
        </div>
        <div className="file-bar">
          <label className="file-button">
            打开旧版（左）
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
            打开新版（右）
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
            导出左文档
          </button>
        </div>
      </header>

      <div className="toolbar">
        <div className="stats">
          <span className="chip chip--modified">修改 {stats?.modified ?? 0}</span>
          <span className="chip chip--added">新增 {stats?.added ?? 0}</span>
          <span className="chip chip--deleted">删除 {stats?.deleted ?? 0}</span>
          <span className="chip chip--format">格式 {stats?.formatted ?? 0}</span>
          <span className="chip">合计 {stats?.total ?? 0}</span>
          <span className="chip chip--muted">分组 {stats?.groups ?? 0}</span>
          {keptLeft.size > 0 && <span className="chip chip--kept">已保留左版 {keptLeft.size}</span>}
        </div>

        <div className="nav-group">
          <button onClick={() => step(-1)} disabled={!diff || diff.chunks.length === 0}>
            上一处
          </button>
          <span className="nav-count">
            {diff && activeIndex >= 0 ? `${activeIndex + 1} / ${diff.chunks.length}` : '— / —'}
          </span>
          <button onClick={() => step(1)} disabled={!diff || diff.chunks.length === 0}>
            下一处
          </button>
        </div>

        <div className="action-group">
          <button
            className="primary"
            onClick={handleAcceptRight}
            disabled={!activeChunk || busy}
          >
            接受右侧
          </button>
          <button
            onClick={handleAcceptAll}
            disabled={!diff || diff.chunks.length === 0 || busy}
            title="接受所有未保留的文本与结构差异；仅格式差异会跳过"
          >
            全部接受
          </button>
          <button onClick={handleKeepLeft} disabled={!activeChunk || busy}>
            保留左版
          </button>
          <button
            onClick={handleKeepAll}
            disabled={!diff || diff.chunks.length === 0 || busy}
            title="把所有差异标记为保留左版"
          >
            全部保留
          </button>
          <button
            onClick={() => recomputeRef.current(true)}
            disabled={!leftEditor || !rightEditor}
          >
            重新比对
          </button>
        </div>

        <div className="rules">
          <label>
            <input
              type="checkbox"
              checked={rules.whitespace}
              onChange={(event) => updateRule('whitespace', event.target.checked)}
            />
            忽略空白
          </label>
          <label>
            <input
              type="checkbox"
              checked={rules.fullwidth}
              onChange={(event) => updateRule('fullwidth', event.target.checked)}
            />
            忽略全半角
          </label>
          <label>
            <input
              type="checkbox"
              checked={rules.dates}
              onChange={(event) => updateRule('dates', event.target.checked)}
            />
            忽略日期
          </label>
          <label>
            <input
              type="checkbox"
              checked={rules.companyNames}
              onChange={(event) => updateRule('companyNames', event.target.checked)}
            />
            忽略公司名
          </label>
          <input
            className="company-input"
            placeholder="公司关键词，逗号分隔"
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
                <em>左</em> {snippet(activeChunk.left.text)}
              </span>
            )}
            {activeChunk.right && (
              <span className="detail-right">
                <em>右</em> {snippet(activeChunk.right.text)}
              </span>
            )}
            {activeChunk.formatChanged && (
              <span className="detail-format">
                格式：{activeChunk.formatSummary || '有变更'}
              </span>
            )}
          </div>
        </div>
      )}

      <main className="panes">
        <PaneEditor
          title="旧版合同"
          hint="点击“打开旧版（左）”载入 DOCX"
          fileName={leftName}
          bytes={leftBytes}
          documentKey={docKeys.left}
          paneRef={leftPaneRef}
          reviewMeta={reviewMeta.left}
          onInstance={handleLeftInstance}
          onChanged={scheduleRecompute}
        />
        <PaneEditor
          title="新版合同"
          hint="点击“打开新版（右）”载入 DOCX"
          fileName={rightName}
          bytes={rightBytes}
          documentKey={docKeys.right}
          paneRef={rightPaneRef}
          reviewMeta={reviewMeta.right}
          onInstance={handleRightInstance}
          onChanged={scheduleRecompute}
        />
      </main>

      <footer className="status-bar">
        <span className="status-message">{message}</span>
        <span className="status-meta">
          段落：左 {paragraphCounts.left} · 右 {paragraphCounts.right} · 滚动同步
          {syncEnabled ? '已启用' : '待启用'}
        </span>
      </footer>
    </div>
  );
}
