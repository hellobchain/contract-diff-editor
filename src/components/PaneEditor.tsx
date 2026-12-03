import { useEffect, useState } from 'react';
import type { RefObject } from 'react';
import { DocxEditor, useDocxEditor } from '@docx-editor.dev/react';
import type { DocxEditorInstance } from '@docx-editor.dev/core';
import type { ReviewMeta } from '../docx/review';

export interface PaneEditorProps {
  title: string;
  hint: string;
  fileName: string | null;
  bytes: ArrayBuffer | null;
  documentKey: number;
  paneRef: RefObject<HTMLElement | null>;
  reviewMeta?: ReviewMeta | null;
  onInstance: (editor: DocxEditorInstance | null) => void;
  onChanged: () => void;
}

function InstanceBridge({
  onInstance,
}: {
  onInstance: (editor: DocxEditorInstance | null) => void;
}) {
  const editor = useDocxEditor();
  useEffect(() => {
    if (!editor) return;
    onInstance(editor);
    return () => onInstance(null);
  }, [editor, onInstance]);
  return null;
}

export function PaneEditor({
  title,
  hint,
  fileName,
  bytes,
  documentKey,
  paneRef,
  reviewMeta,
  onInstance,
  onChanged,
}: PaneEditorProps) {
  const [ready, setReady] = useState(false);

  useEffect(() => {
    setReady(false);
  }, [documentKey]);

  return (
    <section className="pane" ref={paneRef as RefObject<HTMLElement>}>
      <header className="pane-head">
        <div className="pane-title">
          <span className="pane-name">{title}</span>
          {fileName && <span className="pane-file" title={fileName}>{fileName}</span>}
          {reviewMeta && (reviewMeta.revisions > 0 || reviewMeta.comments > 0) && (
            <span
              className="pane-review"
              title="修订按最终稿参与比对；含修订的文档暂停格式检测"
            >
              {reviewMeta.revisions > 0 && `修订 ${reviewMeta.revisions}`}
              {reviewMeta.revisions > 0 && reviewMeta.comments > 0 && ' · '}
              {reviewMeta.comments > 0 && `批注 ${reviewMeta.comments}`}
            </span>
          )}
        </div>
        <span className={ready ? 'pane-badge pane-badge--ready' : 'pane-badge'}>
          {ready ? '已就绪' : '未加载'}
        </span>
      </header>
      <div className="pane-body">
        {bytes ? (
          <DocxEditor.Root
            key={documentKey}
            document={bytes}
            mode="edit"
            zoomMode="auto"
            locale="zh-CN"
            author="合同比对"
            onReady={() => setReady(true)}
            onChange={onChanged}
          >
            <InstanceBridge onInstance={onInstance} />
            <DocxEditor.Viewport className="pane-viewport">
              <DocxEditor.Content />
            </DocxEditor.Viewport>
          </DocxEditor.Root>
        ) : (
          <div className="pane-empty">{hint}</div>
        )}
        {bytes && !ready && <div className="pane-loading">正在打开文档…</div>}
      </div>
    </section>
  );
}
