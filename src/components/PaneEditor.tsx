import { useEffect, useState } from 'react';
import type { RefObject } from 'react';
import '@docx-editor.dev/core/styles/editor.css';
import { DocxEditor, useDocxEditor } from '@docx-editor.dev/react';
import type { DocxEditorInstance } from '@docx-editor.dev/core';
import { t } from '../i18n';
import { useLang } from '../i18nReact';
import type { ReviewMeta } from '../docx/review';

export interface PaneEditorProps {
  side: 'left' | 'right';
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
  side,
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
  const lang = useLang();
  const [ready, setReady] = useState(false);

  useEffect(() => {
    setReady(false);
  }, [documentKey]);

  return (
    <section className="pane" data-side={side} ref={paneRef as RefObject<HTMLElement>}>
      <header className="pane-head">
        <div className="pane-title">
          <span className="pane-name">{title}</span>
          {fileName && <span className="pane-file" title={fileName}>{fileName}</span>}
          {reviewMeta && (reviewMeta.revisions > 0 || reviewMeta.comments > 0) && (
            <span className="pane-review" title={t('pane.reviewTitle')}>
              {reviewMeta.revisions > 0 && t('pane.revisions', { count: reviewMeta.revisions })}
              {reviewMeta.revisions > 0 && reviewMeta.comments > 0 && ' · '}
              {reviewMeta.comments > 0 && t('pane.comments', { count: reviewMeta.comments })}
            </span>
          )}
        </div>
        <span className={ready ? 'pane-badge pane-badge--ready' : 'pane-badge'}>
          {ready ? t('pane.ready') : t('pane.notLoaded')}
        </span>
      </header>
      <div className="pane-body">
        {bytes ? (
          <DocxEditor.Root
            key={documentKey}
            document={bytes}
            mode="edit"
            zoomMode="auto"
            locale={lang === 'zh' ? 'zh-CN' : 'en-US'}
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
        {bytes && !ready && <div className="pane-loading">{t('pane.loading')}</div>}
      </div>
    </section>
  );
}
