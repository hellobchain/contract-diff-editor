export type Lang = 'zh' | 'en';

export const LANGS: readonly Lang[] = ['zh', 'en'];

const STORAGE_KEY = 'contract-diff:lang';

const zh = {
  'app.title': '合同差异性比对',
  'app.subtitle': '双屏 DOCX 对照 · 差异定位 · 接受/拒绝闭环',
  'app.langTitle': '切换界面语言',

  'file.openLeft': '打开旧版（左）',
  'file.openRight': '打开新版（右）',
  'file.exportLeft': '导出左文档',
  'file.exportRight': '导出右文档',
  'file.exportLeftRev': '导出左文档(含修订)',
  'file.exportRightRev': '导出右文档(含修订)',

  'kind.modified': '修改',
  'kind.added': '新增',
  'kind.deleted': '删除',

  'detail.left': '左',
  'detail.right': '右',
  'detail.empty': '（空）',
  'detail.sensitive': '敏感字段',
  'detail.formatTag': '格式',
  'detail.formatWith': '格式：{summary}',
  'detail.formatFallback': '有变更',

  'card.close': '关闭',
  'card.absent': '此侧没有对应段落',

  'stats.modified': '修改 {count}',
  'stats.added': '新增 {count}',
  'stats.deleted': '删除 {count}',
  'stats.formatted': '格式 {count}',
  'stats.total': '合计 {count}',
  'stats.groups': '分组 {count}',
  'stats.kept': '已保留左版 {count}',
  'stats.similarity': '相似度 {value}',

  'nav.prev': '上一处',
  'nav.next': '下一处',
  'nav.placeholder': '— / —',

  'action.accept': '接受右侧',
  'action.acceptAll': '全部接受',
  'action.acceptAllTitle': '接受所有未保留的文本与结构差异；仅格式差异会跳过',
  'action.keep': '保留左版',
  'action.keepAll': '全部保留',
  'action.keepAllTitle': '把所有差异标记为保留左版',
  'action.recompute': '重新比对',
  'action.report': '导出报告',
  'action.syncScrollOn': '同步滚动：开',
  'action.syncScrollOff': '同步滚动：关',
  'action.syncScrollTitle': '切换左右窗格的同步滚动',
  'action.autosaveOn': '自动保存：开',
  'action.autosaveOff': '自动保存：关',
  'action.autosaveTitle': '切换编辑后的自动保存',

  'rules.whitespace': '忽略空白',
  'rules.fullwidth': '忽略全半角',
  'rules.dates': '忽略日期',
  'rules.companyNames': '忽略公司名',
  'rules.companyPlaceholder': '公司关键词，逗号分隔',
  'rules.headersFooters': '比较页眉页脚',

  'scope.header': '页眉',
  'scope.footer': '页脚',

  'pane.author': '合同比对',
  'pane.leftTitle': '旧版合同',
  'pane.leftHint': '点击“打开旧版（左）”载入 DOCX',
  'pane.rightTitle': '新版合同',
  'pane.rightHint': '点击“打开新版（右）”载入 DOCX',
  'pane.ready': '已就绪',
  'pane.notLoaded': '未加载',
  'pane.loading': '正在打开文档…',
  'pane.editorLoading': '编辑器加载中…',
  'pane.revisions': '修订 {count}',
  'pane.comments': '批注 {count}',
  'pane.reviewTitle': '修订按最终稿参与比对；含修订的文档暂停格式检测',
  'pane.editOn': '编辑：开',
  'pane.editOff': '编辑：关',
  'pane.editTitle': '切换该侧文档的编辑模式',
  'pane.trackOn': '修订：开',
  'pane.trackOff': '修订：关',
  'pane.trackTitle': '切换该侧文档的修订模式（开启后编辑会记录为修订）',
  'pane.save': '保存',
  'pane.saveTitle': '保存该侧文档的当前编辑',
  'pane.unsaved': '未保存',
  'pane.unsavedTitle': '该侧文档有未保存的编辑',
  'pane.revPrev': '上一处修订',
  'pane.revNext': '下一处修订',
  'pane.revCount': '修订 {index}/{total}',
  'pane.acceptRev': '接受当前修订',
  'pane.rejectRev': '拒绝当前修订',
  'pane.acceptAllRev': '接受全部修订',
  'pane.rejectAllRev': '拒绝全部修订',
  'pane.revInsert': '插入',
  'pane.revDelete': '删除',
  'pane.revEmpty': '（无文本）',

  'mobile.tabsTitle': '切换窗格',
  'mobile.left': '旧版',
  'mobile.right': '新版',

  'status.paragraphs': '段落：左 {left} · 右 {right} · 滚动同步{state}',
  'status.syncOn': '已启用',
  'status.syncOff': '待启用',

  'msg.initial': '请分别加载旧版与新版合同（.docx）',
  'msg.noDiff': '两侧文档在当前忽略规则下没有差异',
  'msg.onlyDocx': '仅支持 .docx / .doc 文件',
  'msg.readFailed': '读取文件失败：{error}',
  'msg.convertFailed': '文档转换失败：{error}（.doc 需服务端 LibreOffice 转换，也可在 Word 中另存为 .docx）',
  'msg.loaded': '已加载{side}侧文档：{name}{note}',
  'msg.side.left': '左',
  'msg.side.right': '右',
  'msg.revisionNote': '；含修订，按最终稿比对，格式检测已暂停',
  'msg.needLeft': '请先加载左侧文档',
  'msg.needRight': '请先加载右侧文档',
  'msg.exported': '已导出{side}文档（{notes}）',
  'msg.exportFailed': '导出失败：{error}',
  'msg.saved': '已保存{side}文档',
  'msg.saveFailed': '保存失败：{error}',
  'msg.formatOnly': '该处仅存在格式差异，暂不支持自动接受，请在 Word 中手动调整',
  'msg.storyManual': '{scope}差异暂不支持自动接受，请在 Word 中手动调整',
  'msg.acceptFailed': '操作失败：{error}',
  'msg.kept': '已保留左版：{snippet}',
  'msg.keptAll': '已全部保留左版（{count} 处差异）',
  'msg.batchFailed': '批量接受失败：{error}',
  'msg.langSwitched': '界面语言已切换',
  'msg.noRevisions': '该侧文档没有可处理的修订',
  'msg.reviewStep': '修订 {index}/{total}：{kind} {text}',
  'msg.reviewAccepted': '已接受当前修订（{count} 处）',
  'msg.reviewRejected': '已拒绝当前修订（{count} 处）',
  'msg.reviewAllAccepted': '已接受全部修订（{count} 处）',
  'msg.reviewAllRejected': '已拒绝全部修订（{count} 处）',
  'msg.reviewResolveFailed': '修订处理失败：{error}',

  'export.suffix': '比对结果',
  'export.suffixRev': '含修订',
  'export.defaultName': '比对结果',
  'note.revisionsAccepted': '已接受 {count} 处修订',
  'note.revisionsKept': '保留 {count} 处修订痕迹',
  'note.revisionsGenerated': '对比生成 {count} 处修订',
  'note.noRevisions': '无修订痕迹',
  'note.structural': '{count} 处段落/表格结构修订需在 Word 中确认',
  'note.cleanFailed': '修订清理失败：{error}',
  'note.remaining': '仍有 {count} 处修订未清理',
  'note.comments': '保留 {count} 条批注',
  'note.sep': '，',

  'fmt.sep': '、',
  'fmt.style': '段落样式',
  'fmt.alignment': '对齐方式',
  'fmt.indent': '缩进',
  'fmt.lineSpacing': '行距',
  'fmt.spacing': '段间距',
  'fmt.numbering': '编号',
  'fmt.bold': '加粗',
  'fmt.italic': '斜体',
  'fmt.underline': '下划线',
  'fmt.strike': '删除线',
  'fmt.size': '字号',
  'fmt.font': '字体',
  'fmt.color': '颜色',
  'fmt.highlight': '高亮',
  'fmt.vertical': '上下标',
  'fmt.generic': '格式',

  'hl.sensitive': '敏感字段变更',
  'hl.format': '格式变更',
  'hl.formatWith': '格式变更：{summary}',

  'accept.noLeft': '该差异没有左侧段落，无法改写到左文档',
  'accept.ignoredOnly': '该差异仅由忽略规则判定，无需修改',
  'accept.outOfBounds': '差异位置越界（偏移 {offset}），文档可能已变化，请重新比对',
  'accept.execFailed': '改写左文档失败：{code} {reason}',
  'accept.applied': '已接受 {count} 处修改',
  'accept.unchanged': '文档没有变化',
  'accept.missingRight': '缺少右侧段落内容',
  'accept.anchorUnresolved': '无法解析插入锚点的段落标识，请重新比对后再试',
  'accept.insertFailed': '未能定位插入位置（锚点 {anchors}）',
  'accept.inserted': '已把右侧新增段落写入左文档',
  'accept.missingLeft': '缺少左侧段落标识',
  'accept.deleteFailed': '未能删除段落（标识 {id}）',
  'accept.deleted': '已按右侧删除该段落',
  'accept.unknown': '未知的差异类型',
  'accept.listSep': '、',
  'accept.batch.none': '没有可批量接受的差异',
  'accept.batch.prefix': '批量接受右侧：{parts}',
  'accept.batch.modified': '修改 {count} 处',
  'accept.batch.inserted': '新增 {count} 段',
  'accept.batch.deleted': '删除 {count} 段',
  'accept.batch.skippedFormat': '跳过 {count} 处仅格式差异',
  'accept.batch.skippedOther': '跳过 {count} 处无需修改项',
  'accept.batch.skippedStory': '跳过 {count} 处页眉/页脚差异（需在 Word 中手动调整）',
  'accept.batch.storyOnly': '仅剩 {count} 处页眉/页脚差异，需在 Word 中手动调整',
  'accept.batch.failed': '失败 {count} 处，请重新比对后再试',
  'accept.batch.sep': '，',

  'report.title': '合同差异报告',
  'report.leftFile': '旧版文件',
  'report.rightFile': '新版文件',
  'report.missingFile': '（未选择）',
  'report.generatedAt': '生成时间',
  'report.stats': '统计',
  'report.rules': '忽略规则',
  'report.chunks': '差异明细',
  'report.kind': '类型',
  'report.leftText': '旧版内容',
  'report.rightText': '新版内容',
  'report.note': '备注',
  'report.noChunks': '当前没有差异',
  'report.kept': '已保留左版',
  'report.ruleOn': '开启',
  'report.ruleOff': '关闭',
  'report.ruleSep': '：',
  'report.fileSuffix': '差异报告',
  'msg.reportExported': '已导出差异报告',
  'msg.reportEmpty': '当前没有差异，无需导出报告',
} as const;

export type I18nKey = keyof typeof zh;

const en: Record<I18nKey, string> = {
  'app.title': 'Contract Diff',
  'app.subtitle': 'Side-by-side DOCX review · diff navigation · accept/keep loop',
  'app.langTitle': 'Switch interface language',

  'file.openLeft': 'Open old (left)',
  'file.openRight': 'Open new (right)',
  'file.exportLeft': 'Export left',
  'file.exportRight': 'Export right',
  'file.exportLeftRev': 'Export left (with revisions)',
  'file.exportRightRev': 'Export right (with revisions)',

  'kind.modified': 'Modified',
  'kind.added': 'Added',
  'kind.deleted': 'Deleted',

  'detail.left': 'L',
  'detail.right': 'R',
  'detail.empty': '(empty)',
  'detail.sensitive': 'Sensitive',
  'detail.formatTag': 'Format',
  'detail.formatWith': 'Format: {summary}',
  'detail.formatFallback': 'changed',

  'card.close': 'Close',
  'card.absent': 'No paragraph on this side',

  'stats.modified': 'Modified {count}',
  'stats.added': 'Added {count}',
  'stats.deleted': 'Deleted {count}',
  'stats.formatted': 'Format {count}',
  'stats.total': 'Total {count}',
  'stats.groups': 'Groups {count}',
  'stats.kept': 'Kept left {count}',
  'stats.similarity': 'Similarity {value}',

  'nav.prev': 'Previous',
  'nav.next': 'Next',
  'nav.placeholder': '— / —',

  'action.accept': 'Accept right',
  'action.acceptAll': 'Accept all',
  'action.acceptAllTitle':
    'Accept all pending text and structure changes; format-only differences are skipped',
  'action.keep': 'Keep left',
  'action.keepAll': 'Keep all',
  'action.keepAllTitle': 'Mark every difference as kept on the left',
  'action.recompute': 'Compare again',
  'action.report': 'Export report',
  'action.syncScrollOn': 'Sync scroll: on',
  'action.syncScrollOff': 'Sync scroll: off',
  'action.syncScrollTitle': 'Toggle synchronized scrolling between panes',
  'action.autosaveOn': 'Autosave: on',
  'action.autosaveOff': 'Autosave: off',
  'action.autosaveTitle': 'Toggle autosave after edits',

  'rules.whitespace': 'Ignore whitespace',
  'rules.fullwidth': 'Ignore full/half width',
  'rules.dates': 'Ignore dates',
  'rules.companyNames': 'Ignore company names',
  'rules.companyPlaceholder': 'Company keywords, comma separated',
  'rules.headersFooters': 'Compare headers/footers',

  'scope.header': 'Header',
  'scope.footer': 'Footer',

  'pane.author': 'Contract Diff',
  'pane.leftTitle': 'Old contract',
  'pane.leftHint': 'Click “Open old (left)” to load a DOCX',
  'pane.rightTitle': 'New contract',
  'pane.rightHint': 'Click “Open new (right)” to load a DOCX',
  'pane.ready': 'Ready',
  'pane.notLoaded': 'Not loaded',
  'pane.loading': 'Opening document…',
  'pane.editorLoading': 'Loading editor…',
  'pane.revisions': 'Revisions {count}',
  'pane.comments': 'Comments {count}',
  'pane.reviewTitle':
    'Tracked changes are compared as the final version; format detection is paused',
  'pane.editOn': 'Editing: on',
  'pane.editOff': 'Editing: off',
  'pane.editTitle': 'Toggle editing for this document',
  'pane.trackOn': 'Track: on',
  'pane.trackOff': 'Track: off',
  'pane.trackTitle': 'Toggle track changes (edits are recorded as revisions when on)',
  'pane.save': 'Save',
  'pane.saveTitle': 'Save the current edits of this document',
  'pane.unsaved': 'Unsaved',
  'pane.unsavedTitle': 'This document has unsaved edits',
  'pane.revPrev': 'Previous revision',
  'pane.revNext': 'Next revision',
  'pane.revCount': 'Revision {index}/{total}',
  'pane.acceptRev': 'Accept current revision',
  'pane.rejectRev': 'Reject current revision',
  'pane.acceptAllRev': 'Accept all revisions',
  'pane.rejectAllRev': 'Reject all revisions',
  'pane.revInsert': 'Insert',
  'pane.revDelete': 'Delete',
  'pane.revEmpty': '(no text)',

  'mobile.tabsTitle': 'Switch pane',
  'mobile.left': 'Old',
  'mobile.right': 'New',

  'status.paragraphs': 'Paragraphs: left {left} · right {right} · scroll sync {state}',
  'status.syncOn': 'on',
  'status.syncOff': 'idle',

  'msg.initial': 'Load the old and new contracts (.docx) to begin',
  'msg.noDiff': 'No differences under the current ignore rules',
  'msg.onlyDocx': 'Only .docx / .doc files are supported',
  'msg.readFailed': 'Failed to read file: {error}',
  'msg.convertFailed':
    'Failed to convert document: {error} (.doc needs server-side LibreOffice; you can also save it as .docx in Word)',
  'msg.loaded': 'Loaded the {side} document: {name}{note}',
  'msg.side.left': 'left',
  'msg.side.right': 'right',
  'msg.revisionNote': '; tracked changes detected, comparing the final version',
  'msg.needLeft': 'Load the left document first',
  'msg.needRight': 'Load the right document first',
  'msg.exported': 'Exported the {side} document ({notes})',
  'msg.exportFailed': 'Export failed: {error}',
  'msg.saved': 'Saved the {side} document',
  'msg.saveFailed': 'Save failed: {error}',
  'msg.formatOnly':
    'This difference is format-only; adjust it manually in Word',
  'msg.storyManual': '{scope} differences cannot be accepted automatically; adjust them in Word',
  'msg.acceptFailed': 'Operation failed: {error}',
  'msg.kept': 'Kept left version: {snippet}',
  'msg.keptAll': 'Kept the left version for all {count} differences',
  'msg.batchFailed': 'Batch accept failed: {error}',
  'msg.langSwitched': 'Language switched',
  'msg.noRevisions': 'This document has no revisions to resolve',
  'msg.reviewStep': 'Revision {index}/{total}: {kind} {text}',
  'msg.reviewAccepted': 'Accepted the current revision ({count})',
  'msg.reviewRejected': 'Rejected the current revision ({count})',
  'msg.reviewAllAccepted': 'Accepted all revisions ({count})',
  'msg.reviewAllRejected': 'Rejected all revisions ({count})',
  'msg.reviewResolveFailed': 'Failed to resolve revision: {error}',

  'export.suffix': 'diff-result',
  'export.suffixRev': 'with-revisions',
  'export.defaultName': 'diff-result',
  'note.revisionsAccepted': 'accepted {count} revisions',
  'note.revisionsKept': 'kept {count} revisions',
  'note.revisionsGenerated': 'generated {count} revisions by comparison',
  'note.noRevisions': 'no tracked changes',
  'note.structural': '{count} paragraph/table structure revisions need confirmation in Word',
  'note.cleanFailed': 'revision cleanup failed: {error}',
  'note.remaining': '{count} revisions remain',
  'note.comments': '{count} comments preserved',
  'note.sep': ', ',

  'fmt.sep': ', ',
  'fmt.style': 'paragraph style',
  'fmt.alignment': 'alignment',
  'fmt.indent': 'indent',
  'fmt.lineSpacing': 'line spacing',
  'fmt.spacing': 'paragraph spacing',
  'fmt.numbering': 'numbering',
  'fmt.bold': 'bold',
  'fmt.italic': 'italic',
  'fmt.underline': 'underline',
  'fmt.strike': 'strikethrough',
  'fmt.size': 'font size',
  'fmt.font': 'font',
  'fmt.color': 'color',
  'fmt.highlight': 'highlight',
  'fmt.vertical': 'super/subscript',
  'fmt.generic': 'format',

  'hl.sensitive': 'sensitive field change',
  'hl.format': 'format change',
  'hl.formatWith': 'format change: {summary}',

  'accept.noLeft': 'The difference has no left paragraph to rewrite',
  'accept.ignoredOnly': 'Nothing to change (decided by ignore rules)',
  'accept.outOfBounds': 'Difference offset {offset} is out of range; compare again',
  'accept.execFailed': 'Failed to rewrite the left document: {code} {reason}',
  'accept.applied': 'Accepted {count} changes',
  'accept.unchanged': 'The document did not change',
  'accept.missingRight': 'Missing right-side paragraph',
  'accept.anchorUnresolved': 'Cannot resolve the insert anchor; compare again',
  'accept.insertFailed': 'Could not locate the insert position (anchors: {anchors})',
  'accept.inserted': 'Inserted the new right-side paragraph into the left document',
  'accept.missingLeft': 'Missing left-side paragraph id',
  'accept.deleteFailed': 'Could not delete the paragraph (id: {id})',
  'accept.deleted': 'Deleted the paragraph as in the right document',
  'accept.unknown': 'Unknown difference type',
  'accept.listSep': ', ',
  'accept.batch.none': 'Nothing to accept',
  'accept.batch.prefix': 'Batch accept right: {parts}',
  'accept.batch.modified': '{count} modified',
  'accept.batch.inserted': '{count} inserted',
  'accept.batch.deleted': '{count} deleted',
  'accept.batch.skippedFormat': 'skipped {count} format-only',
  'accept.batch.skippedOther': 'skipped {count} no-op',
  'accept.batch.skippedStory':
    'skipped {count} header/footer difference(s); adjust them in Word',
  'accept.batch.storyOnly':
    '{count} header/footer difference(s) remain; adjust them in Word',
  'accept.batch.failed': '{count} failed; compare again',
  'accept.batch.sep': ', ',

  'report.title': 'Contract Diff Report',
  'report.leftFile': 'Old document',
  'report.rightFile': 'New document',
  'report.missingFile': '(not selected)',
  'report.generatedAt': 'Generated at',
  'report.stats': 'Summary',
  'report.rules': 'Ignore rules',
  'report.chunks': 'Differences',
  'report.kind': 'Kind',
  'report.leftText': 'Old text',
  'report.rightText': 'New text',
  'report.note': 'Notes',
  'report.noChunks': 'No differences',
  'report.kept': 'Kept left',
  'report.ruleOn': 'on',
  'report.ruleOff': 'off',
  'report.ruleSep': ': ',
  'report.fileSuffix': 'diff-report',
  'msg.reportExported': 'Exported the diff report',
  'msg.reportEmpty': 'No differences to report',
};

const DICTS: Record<Lang, Record<I18nKey, string>> = { zh, en };

export type Translate = (key: I18nKey, params?: Record<string, string | number>) => string;

export interface I18n {
  t: Translate;
  getLang(): Lang;
  setLang(lang: Lang): void;
  subscribeLang(listener: () => void): () => void;
}

export interface I18nOptions {
  /** Overrides the initial language; defaults to the persisted one. */
  lang?: Lang;
  /** Pass `null` when the host owns the language and nothing should be persisted. */
  storageKey?: string | null;
}

function readStoredLang(storageKey: string | null): Lang {
  if (!storageKey) return 'zh';
  try {
    const stored = localStorage.getItem(storageKey);
    return stored === 'en' ? 'en' : 'zh';
  } catch {
    return 'zh';
  }
}

export function createI18n(options: I18nOptions = {}): I18n {
  const storageKey = options.storageKey === undefined ? STORAGE_KEY : options.storageKey;
  const listeners = new Set<() => void>();
  let current: Lang = options.lang ?? readStoredLang(storageKey);

  const t: Translate = (key, params) => {
    const template = DICTS[current][key] ?? DICTS.zh[key] ?? key;
    if (!params) return template;
    return template.replace(/\{(\w+)\}/g, (match, name: string) =>
      name in params ? String(params[name]) : match,
    );
  };

  return {
    t,
    getLang: () => current,
    setLang(lang: Lang): void {
      if (lang === current) return;
      current = lang;
      if (storageKey) {
        try {
          localStorage.setItem(storageKey, lang);
        } catch {
          // Storage can be unavailable (private mode); the session keeps the chosen language.
        }
      }
      for (const listener of listeners) listener();
    },
    subscribeLang(listener: () => void): () => void {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
  };
}

const defaultI18n = createI18n();

export const t: Translate = defaultI18n.t;
export const getLang = defaultI18n.getLang;
export const setLang = defaultI18n.setLang;
export const subscribeLang = defaultI18n.subscribeLang;
