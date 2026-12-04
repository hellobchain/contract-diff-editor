import { getLang, t, type I18nKey } from '../i18n';
import type { IgnoreRules } from './normalize';
import { formatSimilarity, type Similarity } from './similarity';
import type { ChunkKind, DiffChunk, DiffResult } from './types';

export interface DiffReportInput {
  result: DiffResult;
  similarity?: Similarity | null;
  leftName: string | null;
  rightName: string | null;
  rules: IgnoreRules;
  kept: ReadonlySet<string>;
  generatedAt: Date;
}

const KIND_KEYS: Record<ChunkKind, I18nKey> = {
  modified: 'kind.modified',
  added: 'kind.added',
  deleted: 'kind.deleted',
};

function escapeHtml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function chunkNotes(chunk: DiffChunk, kept: boolean): string[] {
  const notes: string[] = [];
  if (chunk.formatChanged) {
    notes.push(
      t('detail.formatWith', {
        summary: chunk.formatSummary || t('detail.formatFallback'),
      }),
    );
  }
  if (chunk.sensitiveOnly) notes.push(t('detail.sensitive'));
  if (kept) notes.push(t('report.kept'));
  return notes;
}

function cellText(text: string | undefined): string {
  if (!text) return `<span class="empty">${escapeHtml(t('detail.empty'))}</span>`;
  return escapeHtml(text);
}

function ruleValue(enabled: boolean): string {
  return enabled ? t('report.ruleOn') : t('report.ruleOff');
}

export function buildDiffReport(input: DiffReportInput): string {
  const { result, similarity, leftName, rightName, rules, kept, generatedAt } = input;
  const lang = getLang();
  const locale = lang === 'zh' ? 'zh-CN' : 'en-US';
  const stats = result.stats;

  const rows = result.chunks
    .map((chunk, index) => {
      const notes = chunkNotes(chunk, kept.has(chunk.id));
      return [
        '<tr>',
        `<td class="num">${index + 1}</td>`,
        `<td class="kind kind-${chunk.kind}">${escapeHtml(t(KIND_KEYS[chunk.kind]))}</td>`,
        `<td>${cellText(chunk.left?.text)}</td>`,
        `<td>${cellText(chunk.right?.text)}</td>`,
        `<td>${escapeHtml(notes.join(t('note.sep')))}</td>`,
        '</tr>',
      ].join('\n');
    })
    .join('\n');

  const emptyRow = `<tr><td colspan="5" class="empty">${escapeHtml(t('report.noChunks'))}</td></tr>`;

  const summary = [
    t('stats.modified', { count: stats.modified }),
    t('stats.added', { count: stats.added }),
    t('stats.deleted', { count: stats.deleted }),
    t('stats.formatted', { count: stats.formatted }),
    t('stats.total', { count: stats.total }),
    t('stats.groups', { count: stats.groups }),
    ...(similarity
      ? [t('stats.similarity', { value: formatSimilarity(similarity.ratio) })]
      : []),
  ]
    .map((item) => `<span>${escapeHtml(item)}</span>`)
    .join('');

  const ruleLines = [
    `${t('rules.whitespace')}${t('report.ruleSep')}${ruleValue(rules.whitespace)}`,
    `${t('rules.fullwidth')}${t('report.ruleSep')}${ruleValue(rules.fullwidth)}`,
    `${t('rules.dates')}${t('report.ruleSep')}${ruleValue(rules.dates)}`,
    `${t('rules.companyNames')}${t('report.ruleSep')}${ruleValue(rules.companyNames)}`,
  ];
  if (rules.companyKeywords.length > 0) {
    ruleLines.push(
      `${t('rules.companyPlaceholder')}${t('report.ruleSep')}${rules.companyKeywords.join(t('fmt.sep'))}`,
    );
  }

  const fileRow = (label: I18nKey, name: string | null) =>
    `<tr><th>${escapeHtml(t(label))}</th><td>${escapeHtml(name ?? t('report.missingFile'))}</td></tr>`;

  return `<!doctype html>
<html lang="${lang === 'zh' ? 'zh-CN' : 'en'}">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(t('report.title'))}</title>
<style>
body { font-family: 'Segoe UI', 'Microsoft YaHei', system-ui, sans-serif; margin: 32px; color: #1f2937; font-size: 13px; }
h1 { font-size: 20px; margin: 0 0 4px; }
.sub { margin: 0 0 16px; color: #64748b; font-size: 12px; }
h2 { font-size: 15px; margin: 20px 0 8px; }
table { border-collapse: collapse; width: 100%; }
th, td { border: 1px solid #cbd5e1; padding: 6px 8px; vertical-align: top; text-align: left; font-size: 12px; }
th { background: #f1f5f9; }
table.meta { width: auto; }
ul { margin: 0; padding-left: 20px; }
.summary span { display: inline-block; margin: 0 12px 6px 0; padding: 2px 10px; border: 1px solid #cbd5e1; border-radius: 999px; font-size: 12px; }
td.num { text-align: right; color: #64748b; width: 36px; }
td.kind { white-space: nowrap; font-weight: 600; }
.kind-modified { color: #b45309; }
.kind-added { color: #15803d; }
.kind-deleted { color: #b91c1c; }
.empty { color: #94a3b8; }
@media print { body { margin: 12mm; } }
</style>
</head>
<body>
<h1>${escapeHtml(t('report.title'))}</h1>
<p class="sub">${escapeHtml(t('app.title'))} · ${escapeHtml(generatedAt.toLocaleString(locale))}</p>
<table class="meta">
${fileRow('report.leftFile', leftName)}
${fileRow('report.rightFile', rightName)}
${fileRow('report.generatedAt', generatedAt.toLocaleString(locale))}
</table>
<h2>${escapeHtml(t('report.stats'))}</h2>
<div class="summary">${summary}</div>
<h2>${escapeHtml(t('report.rules'))}</h2>
<ul>${ruleLines.map((line) => `<li>${escapeHtml(line)}</li>`).join('')}</ul>
<h2>${escapeHtml(t('report.chunks'))}</h2>
<table class="chunks">
<thead>
<tr><th>#</th><th>${escapeHtml(t('report.kind'))}</th><th>${escapeHtml(t('report.leftText'))}</th><th>${escapeHtml(t('report.rightText'))}</th><th>${escapeHtml(t('report.note'))}</th></tr>
</thead>
<tbody>
${rows || emptyRow}
</tbody>
</table>
</body>
</html>
`;
}

export function diffReportFileName(sourceName: string | null): string {
  const base = sourceName ? sourceName.replace(/\.docx$/i, '') : t('export.defaultName');
  return `${base}-${t('report.fileSuffix')}.html`;
}
