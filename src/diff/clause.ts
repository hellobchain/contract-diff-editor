import type { ParaInfo } from './types';

export interface Section {
  key: string;
  heading: ParaInfo | null;
  paragraphs: ParaInfo[];
}

const CN_NUM = '零〇一二三四五六七八九十百千万';

/**
 * "第4条第7款：…" and "第4条（一）…" start with an article token but are
 * numbered body paragraphs inside that article. Splitting them into sections
 * would give every paragraph its own occurrence-suffixed key, which shifts as
 * soon as one paragraph is inserted or deleted, so key pairing would then
 * mismatch all following paragraphs.
 */
const SUB_ITEM_PREFIX = new RegExp(
  `^(?:第\\s*[${CN_NUM}\\d]+\\s*[条款项]|[（(]\\s*[${CN_NUM}\\d]+\\s*[)）]|[${CN_NUM}\\d]+\\s*[、.．]|[①-⑳])`,
);

function isArticleBody(rest: string): boolean {
  const body = rest.trimStart();
  if (SUB_ITEM_PREFIX.test(body)) return true;
  return /[。；;！？!?，,]/.test(body) || body.length > 24;
}

export function clauseHeadingKey(text: string): string | null {
  const t = text.trim();
  if (!t) return null;

  let m = t.match(new RegExp(`^第\\s*([${CN_NUM}\\d]+)\\s*([条章节款项])`));
  if (m) {
    return isArticleBody(t.slice(m[0].length)) ? null : `${m[2]}:${m[1]}`;
  }

  m = t.match(/^(\d+(?:\.\d+)*)\s*[、.．]/);
  if (m) return `num:${m[1]}`;

  m = t.match(new RegExp(`^([${CN_NUM}]+)\\s*[、.．]`));
  if (m) return `cn:${m[1]}`;

  m = t.match(new RegExp(`^[（(]\\s*([${CN_NUM}\\d]+)\\s*[)）]`));
  if (m) return `item:${m[1]}`;

  return null;
}

const HEADING_HINTS =
  /(合同|协议|条款|附件|附录|声明|承诺|通知|定义|前言|保密|违约|责任|争议|解决|生效|期限|价款|付款|交付|验收|其他|甲方|乙方|权利|义务|陈述|保证|终止|解除|不可抗力)/;

export function looksLikeHeading(text: string): boolean {
  const t = text.trim();
  if (t.length < 2 || t.length > 20) return false;
  if (/[。；;！？!?，,：:]/.test(t)) return false;
  return HEADING_HINTS.test(t);
}

export function hashText(text: string): string {
  let hash = 5381;
  for (let i = 0; i < text.length; i++) {
    hash = ((hash << 5) + hash + text.charCodeAt(i)) | 0;
  }
  return (hash >>> 0).toString(36);
}

export function buildSections(paragraphs: readonly ParaInfo[]): Section[] {
  const sections: Section[] = [];
  let current: Section = { key: 'pre', heading: null, paragraphs: [] };
  let emittedAny = false;
  const occurrence = new Map<string, number>();

  const pushCurrent = () => {
    if (current.paragraphs.length > 0 || current.heading) {
      sections.push(current);
      emittedAny = true;
    }
  };

  for (const para of paragraphs) {
    const explicit = clauseHeadingKey(para.text);
    const fallback =
      explicit === null && looksLikeHeading(para.text) ? `h:${hashText(para.text.trim())}` : null;
    const baseKey = explicit ?? fallback;

    if (baseKey) {
      pushCurrent();
      const seen = occurrence.get(baseKey) ?? 0;
      occurrence.set(baseKey, seen + 1);
      const key = seen === 0 ? baseKey : `${baseKey}~${seen}`;
      current = { key, heading: para, paragraphs: [para] };
    } else {
      current.paragraphs.push(para);
    }
  }
  pushCurrent();

  if (!emittedAny) {
    return [{ key: 'pre', heading: null, paragraphs: [] }];
  }
  return sections;
}

export function sectionBaseKey(key: string): string {
  return key.replace(/~\d+$/, '');
}
