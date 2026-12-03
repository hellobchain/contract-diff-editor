export interface IgnoreRules {
  whitespace: boolean;
  fullwidth: boolean;
  dates: boolean;
  companyNames: boolean;
  companyKeywords: string[];
}

export const DEFAULT_RULES: IgnoreRules = {
  whitespace: true,
  fullwidth: true,
  dates: false,
  companyNames: false,
  companyKeywords: [],
};

export const DATE_PATTERN =
  /(?:\d{4}\s*[年./\-]\s*\d{1,2}\s*[月./\-]\s*\d{1,2}\s*日?)|(?:\d{1,2}\s*月\s*\d{1,2}\s*日)|(?:(?:19|20)\d{2}\s*年(?:\s*\d{1,2}\s*月)?)/g;

const CJK_PUNCT = /[\s，。；：、,.;:!！?？（）()【】[\]「」《》"'“”‘’—\-_]/g;

export function toHalfwidth(text: string): string {
  let out = '';
  for (const ch of text) {
    const code = ch.codePointAt(0)!;
    if (code === 0x3000) {
      out += ' ';
    } else if (code >= 0xff01 && code <= 0xff5e) {
      out += String.fromCodePoint(code - 0xfee0);
    } else {
      out += ch;
    }
  }
  return out;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

export function replaceCompanyNames(text: string, keywords: readonly string[]): string {
  let out = text;
  for (const keyword of keywords) {
    const trimmed = keyword.trim();
    if (!trimmed) continue;
    out = out.replace(new RegExp(escapeRegExp(trimmed), 'gi'), '〔公司〕');
  }
  return out;
}

export interface Span {
  start: number;
  end: number;
}

export function findCompanySpans(text: string, keywords: readonly string[]): Span[] {
  const spans: Span[] = [];
  for (const keyword of keywords) {
    const trimmed = keyword.trim();
    if (!trimmed) continue;
    const pattern = new RegExp(escapeRegExp(trimmed), 'gi');
    let match: RegExpExecArray | null;
    while ((match = pattern.exec(text)) !== null) {
      if (match[0].length === 0) continue;
      spans.push({ start: match.index, end: match.index + match[0].length });
    }
  }
  return spans.sort((a, b) => a.start - b.start);
}

export function normalizeText(text: string, rules: IgnoreRules): string {
  let out = text;
  if (rules.companyNames && rules.companyKeywords.length > 0) {
    out = replaceCompanyNames(out, rules.companyKeywords);
  }
  if (rules.fullwidth) {
    out = toHalfwidth(out);
  }
  if (rules.dates) {
    out = out.replace(DATE_PATTERN, '〔日期〕');
    DATE_PATTERN.lastIndex = 0;
  }
  if (rules.whitespace) {
    out = out.replace(/\s+/g, '');
  }
  return out;
}

export function textsEqual(left: string, right: string, rules: IgnoreRules): boolean {
  return normalizeText(left, rules) === normalizeText(right, rules);
}

export function isOnlyIgnorable(text: string, rules: IgnoreRules): boolean {
  if (normalizeText(text, rules).length === 0) return true;
  if (rules.dates) {
    const rest = text.replace(DATE_PATTERN, '');
    if (rest.replace(CJK_PUNCT, '').length === 0) return true;
  }
  return false;
}

export function isOnlyDates(text: string): boolean {
  const rest = text.replace(DATE_PATTERN, '');
  return rest.replace(CJK_PUNCT, '').length === 0;
}
