/**
 * 将 `template_match`（合同 vs 模板）比对结果转换为当前项目前端可消费的 `chunks[]` 结构。
 *
 * 背景：`template_match` 的差异点用「全局字符偏移」定位（`start/end` 相对合同全文，
 * `template_start/template_end` 相对模板全文），而当前项目的 `chunks[]` 用「段落
 * blockId + 段内 {start,length}」定位。本模块借助合同/模板的段落切分，把全局偏移
 * 换算成段内偏移，并映射成 `modified/added/deleted` 三种 kind，供双屏高亮、计数、
 * 导航与差异卡片复用。
 *
 * 仅用于展示：`same_matches`（一致片段）、`missing` 锚点、`FILL`/`INSERT` 的精确
 * edits 在 `chunks[]` 中没有对应落点，转换时会降级或丢弃，不接受/拒绝闭环。
 */

const KIND_MAP = {
  REPLACE: 'modified',
  FILL: 'modified',
  INSERT: 'modified',
  NEW: 'added',
  REMOVED: 'deleted',
};

/**
 * 把段落列表建成「全局偏移 → 段落」的索引。
 * 段落按顺序拼接成全文，记录每段的 [start, end) 全局区间。
 * @param {Array<{blockId:string,text:string}>} paragraphs
 * @returns {Array<{blockId:string,text:string,start:number,end:number}>}
 */
function buildIndex(paragraphs) {
  let offset = 0;
  return paragraphs.map((para) => {
    const entry = {
      blockId: para.blockId,
      text: para.text,
      start: offset,
      end: offset + para.text.length,
    };
    offset += para.text.length;
    return entry;
  });
}

/**
 * 全局偏移 → 段落 + 段内偏移。
 * 段落区间为左闭右开 [start, end)，偏移落在段内即归属该段；恰在段尾的偏移归属下一段。
 * @param {number} offset 全局字符偏移
 * @param {Array<{blockId:string,text:string,start:number,end:number}>} index
 * @returns {{blockId:string,text:string,start:number}|null}
 */
function locate(offset, index) {
  if (index.length === 0) return null;
  const para = index.find((entry) => offset >= entry.start && offset < entry.end);
  if (!para) return null;
  return { blockId: para.blockId, text: para.text, start: offset - para.start };
}

/**
 * 把单个 `foci` 差异点转换为一个 chunk。
 * @param {object} focus `template_match.foci[]` 中的一项
 * @param {Array} contractIndex 合同全文段落索引
 * @param {Array} templateIndex 模板全文段落索引
 */
function toChunk(focus, contractIndex, templateIndex) {
  const kind = KIND_MAP[focus.kind] ?? 'modified';

  if (kind === 'added') {
    // NEW：整句新增。合同侧无对应段落，新增文本落在合同某段内。
    const right = locate(focus.start, contractIndex);
    return {
      id: `tm:${focus.focus_id}`,
      kind,
      left: null,
      right: right ? { blockId: right.blockId, text: right.text } : null,
      leftRanges: [],
      rightRanges:
        right && focus.end > focus.start
          ? [{ start: right.start, length: focus.end - focus.start }]
          : [],
      leftSensitive: [],
      rightSensitive: [],
      edits: [],
      sensitiveOnly: false,
      formatChanged: false,
      formatSummary: '',
    };
  }

  if (kind === 'deleted') {
    // REMOVED：句内删除。合同侧零宽（start==end），模板侧指向被删文本。
    const left = locate(focus.start, contractIndex);
    return {
      id: `tm:${focus.focus_id}`,
      kind,
      left: left ? { blockId: left.blockId, text: left.text } : null,
      right: null,
      leftRanges: [],
      rightRanges: [],
      leftSensitive: [],
      rightSensitive: [],
      edits: [],
      sensitiveOnly: false,
      formatChanged: false,
      formatSummary: '',
    };
  }

  // modified：REPLACE / FILL / INSERT。合同侧与模板侧都有对应段落。
  const left = locate(focus.start, contractIndex);
  const right = locate(focus.template_start ?? 0, templateIndex);
  return {
    id: `tm:${focus.focus_id}`,
    kind,
    left: left ? { blockId: left.blockId, text: left.text } : null,
    right: right ? { blockId: right.blockId, text: right.text } : null,
    leftRanges:
      left && focus.end > focus.start
        ? [{ start: left.start, length: focus.end - focus.start }]
        : [],
    rightRanges:
      right && focus.template_end != null && focus.template_end > (focus.template_start ?? 0)
        ? [{ start: right.start, length: focus.template_end - (focus.template_start ?? 0) }]
        : [],
    leftSensitive: [],
    rightSensitive: [],
    edits: [],
    sensitiveOnly: false,
    formatChanged: false,
    formatSummary: '',
  };
}

/**
 * 将 `template_match` 结果转换为 `chunks[]` 结构。
 * @param {object} templateMatch `delta.template_match` 对象
 * @param {Array<{blockId:string,text:string}>} contractParagraphs 合同全文段落
 * @param {Array<{blockId:string,text:string}>} templateParagraphs 模板全文段落
 * @returns {{chunks:Array,groups:Array,leftToRight:object,rightToLeft:object,stats:object}}
 */
export function templateMatchToChunks(templateMatch, contractParagraphs, templateParagraphs) {
  const contractIndex = buildIndex(contractParagraphs);
  const templateIndex = buildIndex(templateParagraphs);

  const foci = Array.isArray(templateMatch?.foci) ? templateMatch.foci : [];
  const chunks = foci.map((focus) => toChunk(focus, contractIndex, templateIndex));

  const stats = {
    modified: chunks.filter((chunk) => chunk.kind === 'modified').length,
    added: chunks.filter((chunk) => chunk.kind === 'added').length,
    deleted: chunks.filter((chunk) => chunk.kind === 'deleted').length,
    formatted: 0,
    total: chunks.length,
    groups: chunks.length,
  };

  return {
    chunks,
    groups: chunks.map((chunk) => ({ chunks: [chunk] })),
    leftToRight: {},
    rightToLeft: {},
    stats,
  };
}