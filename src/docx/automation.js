import { createBrowserAutomationHost } from '@docx-editor.dev/core/editor';

function failureDetail(result) {
  if (result && result.status === 'error') {
    return `${result.error.code}: ${result.error.message}`;
  }
  return '批次被拒绝';
}

function handleResult(
  result,
  what,
) {
  if (!result || result.status !== 'ok' || result.value.kind !== 'handle') {
    throw new Error(`${what} 未返回句柄（${failureDetail(result)}）`);
  }
  return result.value.handle;
}

function readBody(host) {
  const docResponse = host.execute({ operations: [{ op: 'getDocument' }] });
  const bodyResponse = host.execute({
    operations: [{ op: 'getBody', document: handleResult(docResponse.results[0], '读取文档根节点') }],
  });
  return handleResult(bodyResponse.results[0], '读取文档正文');
}

function readParagraphIds(
  host,
  body,
) {
  const response = host.execute({ operations: [{ op: 'getParagraphs', body }] });
  const first = response.results[0];
  if (!first || first.status !== 'ok' || first.value.kind !== 'handles') {
    throw new Error(`读取段落列表失败（${failureDetail(first)}）`);
  }
  const handles = first.value.handles;
  if (handles.length === 0) return new Map();
  const idResponse = host.execute({
    operations: handles.map((paragraph) => ({ op: 'getParagraphId', paragraph })),
  });
  const byId = new Map();
  handles.forEach((handle, index) => {
    const result = idResponse.results[index];
    if (result && result.status === 'ok' && result.value.kind === 'text' && result.value.text) {
      byId.set(result.value.text, handle);
    }
  });
  return byId;
}

function insertOne(
  host,
  anchor,
  where,
  text,
) {
  const response = host.execute({
    operations: [{ op: 'insertParagraph', anchor, where, text }],
  });
  return handleResult(response.results[0], '插入段落');
}

export function applyStructurePlan(
  instance,
  plan,
) {
  const inserts = plan.inserts.filter((group) => group.texts.length > 0);
  const deletes = plan.deleteParaIds.filter(Boolean);
  const outcome = { inserted: 0, deleted: 0, missingAnchors: [] };
  if (inserts.length === 0 && deletes.length === 0) return outcome;

  const host = createBrowserAutomationHost(instance);
  try {
    const body = readBody(host);
    let byId = null;
    const ids = () => {
      if (!byId) byId = readParagraphIds(host, body);
      return byId;
    };

    for (const group of inserts) {
      if (group.texts.length === 0) continue;
      let current;
      let currentWhere;
      if (group.afterParaId) {
        const handle = ids().get(group.afterParaId);
        if (!handle) {
          outcome.missingAnchors.push(group.afterParaId);
          continue;
        }
        current = { paragraph: handle };
        currentWhere = 'after';
      } else if (group.beforeParaId) {
        const handle = ids().get(group.beforeParaId);
        if (!handle) {
          outcome.missingAnchors.push(group.beforeParaId);
          continue;
        }
        current = { paragraph: handle };
        currentWhere = 'before';
      } else {
        current = { body, at: 'first' };
        currentWhere = 'before';
      }
      for (const text of group.texts) {
        const inserted = insertOne(host, current, currentWhere, text);
        outcome.inserted += 1;
        current = { paragraph: inserted };
        currentWhere = 'after';
      }
    }

    if (deletes.length > 0) {
      const handles = ids();
      const ops = [];
      for (const paraId of deletes) {
        const handle = handles.get(paraId);
        if (!handle) {
          outcome.missingAnchors.push(paraId);
          continue;
        }
        ops.push({ op: 'deleteParagraph', paragraph: handle });
      }
      if (ops.length > 0) {
        const response = host.execute({ operations: ops });
        const failure = response.results.find((r) => r.status !== 'ok');
        if (failure) {
          throw new Error(`删除段落失败（${failureDetail(failure)}）`);
        }
        outcome.deleted = ops.length;
      }
    }
    return outcome;
  } finally {
    host.dispose();
  }
}
