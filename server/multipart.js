import { Buffer } from 'node:buffer';

export class MultipartError extends Error {}

function headerValue(headers, name) {
  for (const line of headers.split('\r\n')) {
    const index = line.indexOf(':');
    if (index < 0) continue;
    if (line.slice(0, index).trim().toLowerCase() !== name) continue;
    return line.slice(index + 1).trim();
  }
  return null;
}

function paramValue(header, name) {
  const match = new RegExp(`${name}\\s*=\\s*(?:"([^"]*)"|([^;]+))`, 'i').exec(header);
  if (!match) return null;
  const raw = match[1] ?? match[2] ?? '';
  return raw.trim() || null;
}

/** Prefers RFC 5987 `filename*` so non-ASCII names survive the round trip. */
function fileNameOf(disposition) {
  const extended = /filename\*\s*=\s*([^;]+)/i.exec(disposition);
  if (extended) {
    const value = extended[1].trim();
    const encoded = value.includes("''") ? value.slice(value.indexOf("''") + 2) : value;
    try {
      return decodeURIComponent(encoded) || null;
    } catch {
      // Fall back to the plain filename parameter.
    }
  }
  return paramValue(disposition, 'filename');
}

function buildPart(headers, data) {
  const disposition = headerValue(headers, 'content-disposition') ?? '';
  const name = paramValue(disposition, 'name');
  if (!name) throw new MultipartError('multipart 字段缺少 name');
  return {
    name,
    fileName: fileNameOf(disposition),
    contentType: headerValue(headers, 'content-type'),
    data,
  };
}

/**
 * Minimal `multipart/form-data` reader for the two-file upload: it walks the byte
 * delimiters, so binary payloads are never decoded.
 */
const MAX_PARTS = 16;

export function parseMultipart(body, contentType) {
  const boundaryMatch = /boundary\s*=\s*(?:"([^"]+)"|([^;]+))/i.exec(contentType);
  const boundary = boundaryMatch ? (boundaryMatch[1] ?? boundaryMatch[2] ?? '').trim() : '';
  if (!boundary) throw new MultipartError('缺少 multipart boundary');

  const delimiter = Buffer.from(`--${boundary}`);
  const parts = [];
  let cursor = body.indexOf(delimiter);
  if (cursor < 0) throw new MultipartError('请求体不是合法的 multipart/form-data');

  while (cursor >= 0) {
    if (parts.length >= MAX_PARTS) {
      throw new MultipartError(`multipart 字段数量超限（最多 ${MAX_PARTS}）`);
    }
    const afterDelimiter = cursor + delimiter.length;
    if (body.subarray(afterDelimiter, afterDelimiter + 2).toString('latin1') === '--') break;
    const headerStart = afterDelimiter + 2;
    const headerEnd = body.indexOf('\r\n\r\n', headerStart);
    if (headerEnd < 0) break;
    const dataStart = headerEnd + 4;
    const next = body.indexOf(delimiter, dataStart);
    if (next < 0) break;
    const dataEnd = next - 2 >= dataStart ? next - 2 : dataStart;
    parts.push(
      buildPart(
        body.subarray(headerStart, headerEnd).toString('utf8'),
        body.subarray(dataStart, dataEnd),
      ),
    );
    cursor = next;
  }

  return parts;
}
