export interface RecordMeta {
  id: string;
  leftName: string;
  rightName: string;
  createdAt: string;
  similarity: { ratio: number } | null;
  stats: { modified: number; added: number; deleted: number; formatted: number; total: number } | null;
}

export interface LoadedRecord {
  left: { name: string; bytes: ArrayBuffer };
  right: { name: string; bytes: ArrayBuffer };
}

export interface RecordApi {
  create(left: File, right: File): Promise<RecordMeta>;
  list(): Promise<RecordMeta[]>;
  load(id: string): Promise<LoadedRecord | null>;
  remove(id: string): Promise<void>;
}

function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
}

export function createRecordApi(): RecordApi {
  const create = async (left: File, right: File): Promise<RecordMeta> => {
    const form = new FormData();
    form.append('left', left, left.name);
    form.append('right', right, right.name);
    const response = await fetch('/api/records', { method: 'POST', body: form });
    if (!response.ok) {
      let message = `HTTP ${response.status}`;
      try {
        const body = (await response.json()) as { error?: string };
        if (body.error) message = body.error;
      } catch {
        // Keep the status fallback.
      }
      throw new Error(message);
    }
    return (await response.json()) as RecordMeta;
  };

  const list = async (): Promise<RecordMeta[]> => {
    const response = await fetch('/api/records');
    if (!response.ok) return [];
    return (await response.json()) as RecordMeta[];
  };

  const load = async (id: string): Promise<LoadedRecord | null> => {
    const response = await fetch(`/api/records/${id}`);
    if (!response.ok) return null;
    const data = (await response.json()) as {
      left: { name: string; bytes: string };
      right: { name: string; bytes: string };
    };
    return {
      left: { name: data.left.name, bytes: base64ToArrayBuffer(data.left.bytes) },
      right: { name: data.right.name, bytes: base64ToArrayBuffer(data.right.bytes) },
    };
  };

  const remove = async (id: string): Promise<void> => {
    await fetch(`/api/records/${id}`, { method: 'DELETE' });
  };

  return { create, list, load, remove };
}