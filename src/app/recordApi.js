function base64ToArrayBuffer(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes.buffer;
}

export function createRecordApi() {
  const create = async (left, right) => {
    const form = new FormData();
    form.append('left', left, left.name);
    form.append('right', right, right.name);
    const response = await fetch('/api/records', { method: 'POST', body: form });
    if (!response.ok) {
      let message = `HTTP ${response.status}`;
      try {
        const body = (await response.json()) as { error? };
        if (body.error) message = body.error;
      } catch {
        // Keep the status fallback.
      }
      throw new Error(message);
    }
    return (await response.json());
  };

  const list = async () => {
    const response = await fetch('/api/records');
    if (!response.ok) return [];
    return (await response.json());
  };

  const load = async (id) => {
    const response = await fetch(`/api/records/${id}`);
    if (!response.ok) return null;
    const data = (await response.json()) as {
      left;
      right;
    };
    return {
      left: { name: data.left.name, bytes: base64ToArrayBuffer(data.left.bytes) },
      right: { name: data.right.name, bytes: base64ToArrayBuffer(data.right.bytes) },
    };
  };

  const remove = async (id) => {
    await fetch(`/api/records/${id}`, { method: 'DELETE' });
  };

  return { create, list, load, remove };
}