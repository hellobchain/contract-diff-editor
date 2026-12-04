export function msg(key, params?) {
  return { key, params };
}

function renderArg(arg, t) {
  return typeof arg === 'object' ? renderMessage(arg, t) : String(arg);
}

/** The translator is passed in so every app instance renders in its own language. */
export function renderMessage(message, t) {
  if ('text' in message) return message.text;
  const params = {};
  for (const [name, value] of Object.entries(message.params ?? {})) {
    params[name] = renderArg(value, t);
  }
  return t(message.key, params);
}
