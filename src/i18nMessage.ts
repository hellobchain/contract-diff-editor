import type { I18nKey, Translate } from './i18n';

export type MessageArg = string | number | MessageSpec;

export interface MessageSpec {
  key: I18nKey;
  params?: Record<string, MessageArg>;
}

export type StatusMessage = MessageSpec | { text: string };

export function msg(key: I18nKey, params?: Record<string, MessageArg>): MessageSpec {
  return { key, params };
}

function renderArg(arg: MessageArg, t: Translate): string {
  return typeof arg === 'object' ? renderMessage(arg, t) : String(arg);
}

/** The translator is passed in so every app instance renders in its own language. */
export function renderMessage(message: StatusMessage, t: Translate): string {
  if ('text' in message) return message.text;
  const params: Record<string, string | number> = {};
  for (const [name, value] of Object.entries(message.params ?? {})) {
    params[name] = renderArg(value, t);
  }
  return t(message.key, params);
}
