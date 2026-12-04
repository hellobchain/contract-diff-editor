import { t, type I18nKey } from './i18n';

export type MessageArg = string | number | MessageSpec;

export interface MessageSpec {
  key: I18nKey;
  params?: Record<string, MessageArg>;
}

export type StatusMessage = MessageSpec | { text: string };

export function msg(key: I18nKey, params?: Record<string, MessageArg>): MessageSpec {
  return { key, params };
}

function renderArg(arg: MessageArg): string {
  return typeof arg === 'object' ? renderMessage(arg) : String(arg);
}

export function renderMessage(message: StatusMessage): string {
  if ('text' in message) return message.text;
  const params: Record<string, string | number> = {};
  for (const [name, value] of Object.entries(message.params ?? {})) {
    params[name] = renderArg(value);
  }
  return t(message.key, params);
}
