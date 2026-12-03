import { useSyncExternalStore } from 'react';
import { getLang, subscribeLang, type Lang } from './i18n';

export function useLang(): Lang {
  return useSyncExternalStore(subscribeLang, getLang, getLang);
}
