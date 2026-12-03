import { onScopeDispose, ref, type Ref } from 'vue';
import { getLang, subscribeLang, type Lang } from './i18n';

export function useLang(): Ref<Lang> {
  const lang = ref(getLang());
  const unsubscribe = subscribeLang(() => {
    lang.value = getLang();
  });
  onScopeDispose(unsubscribe);
  return lang;
}
