import type { I18n } from '../i18n';
import type { AppHooks } from './hooks';
import type { AppRuntime, AppState } from './state';

/** Everything a module needs to work on one app instance. */
export interface AppContext {
  state: AppState;
  runtime: AppRuntime;
  i18n: I18n;
  hooks: AppHooks;
  subscribe(listener: () => void): () => void;
  notify(): void;
}
