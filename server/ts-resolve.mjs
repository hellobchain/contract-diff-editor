// Lets Node run the TypeScript sources directly: the app imports are extensionless,
// which plain ESM resolution rejects.
import { register } from 'node:module';

register('./ts-hooks.mjs', import.meta.url);
