/**
 * ESLint flat config (ESLint >= 9). Deliberately permissive: this repo is large, so the goal is
 * to catch real defects (undefined names, unused bindings, accidental assignment in conditions)
 * rather than enforce a strict style. Formatting is delegated to Prettier (`.prettierrc.json`).
 */
import js from '@eslint/js';
import globals from 'globals';

export default [
  {
    ignores: [
      'node_modules/**',
      'dist/**',
      'dist-lib/**',
      'docs/**',
      'tasks/**',
      'coverage/**',
      '.trae/**',
      '*.config.mjs',
      'e2e/**',
    ],
  },
  js.configs.recommended,
  {
    files: ['**/*.{js,mjs}'],
    languageOptions: {
      ecmaVersion: 'latest',
      sourceType: 'module',
      globals: {
        ...globals.browser,
        ...globals.node,
      },
    },
    rules: {
      'no-unused-vars': [
        'warn',
        { argsIgnorePattern: '^_', varsIgnorePattern: '^_', caughtErrorsIgnorePattern: '^_' },
      ],
      'no-undef': 'error',
      'no-console': 'off',
    },
  },
];
