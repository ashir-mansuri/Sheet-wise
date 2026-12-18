import cloudflare from '@cloudflare/oxlint-config';
import { defineConfig } from 'oxlint';

export default defineConfig({
  extends: [cloudflare],
  env: cloudflare.env,
  ignorePatterns: cloudflare.ignorePatterns,
  rules: {
    // Off for now: the existing code breaks these rules. The number is how
    // many places it found when the checker was added (December 2026).
    // To tidy one up, delete its line, run `npm run lint` and fix what it reports.
    'curly': 'off', // 1130
    'unicorn/numeric-separators-style': 'off', // 197
    '@nkzw/no-instanceof': 'off', // 56
    'unicorn/prefer-string-replace-all': 'off', // 51
    'unicorn/prefer-string-raw': 'off', // 36
    'typescript/no-floating-promises': 'off', // 15
    'unicorn/consistent-function-scoping': 'off', // 14
    'no-unused-vars': 'off', // 8
    'unicorn/catch-error-name': 'off', // 8
    'import/no-namespace': 'off', // 5
    'quality/no-array-filter-map': 'off', // 5
    'no-console': 'off', // 4
    'quality/no-conditional-empty-object-spread': 'off', // 4
    'unicorn/no-useless-spread': 'off', // 4
    'unicorn/prefer-at': 'off', // 4
    'no-promise-executor-return': 'off', // 3
    'no-useless-escape': 'off', // 3
    'prefer-const': 'off', // 3
    'typescript/no-misused-spread': 'off', // 3
    'typescript/require-array-sort-compare': 'off', // 3
    'unicorn/no-hex-escape': 'off', // 2
    'unicorn/prefer-string-slice': 'off', // 2
    'unicorn/prefer-structured-clone': 'off', // 2
    'no-control-regex': 'off', // 1
    'typescript/no-unsafe-unary-minus': 'off', // 1
    'unicorn/prefer-number-properties': 'off', // 1
    'unicorn/prefer-optional-catch-binding': 'off', // 1
    'unicorn/prefer-set-has': 'off', // 1
  },
});
