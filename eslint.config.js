'use strict';

const js = require('@eslint/js');
const n = require('eslint-plugin-n');
const importX = require('eslint-plugin-import-x');
const prettier = require('eslint-config-prettier');
const stylistic = require('@stylistic/eslint-plugin');
const globals = require('globals');

// eslint-config-airbnb-base does not support ESLint 9 or later; the rules below keep the
// parts of it this code relied on, next to the rules of the former .eslintrc files.
// Formatting: `prettier --write` (.prettierrc), then `eslint --fix`, whose @stylistic rules
// at the end of this list keep the places where this code departs from prettier's output.
module.exports = [
  {
    ignores: ['build/', 'dist/', 'out/', 'spec/manual/public/', 'spec/out/'],
  },
  js.configs.recommended,
  n.configs['flat/recommended-script'],
  importX.flatConfigs.recommended,
  {
    linterOptions: {
      // many directives name rules of the former config; ESLint 6 did not report unused ones
      reportUnusedDisableDirectives: 'off',
    },
    languageOptions: {
      ecmaVersion: 'latest',
      sourceType: 'commonjs',
      globals: {
        ...globals.node,
        ...globals.mocha,
      },
    },
    rules: {
      // from eslint-config-airbnb-base
      'consistent-return': 'error',
      'dot-notation': 'error',
      eqeqeq: ['error', 'always', {null: 'ignore'}],
      'import-x/extensions': ['error', 'ignorePackages', {js: 'never'}],
      'import-x/no-dynamic-require': 'error',
      'no-else-return': ['error', {allowElseIf: false}],
      'no-lonely-if': 'error',
      'no-new': 'error',
      'no-shadow': 'error',
      'no-throw-literal': 'error',
      'no-useless-concat': 'error',
      'no-useless-return': 'error',
      'no-var': 'error',
      'object-shorthand': ['error', 'always', {ignoreConstructors: false, avoidQuotes: true}],
      'prefer-arrow-callback': ['error', {allowNamedFunctions: false, allowUnboundThis: true}],
      'prefer-const': ['error', {destructuring: 'any', ignoreReadBeforeAssign: true}],
      'prefer-template': 'error',
      radix: 'error',

      // from the former .eslintrc
      'no-console': ['error', {allow: ['warn']}],
      'no-restricted-syntax': ['error', 'ForInStatement', 'LabeledStatement', 'WithStatement'],
      'no-unused-vars': ['error', {vars: 'all', args: 'none', ignoreRestSiblings: true, caughtErrors: 'none'}],
      'no-use-before-define': ['error', {variables: false, classes: false, functions: false}],
      'n/process-exit-as-throw': 'off',
      'no-prototype-builtins': 'off',
      'prefer-destructuring': ['warn', {array: false, object: true}],
    },
  },
  {
    files: ['spec/**/*.js'],
    languageOptions: {
      globals: {
        verquire: 'readonly',
        expect: 'readonly',
      },
    },
    rules: {
      'no-new': 'off',
      'no-sparse-arrays': 'off',
    },
  },
  {
    files: ['spec/browser/**/*.js'],
    languageOptions: {
      globals: {
        ...globals.browser,
        ...globals.jasmine,
      },
    },
  },
  {
    files: ['test/**/*.js'],
    rules: {
      'no-new': 'off',
      'no-console': 'off',
    },
  },
  {
    files: ['**/*.mjs'],
    languageOptions: {sourceType: 'module'},
    rules: {'import-x/extensions': 'off'},
  },
  {
    // these import from dist/, which only exists after a build
    files: ['excel.browser.mjs', 'spec/utils/verquire.js'],
    rules: {
      'import-x/extensions': 'off',
      'import-x/no-unresolved': 'off',
      'n/no-missing-import': 'off',
      'n/no-missing-require': 'off',
    },
  },
  prettier,
  {
    plugins: {'@stylistic': stylistic},
    rules: {
      '@stylistic/comma-dangle': [
        'error',
        {
          arrays: 'always-multiline',
          objects: 'always-multiline',
          imports: 'always-multiline',
          exports: 'always-multiline',
          functions: 'never',
        },
      ],
      '@stylistic/max-len': ['error', {code: 120, ignoreComments: true, ignoreStrings: true}],
      '@stylistic/quotes': ['error', 'single', {avoidEscape: false}],
      '@stylistic/space-before-function-paren': [
        'error',
        {anonymous: 'never', named: 'never', asyncArrow: 'always'},
      ],
    },
  },
  {
    files: ['spec/**/*.js', 'test/**/*.js'],
    rules: {
      '@stylistic/max-len': 'off',
    },
  },
];
