const fs = require('node:fs');
const path = require('node:path');
const js = require('@eslint/js');
const globals = require('globals');
const html = require('eslint-plugin-html');
const prettier = require('eslint-config-prettier');

const typesDir = path.dirname(require.resolve('@types/google-apps-script/package.json'));

// Server globals (SpreadsheetApp, HtmlService, ...) are read from @types/google-apps-script declarations.
function appsScriptGlobals(dir) {
  const found = {};
  for (const entry of fs.readdirSync(dir, { withFileTypes: true, recursive: true })) {
    if (!entry.isFile() || !entry.name.endsWith('.d.ts')) continue;
    const source = fs.readFileSync(path.join(entry.parentPath, entry.name), 'utf8');
    for (const match of source.matchAll(/^declare (?:var|const) (\w+)/gm)) {
      found[match[1]] = 'readonly';
    }
  }
  return found;
}

const unusedVars = ['error', { vars: 'local', args: 'none', caughtErrors: 'none' }];

module.exports = [
  { ignores: ['node_modules/**'] },
  js.configs.recommended,
  {
    files: ['src/**/*.js'],
    languageOptions: {
      ecmaVersion: 2022,
      sourceType: 'script',
      globals: { ...appsScriptGlobals(typesDir), console: 'readonly' },
    },
    rules: { 'no-unused-vars': unusedVars },
  },
  {
    files: ['src/**/*.html'],
    plugins: { html },
    languageOptions: {
      ecmaVersion: 2017,
      sourceType: 'script',
      globals: { ...globals.browser, $: 'readonly', google: 'readonly' },
    },
    rules: { 'no-unused-vars': unusedVars },
  },
  {
    files: ['eslint.config.js'],
    languageOptions: { sourceType: 'commonjs', globals: globals.node },
  },
  prettier,
];
