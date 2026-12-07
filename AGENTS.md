# Resize Charts

Google Sheets Editor Add-on that resizes embedded charts with precision. Apps Script project, deployed with [clasp](https://github.com/google/clasp) 3.x.

## Layout

- `src/` is the clasp `rootDir`; only files in it are pushed. `.claspignore` adds a safety net (node_modules, images, README, configs, dotfiles).
- `src/Code.js`: server code (menu, sidebar, `getCharts`, `resizeCharts`).
- `src/Sidebar.html`, `src/SidebarJavaScript.html`, `src/Stylesheet.html`: sidebar UI, included via templated scriptlets.
- `src/appsscript.json`: manifest (runtime, scopes, logging).
- `images/`, `logo-tight.png`: Marketplace assets, not pushed.

## Identifiers

- Script ID: `1UbB0hgsIZ7_TyQUK-zWWRUINfMVkkBKON5dH6hcKYvdW-2lJtBP7wZuJ`
- GCP project: `resize-charts` (number `10131240662`)
- Test sheet: https://docs.google.com/spreadsheets/d/1-qaBAp5yKqAjF6TLK58KoeWzykFXWtPcxSH8xIxAda8/edit

## Setup

```sh
nvm use            # Node version from .nvmrc
npm install
npx clasp login    # once per machine
```

## Dev loop

1. Edit files in `src/`.
2. `npm run check` (ESLint + Prettier check). `npm run format` fixes formatting.
3. `npm run push` uploads `src/` to the script's HEAD. This changes the HEAD code for everyone testing, but not the published add-on.
4. In the Apps Script editor (`npm run open`): Deploy > Test deployments > Editor Add-on, choose the test sheet above, and open it.
5. In the sheet: Extensions > Resize Charts > Show Sidebar, and exercise the change.

## Release

1. Merge to `main` and `npm run push` from `main`.
2. `npm run version -- "short description"` creates an immutable script version; note its number. Never run bare `npm version`: it bumps package.json and also fires the `version` script as a lifecycle hook.
3. Google Cloud console (project `resize-charts`) > Google Workspace Marketplace SDK > App Configuration: set the Sheets add-on script version to the new number and save.
4. Verify the installed add-on on a fresh sheet.

## Errors and logs

- Apps Script editor > Executions shows every run, including failures and `console.*` output.
- `npm run logs` (`clasp logs`) tails Cloud Logging for project `resize-charts`; it needs `projectId` in `.clasp.json`.
- The manifest sets `exceptionLogging: STACKDRIVER`.

## Rules

- V8 runtime only (`"runtimeVersion": "V8"`). Do not add Rhino workarounds.
- OAuth scopes are intentionally minimal: `spreadsheets.currentonly` and `script.container.ui`. Adding or widening a scope triggers Google OAuth re-verification of the Marketplace listing; avoid it, and call it out explicitly in the PR if unavoidable.
- Keep the `@OnlyCurrentDoc` annotation in `src/Code.js`.
- Functions ending in `_` are private and not callable from the client via `google.script.run`.
- Client code in `SidebarJavaScript.html` uses jQuery from the Google CDN and talks to the server only through `google.script.run`.
- Server errors thrown from `resizeCharts`/`getCharts` are shown to users verbatim in the sidebar; keep messages user-friendly.
- Comments: single-line only; put rationale in commit messages or PR descriptions.
- Never run `clasp push`, `clasp version`, or change Marketplace configuration as part of automated work unless explicitly asked.
