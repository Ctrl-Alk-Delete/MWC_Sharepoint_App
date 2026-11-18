# Implementation file inventory

This release adds the SPFx application, environment examples, tests, local preview,
CI validation, and deployment guidance. Existing SharePoint schemas and exporters
are unchanged. No live SharePoint site was modified.

Modified existing file: `README.md` — links to the application and deployment guide.

Added files:

- `.github/workflows/spfx.yml`
- `.gitignore`
- `docs/development.md`
- `mwc-operations/.gitignore`
- `mwc-operations/.npmignore`
- `mwc-operations/.nvmrc`
- `mwc-operations/.vscode/launch.json`
- `mwc-operations/.vscode/settings.json`
- `mwc-operations/.yo-rc.json`
- `mwc-operations/README.md`
- `mwc-operations/config/config.json`
- `mwc-operations/config/deploy-azure-storage.json`
- `mwc-operations/config/package-solution.json`
- `mwc-operations/config/rig.json`
- `mwc-operations/config/sass.json`
- `mwc-operations/config/serve.json`
- `mwc-operations/config/typescript.json`
- `mwc-operations/config/write-manifests.json`
- `mwc-operations/environments/mwc.json`
- `mwc-operations/environments/test.example.json`
- `mwc-operations/eslint.config.js`
- `mwc-operations/package-lock.json`
- `mwc-operations/package.json`
- `mwc-operations/preview/entry.tsx`
- `mwc-operations/preview/loader.cjs`
- `mwc-operations/preview/server.cjs`
- `mwc-operations/src/webparts/operations/OperationsWebPart.manifest.json`
- `mwc-operations/src/webparts/operations/OperationsWebPart.ts`
- `mwc-operations/src/webparts/operations/assets/welcome-dark.png`
- `mwc-operations/src/webparts/operations/assets/welcome-light.png`
- `mwc-operations/src/webparts/operations/components/FileBrowser.tsx`
- `mwc-operations/src/webparts/operations/components/Home.tsx`
- `mwc-operations/src/webparts/operations/components/IOperationsProps.ts`
- `mwc-operations/src/webparts/operations/components/NotesPanel.tsx`
- `mwc-operations/src/webparts/operations/components/Operations.module.scss`
- `mwc-operations/src/webparts/operations/components/Operations.tsx`
- `mwc-operations/src/webparts/operations/components/Workspace.tsx`
- `mwc-operations/src/webparts/operations/components/common.tsx`
- `mwc-operations/src/webparts/operations/data/OperationsService.ts`
- `mwc-operations/src/webparts/operations/data/defaultConfig.ts`
- `mwc-operations/src/webparts/operations/data/models.ts`
- `mwc-operations/src/webparts/operations/data/rules.ts`
- `mwc-operations/src/webparts/operations/loc/en-us.js`
- `mwc-operations/src/webparts/operations/loc/mystrings.d.ts`
- `mwc-operations/teams/d80dcca7-20c9-4477-8501-f11cdab2f2ae_color.png`
- `mwc-operations/teams/d80dcca7-20c9-4477-8501-f11cdab2f2ae_outline.png`
- `mwc-operations/tests/operations.test.cjs`
- `mwc-operations/tests/ui.test.cjs`
- `mwc-operations/tsconfig.json`

This inventory is also an added documentation file: `docs/implementation-files.md`.

## Version 1.1.0 update (November 18, 2026)

- `docs/development.md`: release behavior, full-width hosting, preview limits, and live-site acceptance checks.
- `mwc-operations/config/package-solution.json`: package/feature version 1.1.0.0 and solution descriptions.
- `mwc-operations/package.json`, `mwc-operations/package-lock.json`: npm version 1.1.0; no new dependencies.
- `mwc-operations/src/webparts/operations/OperationsWebPart.manifest.json`: supported full-width hosting.
- `mwc-operations/src/webparts/operations/components/Home.tsx`: compact navigation, eight-column table, mobile cards, note expansion, directions.
- `mwc-operations/src/webparts/operations/components/Workspace.tsx`: consolidated header composition and prominent Home navigation; separate Overview removed.
- `mwc-operations/src/webparts/operations/components/JobHeader.tsx` (new): header details/address and desktop editor side panel.
- `mwc-operations/src/webparts/operations/components/JobPresentation.tsx` (new): reusable note excerpts and labelled Directions controls.
- `mwc-operations/src/webparts/operations/components/Modal.tsx` (new): native modal dialogs, Escape handling, and focus restoration.
- `mwc-operations/src/webparts/operations/components/FileBrowser.tsx`: bounded breadcrumbs, preview dialog, explicit file actions and fallback.
- `mwc-operations/src/webparts/operations/components/common.tsx`: continuation retry without resetting loaded rows.
- `mwc-operations/src/webparts/operations/components/Operations.module.scss`: scoped primary palette, full-width layout, cards, header, breadcrumbs and dialogs.
- `mwc-operations/src/webparts/operations/data/models.ts`: job presentation fields and file-action service interface.
- `mwc-operations/src/webparts/operations/data/rules.ts`: semantic paging-resource identity, document boundaries, address and Office-app URLs, name fallback.
- `mwc-operations/src/webparts/operations/data/OperationsService.ts`: 100-record sorted jobs, shared paging fix, verified files and SharePoint-provided viewer/default-view URLs.
- `mwc-operations/preview/entry.tsx`, `mwc-operations/preview/server.cjs`: synthetic classifications/addresses and local preview PDF fixture.
- `mwc-operations/tests/operations.test.cjs`, `mwc-operations/tests/ui.test.cjs`: regression tests for paging, containment, views, layout, dialogs, draft retention and contrast.
- `docs/implementation-files.md`: this inventory update.

The internal `OperationsData.documents` signature now takes the selected Job as
well as its folder path; all production and preview callers were updated. Page
configuration, stored SharePoint fields, permissions and schemas are unchanged.
No live deployment was performed.
