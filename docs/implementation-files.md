# Implementation file inventory

## Created Document Set confirmation correction 1.9.2

- `mwc-operations/src/webparts/operations/data/JobCreationService.ts`: verify
  actual folder identity after native acknowledgement, independent of URL string
  formatting; add read-only confirmation and guarded recovery eligibility.
- `data/creationModels.ts`, `data/OperationsService.ts`: expose confirmation,
  native acknowledgement and captured default values through existing interfaces.
- `components/CreateJob.tsx`: Check created job, confirmed item ID and separate
  recovery action. The abbreviated paths use `src/webparts/operations/`.
- `preview/entry.tsx`, `tests/creation.test.cjs`, `tests/ui.test.cjs`: interface
  fixture updates, receipt/confirmation/recovery and read-only UI tests.
- `package.json`, `package-lock.json`, `config/package-solution.json`: candidate
  1.9.2 / 1.9.2.0; no dependency changes.
- `docs/development.md` and this inventory: explanation, existing-job manual
  recovery limitations, validation and rollout gate.

## Destination check correction 1.9.1

- `mwc-operations/src/webparts/operations/data/JobCreationService.ts`: read explicit
  folder existence and matching path instead of interpreting HTTP success as a collision.
- `mwc-operations/tests/creation.test.cjs`: realistic absent-folder responses and
  fail-closed regression coverage.
- `mwc-operations/package.json`, `package-lock.json`, `config/package-solution.json`:
  test candidate versions 1.9.1 / 1.9.1.0; dependencies unchanged.
- `docs/development.md` and this file: correction and test-site verification notes.

## Create Job candidate 1.9.0

Modified/added files for this feature (all under `mwc-operations/` unless noted):

- `src/webparts/operations/components/CreateJob.tsx` (new): creation menu, shared
  form, estimate picker, guarded drafts and recovery presentation.
- `components/Home.tsx`: entry point, creation metadata/permission checks,
  shared navigation protection, continuation pause and new-workspace opening.
- `components/FileBrowser.tsx`: verified direct Estimate.url links.
- `components/Operations.module.scss`: menu and responsive creation form styling.
- `data/creationModels.ts` (new): typed constraints, estimates, outcomes/recovery
  and native creation adapter interfaces.
- `data/creationRules.ts` (new): text/choice/currency/path validation, folder names
  and estimate address mapping.
- `data/DocumentSetAdapter.ts` (new): lazy cached native SharePoint JSOM loading
  and DocumentSet.Create, with no generic-folder fallback.
- `data/JobCreationService.ts` (new): metadata, paged estimate search, staged
  verified creation, conditional writes and safe recovery/shortcut validation.
- `data/OperationsService.ts`, `data/models.ts`, `data/defaultConfig.ts`:
  service integration, creation types and optional environment identifiers.
- `environments/mwc.json`, `environments/test.example.json`: estimate sources.
- `preview/entry.tsx`, `preview/creationFixtures.ts` (new): synthetic creation flow.
- `tests/creation.test.cjs` (new), `tests/ui.test.cjs`: service/recovery/native adapter
  tests and creation, search, permission, draft, resizing and shortcut UI tests.
- `package.json`, `package-lock.json`, `config/package-solution.json`: versions
  1.9.0 and 1.9.0.0 only; no dependency changes.
- `docs/development.md` and this inventory: configuration and test-site rollout gate.

The `components/` and `data/` paths above abbreviate
`src/webparts/operations/components/` and `src/webparts/operations/data/`.
The generated package is ignored by Git. Feature changes are not pushed or merged.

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

## Version 1.2.0 update (November 24, 2026)

- `components/Operations.tsx`: retained Home and selected-job overlay orchestration.
- `components/Home.tsx`: normal-click job interception and explicit stale-results refresh.
- `components/useJobNavigation.ts` (new): jobId history, direct links, Back/Forward, and guarded traversal.
- `components/Workspace.tsx`: explicit job ID, embedded presentation, shared surfaces, navigation confirmation, and focus/scroll restoration.
- `components/WorkspaceSession.tsx` (new): draft/save tracking, unload protection, and shared embedded editor/preview surfaces.
- `components/JobHeader.tsx`, `components/NotesPanel.tsx`: retained drafts and embedded editors; standalone presentation preserved.
- `components/FileBrowser.tsx`: shared embedded preview, folder retention after saves, and separate-tab downloads.
- `components/Modal.tsx`: configurable dismissal, page scroll locking, and focus restoration.
- `components/Operations.module.scss`: large desktop overlay, full-screen mobile presentation, and embedded surfaces.
- `preview/entry.tsx`: Home overlays and explicit standalone-page preview routing.
- `tests/ui.test.cjs`: navigation, drafts, saves, preview cleanup, retained Home state, and responsive regressions.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.2.0 / package 1.2.0.0; no dependency additions.
- `docs/development.md`, `docs/implementation-files.md`: release behavior, validation limits, and file inventory.

Component paths above are relative to `mwc-operations/src/webparts/operations/`;
preview, test, package, and config paths are relative to `mwc-operations/`.
All 49 automated tests, TypeScript, lint, and production packaging passed.
Local browser checks verified embedded editing/preview, dirty Back confirmation,
close/Forward behavior, and 390-pixel full-screen read-only presentation.
SharePoint test-page validation remains required before production rollout.
No schemas changed, and no live deployment was performed.

## Version 1.2.1 routing correction (November 24, 2026)

- `Home.tsx`: disable SharePoint router interception for desktop/mobile job links.
- `Workspace.tsx`: preserve the Open full page new-tab behavior through the same supported attribute.
- `tests/ui.test.cjs`: assert that Home job links opt out of the SharePoint router.
- `package.json`, `package-lock.json`, `config/package-solution.json`: 1.2.1 / 1.2.1.0 release metadata.
- `docs/development.md`, `docs/implementation-files.md`: deployment checks and change inventory.

No source schemas or workflow destinations changed. Live SharePoint verification
remains pending.

## Version 1.3.0 update (November 24, 2026)

- `data/OperationsService.ts`, `data/models.ts`: 20-job queries, document classification/permissions/ETags, cached field metadata, dedicated guarded classification save and row refresh.
- `components/common.tsx`: opt-in sequential automatic paging, deduplication and in-place item updates.
- `components/Home.tsx`, `components/Operations.tsx`: first-result placeholders, progressive loading to 100 and workspace pause/resume.
- `components/FileBrowser.tsx`: accessible file-type icons, reordered columns, files-only inline classification, save/error/draft protection and folder-navigation confirmation.
- `components/Workspace.tsx`: read-only/metadata wiring and classification-aware unsaved-change message.
- `components/Operations.module.scss`: scoped placeholders, compact file icons and inline editor layout.
- `preview/entry.tsx`: synthetic classification metadata, editable file permissions and save response.
- `tests/operations.test.cjs`, `tests/ui.test.cjs`: progressive loading, stale responses, pause/resume, classification-only writes, permissions, ETags, folders, metadata constraints, icons, resizing and save failures.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.3.0 / package 1.3.0.0; dependency versions unchanged.
- `docs/development.md`, `docs/implementation-files.md`: behavior, release checks and inventory.

Component/data paths above are relative to `mwc-operations/src/webparts/operations/`;
other app paths are relative to `mwc-operations/`. Live SharePoint validation and
first-result timing remain pending. No schema changes or production rollout.

## Version 1.3.1 PDF preview correction (November 24, 2026)

- `data/OperationsService.ts`: select the verified file GUID, accept SharePoint embed viewer URLs, add PDF GUID fallback and viewer-resolution diagnostics; preserve independent native viewing fallback.
- `data/models.ts`: optional previewMessage on FileActions.
- `components/FileBrowser.tsx`: display resolution/failure explanations and preserve native new-tab file actions.
- `tests/operations.test.cjs`, `tests/ui.test.cjs`: embed allowlist, PDF fallback/GUID validation, diagnostic states, non-PDF behavior and link interception regressions.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.3.1 / package 1.3.1.0; no dependency changes.
- `docs/development.md`, `docs/implementation-files.md`: release behavior and live validation limitations.

No schema change or live deployment. Tenant-specific preview verification remains pending.

## Version 1.3.2 native editing route (November 24, 2026)

- `data/OperationsService.ts`: resolve and cache the actual library view for every preview; construct a native folder/item editing route independently of embedded viewing; remove custom download URL generation.
- `data/models.ts`: replace FileActions.downloadUrl with FileActions.sharePointUrl (internal interface).
- `components/FileBrowser.tsx`: Edit in SharePoint link with native Open in app instructions; remove custom Download action and fallback suggestion.
- `preview/entry.tsx`: synthetic native-edit route fixture.
- `tests/operations.test.cjs`, `tests/ui.test.cjs`: route identity, nested/encoded paths, view caching, new-tab behavior and no custom Download action.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.3.2 / package 1.3.2.0; dependency versions unchanged.
- `docs/development.md`, `docs/implementation-files.md`: verification findings, two-step workflow and live acceptance checks.

No schemas changed. Direct generic app launching was not verified as a supported
public SPFx interface. Native library round-trip validation remains pending.

## Version 1.4.0 PDF app-launch pilot (November 24, 2026)

- `OperationsWebPart.ts`, `OperationsWebPart.manifest.json`: default-off property, property-pane toggle and signed-in launch context; service recreated when pilot setting changes.
- `data/pdfLaunch.ts` (new): typed pilot context, GUID/source validation and encoded OneDrive protocol builder.
- `data/OperationsService.ts`, `data/models.ts`: source-site ID caching, verified PDF eligibility, optional launch URL and prerequisite explanation; existing Office behavior retained.
- `components/FileBrowser.tsx`: prepared user-clicked launch link, Windows/width gating, prerequisites and retained fallback; no download or launch-success inference.
- `tests/operations.test.cjs`, `tests/ui.test.cjs`: default-off/missing metadata, encoded identities and names, source-site caching/cross-site data, Office preservation, link behavior and resizing.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.4.0 / package 1.4.0.0, unchanged dependency versions.
- `docs/development.md`, `docs/implementation-files.md`: test-page enabling instructions, limitations and release gate.

Live Windows/OneDrive launch and save-back checks are pending. No tenant deployment
or production pilot enablement was performed.

## Version 1.4.1 preview controls cleanup (November 24, 2026)

- `components/FileBrowser.tsx`: remove Edit in SharePoint and the two requested instruction paragraphs; update preview fallback text.
- `components/Workspace.tsx`: rename Open full page to Open full page workspace.
- `data/OperationsService.ts`, `data/pdfLaunch.ts`: prerequisite/error messages reference the remaining Open in new tab action.
- `tests/ui.test.cjs`: update action/text assertions and verify the renamed full-page link and retained PDF launcher.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.4.1 / package 1.4.1.0, no dependency changes.
- `docs/development.md`, `docs/implementation-files.md`: release notes and file inventory.

## Version 1.4.2 focus theme (November 24, 2026)

- `components/Operations.module.scss`: shared focus token #363F59 replaces the orange outline; retains accessible white focus in the dark header.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.4.2 / package 1.4.2.0; dependency versions unchanged.
- `docs/development.md`, `docs/implementation-files.md`: release notes and modified-file inventory.

## Version 1.5.0 Status and Document Type badges (November 24, 2026)

- `components/ChoiceBadge.tsx` (new): shared mapped color/icon badges with neutral fallback and full stored labels.
- `components/Home.tsx`: permission-aware inline Status editor, retained drafts, navigation guard, mobile draft display and explicit refresh after save.
- `components/Operations.tsx`: connect the retained Home draft controller to browser navigation protection.
- `components/JobHeader.tsx`, `components/FileBrowser.tsx`: reuse badges for workspace Status and Document Type without expanding editing scope.
- `components/WorkspaceSession.tsx`: reset unload bypass for subsequent dirty sessions after a cancelled/discarded Home transition.
- `components/common.tsx`: protect saved row updates from older duplicate continuation responses until explicit reload.
- `components/Operations.module.scss`: scoped badge palettes, SVG layout and inline Status editor styling.
- `data/models.ts`, `data/OperationsService.ts`: cached Status field metadata and dedicated guarded Status-only save method.
- `preview/entry.tsx`: synthetic status metadata/save support.
- `tests/operations.test.cjs`, `tests/ui.test.cjs`: field-only writes, metadata caching, permissions/conflicts/requiredness, contrast, navigation/drafts, mobile, explicit refresh and duplicate continuation regression.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.5.0 / package 1.5.0.0, no dependency version changes.
- `docs/development.md`, `docs/implementation-files.md`: release behavior, validation limits and inventory.

Local browser checks confirmed badge appearance, Status save/focus restoration,
dirty navigation prompt, workspace badge reuse and Document Type editing. Live
SharePoint test-site validation remains pending. No schemas or live pages changed.

## Version 1.8.3 native Share test candidate (November 25, 2026)

- `components/FileCommands.tsx`: Share command/icon, retained hover/icon work, workspace surface and deferred focus restoration.
- `components/FileShare.tsx` (new): titled iframe, loading, error/retry, explicit failure action, cleanup and Back to job.
- `components/Operations.module.scss`: menu hover/focus/icon layout and sharing frame sizing.
- `data/models.ts`, `data/OperationsService.ts`: sharingDialogUrl contract, parent/file revalidation and configured-source native route; no sharing writes.
- `preview/entry.tsx`: explicit local-preview limitation instead of fake native sharing.
- `tests/operations.test.cjs`, `tests/ui.test.cjs`: source/library/item validation, moved/unrelated items, permissions independence, menu, frame lifecycle, retry and focus regressions.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.8.3 / package 1.8.3.0; dependencies unchanged.
- `docs/development.md`, `docs/implementation-files.md`: candidate release notes, validation limits and modified-file inventory.

Paths above are under `mwc-operations/src/webparts/operations` for components/data,
and `mwc-operations` for preview, tests and version files. Live native-dialog
verification is pending with the user; no production rollout, push or merge.

File-action popup adjustment: FileCommands.tsx selects compact/shared popup sizes; WorkspaceSession.tsx supports opting into native dialogs above the embedded workspace; Operations.module.scss defines responsive action/frame sizes; ui.test.cjs verifies a separate Share dialog retains the workspace and restores focus. Release notes updated in development.md.
Modal.tsx stops cancel-event propagation so Escape closes only the top popup; ui.test.cjs includes the nested Escape regression.

Share preparation optimization: data/OperationsService.ts uses concurrent minimal validation reads; tests/operations.test.cjs verifies concurrency, exactly two requests, selected fields and failure rejection. docs/development.md records performance scope and validation limits.

Rename update: OperationsService.ts parallelizes minimal mutation checks; FileCommands.tsx passes the refreshed file to FileBrowser.tsx, which updates the row in place and presents a dismissible success banner; Operations.module.scss styles the banner. operations.test.cjs/ui.test.cjs cover concurrent checks, conditional writes, no folder reload and notification placement. development.md documents the behavior.

Delete fix: data/OperationsService.ts adds explicit Content-Type to recycleFile; tests/operations.test.cjs asserts the bodyless delete header contract; development.md records the SPHttpClient failure and correction.
Delete empty-response fix: data/OperationsService.ts skips JSON for successful conditional DELETE; tests/operations.test.cjs covers empty success responses and single dispatch; development.md records the correction.

1.8.4 deletion containment: FileCommands.tsx disables Delete with explanation; OperationsService.ts blocks recycleFile before network access; operations.test.cjs and ui.test.cjs assert blocked deletion; package.json/package-lock.json/package-solution.json increment versions; development.md documents the incident and rollout requirement.

## 1.8.5 verified file recycling candidate

- `data/models.ts`: RecycleResult and read-only verifyRecycledFile contract.
- `data/OperationsService.ts`: explicit recycle POST, receipt parsing, read-only entry verification, pending/unknown outcomes; removes legacy DELETE response handling.
- `components/FileCommands.tsx`: re-enabled permission-aware Delete, confirmation, single-submission lock, receipt checking and outcome feedback.
- `components/FileBrowser.tsx`: verified-success notification links to source-site Recycle Bin; retains current-folder refresh behavior.
- `preview/entry.tsx`: synthetic recycle result and verification contract.
- `tests/operations.test.cjs`, `tests/ui.test.cjs`: validation, receipts, unknown outcomes, verification, no destructive DELETE routes, permissions, confirmation, double submission, dismissal and notification checks.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.8.5 / package 1.8.5.0, no dependency changes.
- `docs/development.md`, `docs/implementation-files.md`: behavior, concurrency limitation and manual restore acceptance gate.

Source paths above are under `mwc-operations/src/webparts/operations`; other app
paths are under `mwc-operations`. User live recycling/restoration is pending.

## 1.8.6 layout and editing policy separation

- `data/device.ts` (new): shared phone/tablet/desktop recognition, editing eligibility and restriction explanations.
- `data/rules.ts`, `components/common.tsx`: explicit narrow-layout helpers and device/configuration guard messaging.
- `OperationsWebPart.ts`, `data/OperationsService.ts`: shared policy wired into all service write checks; callback renamed editingBlocked; PDF pilot keeps its independent width restriction.
- `components/Operations.tsx`, `components/Home.tsx`: device-based custom editing, separate layout subscription, shared Status control in cards and rows, reason-specific notices.
- `components/FileBrowser.tsx`, `components/FileCommands.tsx`, `components/JobHeader.tsx`: width helper naming and removal of instructions to widen the window for editing.
- `data/pdfLaunch.ts`: reuses shared mobile-family detection without changing PDF action eligibility.
- `components/Operations.module.scss`: bounded editor/dialog widths and wrapping success feedback for narrow desktops.
- `tests/operations.test.cjs`, `tests/ui.test.cjs`: device matrix, all-write guard integration, read-only mobile/unknown devices, narrow desktop editing/draft/resizing coverage and unchanged PDF width regressions.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.8.6 / package 1.8.6.0, dependencies unchanged.
- `docs/development.md`, `docs/implementation-files.md`: release behavior, validation evidence, test-site and recycling/restoration gates.

Source paths above are under `mwc-operations/src/webparts/operations`; app tests
and version files are under `mwc-operations`. Candidate is not deployed.

## 1.8.7 Drafter badge/editor candidate

- `components/ChoiceBadge.tsx`: icon-free Drafter rendering, red unassigned and common slate assigned palettes.
- `components/Home.tsx`: Drafter after Status in table/cards, one shared field editor, field-specific focus, drafts and navigation guards.
- `components/Operations.module.scss`: assigned Drafter palette and labelled card choice layout.
- `data/models.ts`: ChoiceField metadata with compatible StatusField alias, drafterMetadata/saveJobDrafter service contracts.
- `data/OperationsService.ts`: cached Drafter choices/constraints shared with workspace metadata, guarded Drafter-only conditional save and refreshed job.
- `preview/entry.tsx`: synthetic Drafter metadata/save support without SharePoint writes.
- `tests/operations.test.cjs`, `tests/ui.test.cjs`: field-only saves, metadata, guards/conflicts/clearing, badges/contrast, shared drafts, permissions/devices, resizing and table/card regressions.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.8.7 / package 1.8.7.0, dependency versions unchanged.
- `docs/development.md`, `docs/implementation-files.md`: release behavior, validation evidence and test-site gate.

Source paths above are under `mwc-operations/src/webparts/operations`; app tests,
preview and version files are under `mwc-operations`. Actual SharePoint saves
and test-page validation remain pending with the user.

## 1.8.8 job finder row spacing correction

- `components/Home.tsx`: shared nine-column definitions and named colgroup.
- `components/Operations.module.scss`: all nine column widths, including Directions, assigned by name and totalling 100%.
- `preview/entry.tsx`: first synthetic job reproduces missing number/address/drafter/note.
- `tests/ui.test.cjs`: production CSS Modules regression prevents collapsed columns and verifies missing-address row content.
- `package.json`, `package-lock.json`, `config/package-solution.json`: npm 1.8.8 / package 1.8.8.0, dependencies unchanged.
- `docs/development.md`, `docs/implementation-files.md`: cause, correction and verification evidence.

Source paths are under `mwc-operations/src/webparts/operations`; preview/tests
and version files are under `mwc-operations`. Includes the pending 1.8.7 Drafter
work; SharePoint test-page validation remains pending.
