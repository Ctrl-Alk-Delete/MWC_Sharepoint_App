# Operations web part development and deployment

## Project and toolchain

The generated SPFx application is in `mwc-operations/`. The repository's existing
schema exporters and reviewed schema remain separate. Work on a feature branch;
do not push to main or merge without approval.

Pinned baseline: Node **26.13.1**, npm **11.20.0**, SPFx generator/runtime/build rig
**1.24.1**, React/React DOM **18.3.1**, TypeScript **5.8.3**, Heft **1.3.2**.
The application `.nvmrc`, `package.json`, and `package-lock.json` record the versions.
Use `npm ci`, not independent upgrades of React, TypeScript, or SPFx packages.
See Microsoft's [compatibility matrix](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/compatibility)
and [Heft setup guide](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-development-environment).

From a terminal using the pinned Node version:

```powershell
cd mwc-operations
npm ci
npm test
npm run build
npm run typecheck
npm run lint
```

The production package is `mwc-operations/sharepoint/solution/mwc-operations.sppkg`.
Build outputs and local tooling are ignored by Git. GitHub Actions runs the same
checks and uploads the package with a SHA-256 checksum; deployment is manual.

For the workspace-local Node runtime downloaded during initial implementation,
temporarily add `.tools/node-v26.13.1-win-x64` to your terminal PATH. That ignored
directory is a local convenience, not required source or a global installation.

## Local preview

```powershell
npm run build
npm run preview
```

Open `http://127.0.0.1:4173`. This uses the actual React components with synthetic,
in-memory data. It makes no SharePoint requests. Follow a job link to preview the
workspace. Native SharePoint links display a preview notice rather than navigating.
Edits disappear when the server/page restarts. The preview entry is not included
in the production bundle and does not replace authenticated integration testing.

## Environment configuration

The web part exposes **Page mode**, **Enable desktop editing**, and **Environment
configuration (JSON)** in its property pane. Editing defaults to disabled.

`mwc-operations/environments/mwc.json` contains production IDs and native-view URLs
from the reviewed export. Copy `test.example.json` and replace every test-site
GUID/content-type placeholder and every URL/path before enabling editing. Do not
point a writable test page at the production libraries/lists. A separate page
alone does not isolate data.

Both web part instances must use the same environment JSON. Configure:

- `siteUrl`: absolute HTTPS URL of the data web, without trailing slash.
- `jobsListId`, `notesListId`: list/library GUIDs in that environment.
- `jobsRoot`: decoded server-relative library root, without trailing slash.
- `jobContentTypeId`: the environment's Job Folder Document Set content type ID.
- `homePageUrl`, `workspacePageUrl`: URLs for the two modern pages.
- `workflowLinks`, `referenceLinks`: labelled native-view links. The three
  job-associated workflow links use `jobField: "JobNumber"`; Estimates does not.

Data and links must remain on the configured SharePoint tenant. Configuration is
explicit; there is no fallback from a failed test source to a production source.
Changing environment JSON remounts the UI and discards drafts, so configure pages
before users start editing.

## Prepare a test site

Use a separate same-tenant site (suggested URL `/sites/MWC-App-Test`). The person
creating it must have the appropriate SharePoint administrative permissions.

1. Recreate the two Document Set content types and source schemas. Preserve the
   internal column names in the export; test lists will have different GUIDs.
   Populate the sources with synthetic or approved test records, not an assumed
   production copy. No automated schema migration is included.
2. Create several **top-level** Job Folder Document Sets, including a blank
   status, `0 Recurring`, and `5 Complete`. Add files and a nested folder.
3. Include `00127` as a job number, a blank job number, and a duplicate parent
   job number. Only one valid parent may own a given number. Documents may share
   their parent's number. Validate uniqueness as an administrator too: checks in
   the web part can see only records accessible to the signed-in user.
4. Add related notes, including a hidden note, and records in the three linked
   workflow lists. Preserve exact job-number text in each source.
5. Index frequently filtered fields before large-list testing: job number and job
   name in the library, `JobNumber` in Notes and the three related lists. The
   home query also restricts the parent directory and content type. Test real
   volumes because paging alone cannot prevent list-view-threshold errors.
   If a query fails at scale, revise the indexing/query design before rollout;
   do not download the entire source as a workaround.
6. Check that both Status and Drafter choices match the intended workflows.
   Those choices are read from the actual library, not hard-coded in forms.

## Install the package and create pages

A SharePoint administrator must enable a **site collection app catalog** for the
test site, or provide the tenant app catalog with site-specific installation.
The package includes client-side assets and requests no additional Graph/API
permissions. Existing SharePoint permissions still control all data operations.

1. Upload the production-built `.sppkg` to the approved test app catalog and deploy
   it there. Install **mwc-operations-client-side-solution** in the test site.
2. Create a modern page named `Operations-Home.aspx`, using a single-column
   section. Add **Operations** and choose **Operations Home** mode. Paste the
   completed test environment JSON. Keep editing off initially.
3. Create `Job-Workspace.aspx` similarly and choose **Job Workspace** mode. Paste
   exactly the same JSON. Do not make either page the site's home page.
4. Publish the two test pages for testers. Confirm the job finder and documents
   read from the test library; verify the native links also target the test site.
5. Enable desktop editing on the workspace instance only after checking those
   sources. Open a job from Home; direct workspace links use `?jobId=<item ID>`.

For development debugging, set `config/serve.json` to a real modern test page and
use the SPFx development toolbar/debug workflow. Do not use a production page for
editing experiments. The generated `{tenantDomain}` placeholder must be replaced
before using `npm start`. See [modern-page debugging](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/debug-modern-pages).

## Acceptance checks

- Home initially shows non-complete top-level job sets, including blank/recurring
  statuses. Include completed jobs adds `5 Complete`; documents never become jobs.
- Exact job-number search retains leading zeros. Job-name search is prefix based.
  Verify Load more with more than 100 jobs and more than 30 related notes.
- Selecting a job opens Documents immediately. Verify 50+ files, nested folder
  navigation, an empty folder, and open-file/Document Set links.
- The header Edit job side panel lets desktop editors save only Job Name, Job Status, Drafter, Installation Date,
  and job-level Note. Verify a date change and unchanged date around DST boundaries
  against the site's regional settings. Job Number cannot be edited.
- Add/edit a note, its resolution, and its Hide flag. Hidden notes stay out of the
  default display. Job Number is supplied automatically; no delete is offered.
- Blank/duplicate parent numbers block associated-note edits. Job detail editing
  remains independent. No Contact/Specification/Order custom editing is included.
- Two users open the same record: the second stale save must report a conflict
  and retain its draft. Missing permissions, throttling, and network errors must
  not silently overwrite data or automatically repeat creates. For an interrupted
  create, check current notes before retrying; SharePoint may already have saved it.
- Read-only users see no write controls. Test list permissions and a uniquely
  secured item. A signed-in user's inability to see another duplicate parent
  cannot establish global uniqueness; prevent duplicate parent numbers operationally.
- At viewport widths **≤1,024 CSS px**, forms are disabled and save controls are
  absent; drafts survive resizing above the breakpoint. Also test an initial
  mobile visit, keyboard navigation, phone portrait, tablet, and a narrow desktop.
- Native SharePoint links remain available on mobile and may allow editing there.
  This is an interface policy, not device-based authorization.
- Verify all workflow/reference links, job-number filters, malformed/missing
  `jobId`, browser Back, missing records, and permission-denied states.

## Production rollout and rollback

After test acceptance and explicit production approval, upload the **same tested
package** to MWC's approved catalog and install/update it. Create the two MWC pages
using `environments/mwc.json`, verify links and read behavior, then enable desktop
editing. Do not replace the site's current home page. Record package checksum,
version, approver, deployment time, and acceptance evidence.

Keep the prior approved package/configuration before future upgrades. Roll back
through the app catalog's approved version process; package rollback does not
undo user edits. For an immediate pause, disable desktop editing on the workspace
web part or remove the new navigation entry. Monitor reported save/query failures
and browser network responses during the pilot. No external telemetry service is
added in this release.

## Version 1.1.0 layout and navigation update

The web part now uses a scoped light palette based on `#363F59`; the surrounding
SharePoint site's theme is unchanged. The application width cap is removed and
`supportsFullBleed` is enabled. Place it in a supported full-width section or
single-part app page to use the available width. A normal narrow SharePoint column
still constrains its content. No SharePoint DOM/CSS overrides are included.

Home uses compact workflow/reference navigation above an eight-column job table.
The table requests 100 jobs per batch and sorts in SharePoint by Status, Job Number,
then Item ID. Quartz, Tax, In-Walls, job-level Note, and Directions replace the
Installation Date column. Narrow layouts use job cards. Missing job names fall
back to the Document Set folder name; name-prefix search also checks that fallback
when the dedicated name is blank. Long notes have a two-line expandable excerpt.
Directions requires a street and either a city or ZIP code and opens Google Maps
in a new tab. No device location is collected by the web part.

The Workspace header contains identity, address, classification, drafter,
installation date, and job-level Note. Its desktop Edit job button opens a modal
side panel; Close keeps the in-memory draft, Discard clears it, and navigating
away loses it. Field scope, permissions, and ETag conflict detection are unchanged.
Only the separate Notes records are displayed in Job Notes.

Breadcrumbs are bounded to the current job's Document Set. The data service also
checks every returned document path and verifies the selected file's current
record before resolving viewing actions. Supported filename characters are encoded
as path data, not URL fragments.

Clicking a filename or Actions opens the preview dialog. SharePoint's documented
`getWOPIFrameUrl(0)` read-only operation supplies a viewer URL where available;
although this operation uses POST, it does **not** modify file contents. Raster
images use image preview. No Microsoft Graph permissions, file converters, or
third-party viewers are added. If embedding is unsupported, blocked, or not
rendering, use the explicit alternatives. The SharePoint fallback uses the
library's actual DefaultViewUrl rather than guessing a view filename.

Download is an explicit action. Open in app is offered for supported Word, Excel,
and PowerPoint extensions using `ofv` (view mode), and requires a device-installed
handler. There is no promise of arbitrary PDF/CAD default-app launching. Browser
and native SharePoint/app actions retain their own platform behavior.

Pagination now recognizes equivalent item-resource paths (case, encoded quotes,
GUID selector forms), checks the same web/list identity, and preserves continuation
query strings. Failed Load more retains rows and retries the same continuation.
It does not restart the search or fetch an entire source as a fallback.

For the test deployment, also verify:

- Actual tenant continuation URLs with at least 101 matching jobs; equivalent
  representations are covered locally, but no live continuation was captured here.
- Global ordering and acceptable query performance. Status was **not indexed** in
  the reviewed export. An administrator should assess indexing before large-list
  rollout; this release does not change the schema or create indexes.
- Real PDF/Office renderers and tenant embedding policies. The local synthetic PDF
  harness and mocked WOPI responses do not prove tenant-specific embedding support.
- Keyboard focus containment/Escape/return in both dialogs, wide desktop, 1,024px
  breakpoint, phone, long notes, missing addresses, and nested folders.
- The app-catalog package version is **1.1.0.0** (npm version **1.1.0**). Install
  the update on the test site and verify that its two page instances load the new
  version before considering production rollout.

Local automated checks and browser layout/dialog checks passed. No authenticated
SharePoint integration test, app-catalog upload, page update, or production rollout
was performed as part of this revision.

## Version 1.2.0: in-page Job Workspace

Home job links now open one workspace overlay while keeping Home mounted. Desktop
uses a large dialog; layouts at or below 1,024 CSS pixels use a full-screen,
read-only workspace. Search, completed-job filtering, loaded pages, note expansion,
and Home's scroll position remain in memory behind the dialog. Ctrl/Cmd-click,
Shift-click, middle-click, and the link's native context menu still use the
standalone workspace URL. Non-job workflow/reference links are unchanged.

The Home URL represents the selected job with `jobId`. Opening from Home adds a
namespaced history entry, Back closes it, and Forward reopens it. A directly loaded
Home URL with `jobId` restores the overlay; its Close action removes that parameter
in place rather than leaving Operations Home. Existing standalone workspace links
remain supported. The embedded toolbar also offers Open full page in a new tab.

The embedded editor, note form, and file preview use one active surface inside the
workspace dialog, with Back to job. The underlying workspace stays mounted, so its
folder selection, loaded files/notes, scroll position, and draft values are kept.
Previews release their iframe when dismissed. No workspaces are prefetched for Home
rows: job data is requested only after selection, and existing metadata caching is
reused. In-flight reads may finish after closing, but their results are ignored;
no background polling or additional dependency is introduced.

Dirty job and note drafts are tracked even after returning to the job view. Close
or same-window navigation asks Keep editing or Discard changes in the existing
overlay; it does not open another modal. Busy saves block dismissal. Browser Back
between the application's own history entries restores the current entry before
asking, so cancelling does not add duplicate history entries or lose the draft.
Native beforeunload protection is attached only while dirty/busy. Its reload/tab
closure warning depends on browser support and interaction policy; it cannot
protect against a browser process being killed. Drafts are not persisted to storage.

Successful job/note edits mark retained Home results as potentially outdated.
Refresh jobs explicitly reruns the existing search/filter and reapplies server
sorting; the app does not silently reorder a partly loaded result set. Standalone
workspaces retain the existing edit side panel and preview dialog. Their drafts
also receive navigation/unload protection.

Run the existing build/test commands. The npm version is **1.2.0**, and the SPFx
package/feature version is **1.2.0.0**. No page configuration, schemas, permissions,
or environment GUID changes are needed. Local preview starts in Home mode,
including when opened with `?jobId=1`; use `?standalone=1&jobId=1` to exercise the
standalone presentation in the local harness.

Before rollout, validate the updated package on the SharePoint test page:

- Open/close after searching, filtering, paging and expanding a row note. Verify
  scroll/focus restoration and no extra Home query on closing.
- Test Home deep links, reload, Back/Forward, and Open full page. Test keyboard
  Escape, focus containment and focus return, including Back from a dirty edit.
- Edit job details, add/edit a note, return to the job, and reopen the kept draft.
  Test permission denial, concurrent saves, failed saves, and slow saves while
  trying Close, Back, or Escape. Verify the refresh notice after a successful save.
- Preview a file from a nested folder, return to that folder, and close the
  workspace; verify there is only one modal and the preview iframe is removed.
- Verify desktop/tablet/phone layouts and resizing while editing. Mobile remains
  read-only; native SharePoint links retain their existing platform behavior.

Authenticated SharePoint integration checks and production rollout are still
required. This revision does not upload the package or modify live pages.

## Version 1.2.1: SharePoint job-link routing correction

Home job links in both desktop rows and mobile cards now opt out of SharePoint's
page router with `data-interception="off"`. The existing React handler opens the
in-page workspace; modified clicks keep their standalone destination. The embedded
Open full page link also opts out so SharePoint respects its new-tab target.
See https://learn.microsoft.com/en-us/sharepoint/dev/spfx/hyperlinking.

The package version is 1.2.1.0 (npm 1.2.1). Replace the previous package in the
appropriate App Catalog, update the site's installed app where offered, and hard
refresh Operations Home. Verify a normal job-name click leaves the page path on
Operations Home and adds jobId, displaying Close workspace. A URL whose page path
changes to Job-Workspace.aspx indicates full-page navigation instead. This fix has
not yet been verified inside the live SharePoint page router.

## Version 1.3.0: progressive jobs and file classification

Home requests 20 jobs per response and renders each completed response immediately.
It follows continuations sequentially until 100 records have been received or no
continuation remains. Load more then retrieves one additional page per click.
Rows are deduplicated by item ID; filtering and ordering stay server-side. Search,
completed filtering, and Refresh jobs reset the sequence and ignore older results.
Initial placeholder rows reserve space. Continuation failures retain current rows
and retry the same continuation. Automatic continuation pauses while a workspace
is open; an already in-flight request may complete, and loading resumes on close.
There is no per-record streaming, render delay, workspace prefetch, or schema change.

Documents use Type, Name, Document Type, Modified, Actions. Type icons distinguish
folders, PDF, Word, Excel, PowerPoint, images, CAD and generic files. Document Type
is editable only on files, on desktop with item edit permission and editable field
metadata. Choices, required state, and read-only constraints come from SharePoint.
Legacy stored values remain visible; optional fields may be cleared. The UI offers
choices only, even if SharePoint is configured to allow fill-in values.

One inline editor is active at a time, using explicit Save and Cancel. A changed
classification must be saved or discarded before opening a different file or
folder. Workspace Close, browser unload and same-window navigation use the shared
draft guard. Resizing retains the draft but disables saving at <=1,024 CSS pixels.
Saves block dismissal and navigation. Failed saves keep the draft for comparison.
The service verifies the parent and file paths, file kind, fresh edit permissions,
field constraints and original ETag, then MERGEs only Document_x0020_Type. The saved
row and Modified value are reread without resetting folder, paging or scroll.

Release: npm 1.3.0 / package 1.3.0.0. Deploy to the isolated test catalog first.
Verify actual 20-record responses and continuations, classification editing under
real permissions, conflicts, nested folders, read-only resizing and both embedded
and standalone pages. Measure cold and warm first-job display on the test site,
separating web-part startup from SharePoint query latency. Local synthetic timings
cannot establish tenant performance; authenticated test-site timing and validation
remain pending. No live deployment is performed by the local build.

Validation result: all 60 automated tests, TypeScript, lint, and production packaging passed. Local browser checks confirmed compact icons, inline save/Modified refresh, keyboard focus return, and retained read-only drafts at 390px. Authenticated SharePoint checks remain pending.

## Version 1.3.1: embedded PDF preview resolution

The viewer allowlist now accepts SharePoint-provided embed.aspx URLs in addition
to WopiFrame.aspx and Doc.aspx, while retaining HTTPS/same-tenant validation.
File verification selects File/UniqueId. When a PDF has no accepted WOPI URL,
a valid GUID from that verified file supplies a same-site embed.aspx preview URL.
The independent Open in new tab fallback remains the library's native viewing
page; no raw PDF/download endpoint is silently embedded. No Graph permission,
external viewer, file conversion, or schema change is introduced.

Missing/unsupported viewer URLs and failed viewer lookups now have separate
explanations when no fallback can be resolved. Browser-reported embed failures
or the explicit Preview not displaying action explain that a new-tab viewer may
work even when embedding does not. Cross-origin frame restrictions cannot always
be detected programmatically; Open in new tab and Download remain available.
File actions opt out of SharePoint router interception to preserve new-tab behavior.

Release npm 1.3.1 / package 1.3.1.0. Test the reported PDF in the tenant after
installing the update: preview, Open in new tab, explicit download, nested folders,
and mobile. The live failure cause and tenant embed policy have not been captured;
a working new-tab preview proves file viewing, not iframe embeddability.
Validation: all 64 automated tests, TypeScript, lint, and production packaging passed. Live tenant PDF embedding remains unverified.

## Version 1.3.2: route to native SharePoint app editing

Verification found Microsoft's documented Open > Open in app library workflow for
all file types, including PDFs, using the default app through the OneDrive client
and Files On-Demand. The user verified that native workflow saves back successfully.
No supported public SPFx API for directly invoking the generic native command was
verified. Official ODOpen protocol documentation describes library sync; examples
of odopen://openFile are not treated as a stable public integration contract.
References:
https://support.microsoft.com/en-us/sharepoint/sync/open-a-onedrive-or-sharepoint-file-in-the-desktop-app-instead-of-the-browser
https://learn.microsoft.com/en-us/openspecs/sharepoint_protocols/ms-filesync/967d897f-7ad2-4351-83be-bc419e6a4e57

The custom preview now offers Edit in SharePoint in a separate tab. It resolves
the library's actual DefaultViewUrl, navigates to the verified file's parent folder
with RootFolder, and filters by its item ID. The MWC schema export's default Job
Documents view has no saved filter. This is a two-step editing route: select the
file in SharePoint and choose Open > Open in app. It does not directly launch an
arbitrary desktop app, introduce Graph permissions, or change device settings.
Open in new tab and the existing supported Office protocol actions remain available.

The custom Download action and download URL contract were removed, including the
fallback message's Download suggestion. SharePoint's own viewer/library controls
can still offer downloads; this change does not block downloading at tenant level.
The native library retains its own permissions and mobile editing behavior. Save
the original file and wait for OneDrive sync before verifying changes here.

Release npm 1.3.2 / package 1.3.2.0. All 66 tests, TypeScript, lint and production
packaging passed. Tests cover nested paths with spaces, percent and hash characters,
exact item filtering, cached view metadata, preview preservation, route instructions
and removal of our Download control. Live link-to-library-to-app round-trip testing
remains pending. Install on the isolated test site and verify a PDF edit creates
the expected SharePoint version before production rollout.

## Version 1.4.0: PDF-only OneDrive app-launch pilot

The new web-part property Enable PDF app-launch pilot defaults off, including on
existing page instances where the property is absent. On test pages only, edit
the page, select Operations, enable this setting in the property pane, and publish
the page. Home's embedded workspace uses Home's setting; enable it separately on
the standalone Workspace page if testing that entry point. Leave production off.
The desktop custom-editing toggle is independent of this native application link.

On Windows above 1,024 CSS pixels, verified PDFs can show Open in app, backed by a
prepared odopen://openFile/ hyperlink. It passes the file GUID (not item number),
source site-collection GUID resolved from the configured site's /_api/site endpoint,
configured library GUID, source web URL, SPFx user email and Entra user GUID.
Values are validated and encoded. Site lookup is cached per service and retried
after request failures. No launch URL or identity is logged or persisted.

The user must click the ready link. No synthetic click, asynchronous launch,
success inference, timer, focus detection, download, or automatic fallback tab is
used. The browser may prompt to open OneDrive; the app does not accept the prompt.
The workspace stays mounted. OneDrive must be signed into the work account with
Files On-Demand and a default PDF editor. Missing platform/identity/file metadata
leaves Edit in SharePoint available with an explanation. Resize hides the PDF
launcher at <=1,024px, then resolves it again on returning to desktop width.
Existing Office links, previews and native library fallback remain unchanged.

This is a pilot of an established OneDrive protocol pattern used by PnP, not a
formally documented stable SPFx launch API. No Graph permission, dependency,
schema, default-app or device configuration changes are made. Reference:
https://github.com/microsoft-search/pnp-modern-search/pull/4948

Live acceptance gate (not completed locally): install 1.4.0.0 on the isolated test
site; enable only its page instances; open a disposable PDF in Edge and Chrome,
edit/save the original in the default editor, wait for OneDrive sync, and verify
contents and a new version in SharePoint. Test cancelling the protocol prompt and
unavailable OneDrive; the preview must remain usable and Edit in SharePoint must
still work. Browser prompts and desktop sync cannot be proven by mocked tests.
Disable the property to roll back the pilot. Do not enable production until the
full launch-and-save-back sequence passes.

## Version 1.4.1: preview controls cleanup

Removed Edit in SharePoint from the preview action row and removed both the PDF
pilot prerequisite paragraph and the default-app editing instruction paragraph.
The embedded workspace link now reads Open full page workspace. Open in new tab,
PDF/Office Open in app, preview rendering and actual failure explanations remain.
Missing PDF-launch prerequisites now point to Open in new tab instead of the removed
action. The default-off pilot setting is unchanged. Download remains absent.

Release npm 1.4.1 / package 1.4.1.0. Install the updated package and refresh the test
page. No schema, app-launch protocol or permissions changes were made.

## Version 1.4.2: theme-matched control focus

Replaced the shared orange keyboard-focus outline with #363F59, using the scoped
--focusRing token. Search fields, dropdowns, text inputs, buttons and links share
this theme-matched focus treatment. The existing white focus outline within the
dark job header remains for contrast. Focus remains visible with a 3px outline
and 3px offset. Native dropdown popup selection colors remain browser/OS managed;
no custom dropdown or SharePoint-wide CSS override was introduced.

Release npm 1.4.2 / package 1.4.2.0. No data, schemas or launch behavior changed.

## Version 1.5.0: choice badges and Home Status editing

Status badges use distinct light backgrounds, dark text and decorative local SVG
icons, shared by Home rows/cards and the workspace header. Document Type uses the
same badge component, keeping its existing files-only Save/Cancel editor. Unknown
or blank choices display neutral badges; live SharePoint choices remain authoritative.
Badge text contrasts meet 4.5:1; keyboard focus retains the #363F59 treatment.

On Home, authorized desktop users click the Status badge to select a value, then
Save or Cancel. Metadata for the Status field is fetched separately and cached,
shared with workspace metadata so Home does not load unrelated field metadata.
The status-only service verifies a current parent job, fresh edit permission,
field constraints and the original ETag, then MERGEs only Status. Job Number is
not needed for this parent-ID operation. Failed saves retain the draft.

Home guards dirty drafts before switching rows, submitting search/filter changes,
refreshing, opening a workspace or same-window navigation; saving blocks these
transitions. Browser unload and owned Back/Forward navigation are protected.
Narrow layouts preserve an active draft above the read-only cards with saving
disabled. Automatic continuation pauses during editing and resumes afterward.
Successful saves update the row in place and offer Refresh jobs. Even Complete
rows remain until refresh reapplies server filters/sorting. Saved rows are retained
against older duplicate rows arriving from an already in-flight continuation.

Existing workspace Edit job still edits Status; the header has no new inline editor.
Native links opened in another tab keep their normal behavior. No schema changes,
dependencies or device settings are introduced. Release npm 1.5.0 / package 1.5.0.0.
Validate the package on the isolated test site: desktop permissions, inline saves,
version conflicts, required/optional choices, completed filtering, draft resizing,
keyboard navigation, actual metadata and workspace Document Type editing before
production rollout. Local browser checks use synthetic data, not live writes.
Validation: all 85 automated tests, TypeScript, lint and production packaging passed. Local browser checks passed; authenticated SharePoint validation is pending.

## Version 1.6.0: file menus and mobile notice cleanup

Document Type badges remain editable without the adjacent pencil. Mobile no longer
shows the read-only layout banner or PDF app-launch explanatory text. Editing
restrictions, actual preview failure messages, new-tab viewing, Office app links,
and the default-off Windows PDF pilot remain in place.

A file's Actions button, right-click, and keyboard context-menu command open the
same Rename/Delete menu. Filename clicks still open preview. Folder context menus
are unchanged. Commands require desktop editing and the file's corresponding edit
or delete permission; unavailable commands are disabled. Rename preserves the
existing extension (extensionless files stay extensionless), validates names, and
MERGEs only FileLeafRef. Delete confirms the filename before using SharePoint's
conditional list-item DELETE, which recycles recyclable items. Neither operation
uses wildcard versions, replacement flags, permanent-delete APIs or automatic retries.
Both revalidate the parent, current file path/type, permissions and original ETag.

Forms share workspace draft/busy protection, retain failed rename drafts and
block saves after narrow resizing. Successful operations reload the current
folder, reset its paging to restore server ordering, announce completion and
restore focus to the file action button or Documents heading if the file is gone.
The preview harness stores synthetic renames/removals in memory only.

Release npm **1.6.0** / package **1.6.0.0**. No schema or environment changes.
Install on the isolated SharePoint test site before rollout. Verify real rename,
name collisions, permission loss, locked/checked-out files, ETag conflicts,
recycling and recovery from the recycle bin (including applicable retention
policies), nested folders, keyboard menus, embedded/standalone presentation and
mobile restrictions. Local fixtures cannot establish tenant recycle behavior or
policy enforcement. This revision does not deploy or modify live SharePoint files.

Mobile PDF app launching remains a separate investigation. The Windows OneDrive
protocol is not enabled for iOS/Android. Establish a supported handoff that opens
the original SharePoint PDF, handles the work account, and saves back without
creating a detached copy. Validate on real iOS and Android devices with installed
and missing apps, cancelled prompts and expired sessions. Until that path is
validated, mobile retains Open in new tab. Relevant vendor documentation:
[OneDrive mobile PDF features](https://learn.microsoft.com/en-us/sharepoint/onedrive-pdf-features)
and [OneDrive link limitations](https://support.microsoft.com/en-us/onedrive/why-don-t-all-links-that-people-share-with-me-open-in-the-onedrive-app).

Validation: all **102 automated tests** passed using Node 26.13.1 / npm 11.20.0.
TypeScript, lint and production packaging passed. Local browser checks confirmed
Actions/right-click parity, extension-preserving rename, refreshed ordering,
recycle confirmation/removal and focus restoration with synthetic data.
Authenticated SharePoint integration and recycle-bin recovery remain pending.

## Version 1.6.1: context-menu CSS scoping fix

The file menu styles now sit inside the existing `:global` block under the scoped
Operations wrapper. Previously CSS Modules renamed `.fileContextMenu`, while the
component rendered the literal class, so the production menu lost its fixed
positioning and appeared after the files. The local preview stripped `:global`
and did not expose that mismatch. Cursor/button anchoring, viewport clamping and
Rename/Delete behavior are unchanged.

A regression test compiles the actual Sass through CSS Modules using webpack and
css-loader, then checks computed styles on the actual rendered menu. It failed
before the fix and passes afterward. All **103 tests**, TypeScript, lint and
production packaging passed with the pinned toolchain. The packaged JavaScript
was also checked for the correctly scoped, fixed-position menu selector. Local
browser checks verified cursor and Actions-button placement in standalone and
embedded workspaces, right-edge clamping, and dismissal after scrolling.

Release npm **1.6.1** / package **1.6.1.0**. Replace the package in the approved
test catalog, update the installed app where offered and refresh the page before
checking both workspace modes. No live deployment or authenticated SharePoint
validation was performed.

## Version 1.7.0: mobile PDF original-file link

PDF previews now offer **Open file** on iOS/iPadOS and Android, including wide
Android tablets and iPads using a desktop user agent. Device-family detection is
independent of the 1,024px custom-editing breakpoint. Narrow desktop windows do
not acquire the mobile action. Existing Office actions and the default-off Windows
PDF protocol pilot remain unchanged, as do the mobile editing restrictions.

The service returns `FileActions.fileUrl`, an HTTPS URL encoded from the freshly
verified original FileRef within the job. Open file is an ordinary user-clicked
link with `target="_blank"`, `rel="noopener noreferrer"` and SharePoint interception
disabled. It opens outside the iframe without download/browser-forcing parameters,
a custom scheme, sharing-link creation, or permission changes. Embedded previews
and Open in new tab retain their existing viewer URLs. The synthetic preview uses
its local sample PDF for this action.

This reproduces the URL-based approach of the user's working Power Apps formula,
`Launch(ThisItem.'Link to item')`. It does not reproduce the Power Apps native
player itself or guarantee browser-to-app routing. App selection and authentication
remain with the phone/browser. No app-open or save success is inferred.

Release npm **1.7.0** / package **1.7.0.0**. No schema, permissions or environment
configuration changes. Before rollout, install on the isolated SharePoint test
site and compare fileUrl with the actual Power Apps Link to item for the same
PDF. On real iOS Safari and Android Chrome, plus the mobile host used for Operations,
verify opening that exact file in OneDrive/Microsoft 365, an edit saved back to
the original file, and its expected SharePoint version. Include wide tablets,
missing apps, wrong/expired accounts, cancelled prompts, and browser fallback.
Keep the neutral Open file label until that device testing establishes the routing.
Local tests cannot prove an installed app handoff or save-back; those checks remain
pending. No live deployment was performed.

Validation: **111 automated tests** passed, including iPhone/Android phone,
wide Android tablet, desktop-mode iPad, narrow desktop exclusion, Office action
preservation, encoded original-file URLs and moved/out-of-job file rejection.
TypeScript, lint and production packaging passed with Node 26.13.1. The packaged
bundle was checked for the new action. Real-device routing, Link to item comparison
and original-file save-back remain pending.

## Version 1.8.0: Android OneDrive PDF handoff pilot

Android PDF previews now offer **Open in OneDrive**, including wide Android tablets.
The prepared anchor uses Chrome's documented Intent syntax with HTTPS, VIEW and
`package=com.microsoft.skydrive`. It passes the freshly verified original PDF URL
as Intent data and its encoded HTTPS address as `S.browser_fallback_url`. The
filename path is encoded separately from Intent syntax; cross-tenant URLs,
credentials, non-HTTPS URLs, non-PDF paths, query strings and fragments are rejected.
No file copy, app installation, identity parameters, permission changes, or new
Graph requests are introduced.

The user must tap the link directly. It opts out of SharePoint router interception
and has no new-tab target, timer, synthetic click, or app-open success inference.
Chrome can fall back to the original HTTPS file if it cannot resolve the Intent;
Open file and Open in new tab remain explicit alternatives. Browser fallback may
leave the current page, with existing unsaved-draft unload protection still in
place. iOS retains Open file; the Windows PDF pilot and Office app actions are
unchanged. The Android action is independent of custom editing permissions and the
Windows pilot property. The preview harness uses a synthetic example.com PDF
Intent intercepted by its existing preview-only notice.

Release npm **1.8.0** / package **1.8.0.0**. No page configuration or schema change.
This is a handoff pilot: Chrome's Intent mechanism is documented, but a matching
OneDrive browsable handler and the complete SharePoint file/save round-trip have
not been verified on a physical Android device. Install on the isolated test site,
then use Chrome on Android with OneDrive signed into the work account. Confirm
that Open in OneDrive opens the exact disposable PDF, annotate/save it, and verify
both its contents and a new version in SharePoint. Also test OneDrive missing,
wrong/expired accounts, cancelled prompts, browser fallback, special filenames,
phone/tablet layouts, embedded/standalone workspaces and the actual mobile host
used for Operations. Other browsers/WebViews may handle Intent links differently.
No live deployment or device-policy changes were performed.

References: [Chrome Intent links](https://developer.chrome.com/docs/android/intents)
and [Microsoft OneDrive Android package reference](https://learn.microsoft.com/en-us/sharepoint/deploy-on-windows).

Validation: **114 automated tests**, TypeScript, lint and production packaging
passed with Node 26.13.1. Tests cover Intent/fallback encoding, rejected unsafe
URLs, verified-file resolution, Android phone/tablet action visibility, iOS
exclusion, retained file/viewer links and Office behavior. The production package
was inspected for the new action, package target and fallback. Physical-device
launching and original-file save-back remain pending.

## Version 1.8.1: Android PDF target changed to M365 Copilot

The Android PDF action now reads **Open in M365 Copilot** and explicitly targets
`com.microsoft.office.officehubrow` (the Microsoft 365/Office app, now listed as
Microsoft Copilot) instead of OneDrive's `com.microsoft.skydrive`. The user reported
that the OneDrive target produced “there are no apps that can open that file.”
The same verified original PDF address, VIEW action, HTTPS scheme, and encoded
browser fallback remain in place. iOS, Windows and Office-file behavior is unchanged.
The preview fixture uses the shared builder and therefore receives the same change.

Release npm **1.8.1** / package **1.8.1.0**. Replace the test-site package and update
its installed app where offered, then refresh the page before testing. Install
Microsoft 365 Copilot and sign into the work account. In Android Chrome, tap Open
in M365 Copilot for a disposable PDF and verify the exact file opens and saves
back with the expected SharePoint version. This package switch does not establish
that the installed app exposes a matching browsable handler. Device launching and
save-back remain unverified; no live deployment or device changes were performed.
Package identity checked against the [Google Play listing](https://play.google.com/store/apps/details?id=com.microsoft.office.officehubrow).

Validation: all **114 tests**, TypeScript, lint and production packaging passed.
The packaged bundle was checked for the M365 Copilot label and package target,
absence of the old OneDrive package target, and retained browser fallback.

## Version 1.8.2: remove unsuccessful Android Copilot handoff

Removed Open in M365 Copilot and its Android Intent builder, data-service URL
property, preview fixture and obsolete Intent tests after the user reported the
handoff did not work. The Android/iOS PDF controls retain Open file, Open in new
tab and the embedded viewer. Existing Windows PDF and Office app actions remain.
The mobile UI tests now verify that no Copilot/OneDrive action or Intent link is
rendered. No schema, permissions or page configuration changes are required.

Release npm **1.8.2** / package **1.8.2.0**. Update the installed SharePoint app
with this package and refresh the page to remove the old action. This revision
does not deploy or modify live SharePoint pages.

Validation: all **111 tests**, TypeScript, lint and production packaging passed.
The packaged bundle was checked for removal of the Copilot action and Android
Intent fields, with the existing file/browser actions retained.

## Version 1.8.3: native Share test candidate

Branch: codex/file-context-menu-sharing, based on main v1.8.2. Package 1.8.3.0
is a test candidate; live native sharing verification is pending and required
before rollout. The user will perform that verification, superseding the earlier
agent-before-implementation gate.

Rename, Delete and Share retain visible labels and decorative local SVG icons.
Enabled hover/keyboard focus uses #F1F3F5 with the #363F59 focus outline.
Rename/Delete permission and desktop restrictions remain unchanged. Share is
available independently: SharePoint determines the user's sharing permissions.

sharingDialogUrl re-reads the parent and file, rejecting folders, moved/renamed
files and items outside the Document Set. It builds the undocumented configured
source-web /_layouts/15/sharedialog.aspx route with listId, listItemId and
clientId=sharePoint. Only read requests prepare this route. No custom access
grants, sharing links, invitations, Graph calls or library-page fallback exist.

A titled iframe uses WorkspaceSurface, replacing the embedded workspace view
or opening the existing standalone dialog. Folder, scroll and drafts stay
mounted. Loading feedback, Retry, Back to job and Dialog not displaying? are
provided. Closing releases the iframe and restores the originating control.
An iframe load or close never reports successful sharing.

Local validation: 118 automated tests cover service validation, menu interactions,
iframe loading/retry/cleanup and focus restoration, including existing mutation
and draft regressions. The local preview intentionally reports that native Share
requires SharePoint; it never imitates the tenant's sharing interface.

User verification before rollout:
1. Install the candidate on the test site and select Share for a designated file.
2. Compare the interface and selected file with the library's Share command.
3. Cancel without submitting and confirm the same folder and focus return.
4. Repeat with a nested file and restricted account.
5. Submit only to explicitly designated test recipients if needed; verify access.

An empty frame, error, or different interface fails verification. Capture the
visible message and screenshot. Do not deploy to production until verified.
No dependencies or schema changes.

Final checks: all 118 tests, TypeScript, lint and production packaging passed. Local browser verified Share entry, failure/retry, Back to job and originating Actions focus restoration. Live SharePoint interface and sharing policy verification remain pending with the user.

File-action presentation update: Rename/Delete now open 480px dialogs and Share a 760px dialog above the retained workspace, in embedded and standalone modes. Widths are capped to the viewport; Share uses a bounded scrollable frame. This supersedes the earlier embedded replacement presentation for these three actions only. Native dialog focus containment, Escape, save/dirty protection and focus restoration remain in place. All 118 tests, TypeScript, lint and production packaging passed.
Popup follow-up validation: 119 tests, TypeScript, lint and production packaging passed. Browser confirmed 480px Rename dialog and Escape closing only the action dialog, retaining the workspace and restoring Actions focus.

Share preparation optimization: independent parent/file validation reads run concurrently with minimal selected fields. Sharing no longer calls the workspace job loader or requests date conversion/expanded field text. Parent type/root/ID and file identity/containment checks remain fresh; either request failing blocks the dialog. Concurrency and request-shape regression tests added. The user reported the native sharing dialog works; live timing improvement has not been measured. The iframe still loads SharePoint's interface after validation.

Rename performance/feedback update: mutation validation now uses independent concurrent minimal parent/file reads, avoiding workspace date conversion. Permission, containment, original ETag and desktop checks remain enforced. Rename refreshes only the saved item and patches its loaded row without reloading the folder, changing scroll, sorting or continuation. Delete retains its existing reload behavior. A sticky, dismissible live-status banner above the documents table identifies the renamed file. Real tenant rename latency still depends on SharePoint; no live timing improvement is claimed.

Delete request correction: the bodyless conditional DELETE-via-POST omitted Content-Type. SPHttpClient v1 tried to default it with jsonRequest enabled and rejected the intentionally blank OData-Version before dispatch. recycleFile now sends explicit application/json;odata=nometadata, consistent with existing writes. Original IF-MATCH, file/permission validation and recyclable item DELETE remain unchanged. Regression assertions cover Content-Type, OData-Version, no body and conditional DELETE. Live SharePoint deletion must be retried with the rebuilt candidate.
Delete correction validation: all 122 tests, TypeScript, lint and production packaging passed. No live files deleted during validation.

Delete empty-response correction: successful conditional DELETE-via-POST responses are consumed without JSON parsing, including empty HTTP 200 responses. Error status handling still runs first; mutations are never retried automatically. This fixes a false failure after a potentially successful deletion. Regression tests cover empty 200/202/204 responses without invoking json().
Empty-delete-response validation: 123 tests, TypeScript, lint and production packaging passed. Live deletion was not performed.

## 1.8.4 / 1.8.4.0: disable unverified custom deletion
User reports files absent from native library and both recycle bins after custom DELETE. Earlier statements that HTTP success guaranteed recovery were not validated. Delete is disabled in the menu and blocked in the service with zero network requests. Do not use older packages for deletion. Explicit recycling and recovery require a separate verified implementation; no live recovery or deletion was performed. Prior delete tests are replaced by fail-closed regression checks. Rename and Share remain available.
1.8.4 validation: 121 tests, TypeScript, lint (no warnings) and production packaging passed. No live deletion or recovery was attempted.

## 1.8.5 / 1.8.5.0: verified file recycling test candidate

Supersedes 1.8.4's disabled Delete. No new web-part setting. Existing desktop
editing and per-file delete permissions govern the command. Production must stay
on the deletion-disabled 1.8.4 package until the test-site acceptance below passes.

The service validates the parent and file with concurrent minimal GETs, including
containment, filename, permissions and original ETag. It rechecks desktop editing
before exactly one POST to the configured list item's /recycle() endpoint with
explicit JSON headers. No HTTP DELETE, DELETE method override, deleteObject or
permanent-delete fallback is used. The version comparison is preflight only:
recycle() has no documented atomic ETag guarantee, and the accepted small race
between validation and submission remains.

The recycle operation returns a typed verified/pending/unknown result. Valid
receipts are nonzero GUIDs from minimal, verbose or scalar response shapes. A
GET of the configured source web's RecycleBin entry checks ID, filename, original
directory (server/web relative) and first/second-stage state. Read failures and
mismatches retain the receipt as pending; empty/invalid responses or interrupted
submissions are unknown. Neither HTTP success nor file disappearance proves
recycling. Check again reads only; it never repeats the POST. Preflight failures
remain ordinary actionable errors. Submission failures are conservatively
unknown, requiring inspection rather than a second mutation from the dialog.

Verified success closes the compact popup, reloads the current folder and shows
a filename-specific status banner with a source-site Recycle Bin link. Pending
and unknown outcomes remain in the popup with a Recycle Bin link and Back to job;
pending receipts also offer Check again. Mutation submission cannot be repeated,
and dismissal/Escape is blocked during submission or verification. Existing
drafts and workspace folder remain mounted. The local preview is synthetic and
does not perform SharePoint operations.

Test-site acceptance (performed by the user, with disposable files only):
1. Install 1.8.5.0 on the test site; keep production on 1.8.4.0.
2. Recycle a designated test file, confirm its filename/location in first-stage
   Recycle Bin, then restore it using native SharePoint and verify original
   folder and contents. Refresh the workspace after restoring.
3. Repeat with a nested filename containing spaces, Unicode, %, # and &.
4. Check a restricted account cannot recycle without delete permission.
5. Confirm cancelled confirmation changes nothing. If verification is pending,
   use Check again or inspect the native Recycle Bin; never repeat a mutation
   simply because a response was interrupted.
6. Roll out the same tested package only after recycling AND restoration pass.

No dependencies, Graph permissions, schema changes, folder/bulk recycling or
custom restore action. This release does not recover previously missing files.

Final 1.8.5 candidate validation: all 127 tests, TypeScript, lint and production packaging passed. Initial validation found an outdated failed-mutation expectation and lint warnings about ref lock cleanup; both were corrected and checks rerun. Synthetic browser checks confirmed the compact confirmation, success banner/source-site link, retained workspace and Documents focus restoration. No live SharePoint file was recycled or restored, no tenant package installed, and no production deployment/push/merge performed. Live restore acceptance remains pending with the user.

## 1.8.6 / 1.8.6.0: separate responsive layout and device editing

The 1,024px breakpoint selects layout only. Windows, macOS, Linux and ChromeOS
desktops can edit in narrow/split-screen windows, including touchscreen Windows
laptops. Android, iPhone/iPod, iPad and desktop-mode iPad signals take precedence
over desktop tokens. Mobile client hints also block custom editing. Unknown
devices default to read-only. Detection is best-effort usability policy, not a
security boundary; SharePoint permission enforcement remains authoritative.

A shared device policy is used by Home/Workspace UI and the SPFx service's
write guard callback. Existing Enable desktop editing and item permissions still
apply. Write guards recheck eligibility after async validation. Width helpers
are explicitly named narrow-layout helpers; assertion messages no longer tell
users to widen windows. Configuration-disabled, phone/tablet, and unknown-device
notices are distinguished in the UI. All existing custom writes use the policy:
job fields, Status, Notes, Document Type, Rename and recycling. Native links and
native Share keep their behavior. The Windows PDF pilot retains its separate
width requirement and remains suppressed at 1,024px or less.

Home reuses a single Status control in table rows and stacked cards. Draft,
validation errors, one-editor behavior and Save/Cancel survive layout changes;
focus follows the remounted dropdown. Compact editor sizing avoids clipping in
narrow desktop dialogs. No new settings, dependencies, Graph permissions or
schema changes; no tablet editing or manual device-mode override.

Validation: all 132 automated tests, TypeScript, lint and production packaging
passed. Tests cover the device matrix, unknown/configuration restrictions, shared
service guards for every write entry point, wide mobile read-only UI, narrow
cards/Status saves, job/note/classification/rename drafts, recycling while resizing,
permission regressions and the existing width-limited PDF behavior. Initial test
failures were obsolete width-based expectations and a case-sensitive assertion
for the previous guard message; those expectations were corrected and checks rerun.
Synthetic local browser: Status draft retained across 700/1200/500px layouts and
saved at 500px; job draft retained/saved at 360px with inputs inside the viewport
and no page horizontal overflow. Device matrix tests use simulated signals;
physical phone/tablet and live SharePoint validation have not been performed.

Release gate: install the candidate on test pages, validate narrow desktop edits,
wide tablet/phone read-only behavior, permissions and PDF actions. Confirm the
existing disposable-file recycling AND native restoration acceptance checks
before production rollout. No live edits, deployment, commit, push or merge were
performed for this revision.

## 1.8.7 / 1.8.7.0: Drafter badges and inline editing

Find a Job now shows Drafter immediately after Status in the desktop table and
compact cards. Assigned names share light slate #e8ecf3 with dark #363f59 text;
blank/whitespace-only values and the exact stored Not Assigned choice use the
existing red palette and display Not Assigned. Drafter badges have no SVG/icons;
Status retains its icons/colors. Rendering never writes or normalizes values.

Status and Drafter share one Home editor and one draft guard, including cell/row
switching, search, filters, refresh, workspace entry, native same-window links,
unload and in-progress saves. Drafts/errors and select focus survive resizing.
Cancel and successful save restore the originating field's badge focus. Optional
Drafter fields offer Clear assignment separately from the stored Not Assigned
choice; required fields cannot be cleared. Unfamiliar existing values remain
selectable without adding choices. Phone/tablet/unknown-device, configuration,
item permission and live field read-only restrictions remain enforced.

ChoiceField metadata and cached drafterMetadata() are shared between Home and
workspace metadata. Home requests only Status/Drafter metadata, not unrelated
workspace fields. saveJobDrafter validates the current top-level parent, unchanged
item identity/location, permission, ETag, field constraints and desktop eligibility
before a single conditional Drafter-only MERGE. Missing/duplicate Job Numbers do
not block this direct parent edit. A refreshed job updates in place and offers
Refresh jobs; filtering, ordering, loaded rows and continuation state remain until
explicit refresh. Failed saves retain drafts and never retry automatically.
Workspace Drafter remains in the existing Edit job form, with no new inline editor.

Validation: automated tests cover badge values/no icons/contrast, placement,
metadata caching and retry, Drafter-only writes, optional clearing, constraints,
permissions/conflicts/failures/device policy, shared-editor navigation/unload,
resizing, save blocking, focus restoration and table/card behavior. Local synthetic
browser checks confirmed table placement, separate Clear assignment/Not Assigned
choices, unsaved-Drafter protection when selecting Status, red icon-free blank
badge, slate icon-free assigned badge, draft retention through a 500px card layout
and successful save/focus restoration. No SharePoint changes were performed.

Release gate: install the candidate on the SharePoint test pages; verify assigned,
blank and Not Assigned values, real conditional saves, field-only changes,
permissions and both layouts. Existing recycling AND native restoration acceptance
requirements remain in force before production rollout. No new settings, schema
changes, dependencies or permissions. This revision is not deployed, committed,
pushed or merged by the implementation task.
Final 1.8.7 validation: all 141 tests, TypeScript, lint, production packaging and synthetic local browser checks passed. The existing contrast test was updated to include the new twelfth badge palette and then all checks rerun. Actual SharePoint test-page saves and rollout remain pending.

## 1.8.8 / 1.8.8.0: job finder row-height correction

Adding Drafter increased Find a Job to nine columns, but the fixed-layout CSS
still assigned the full 100% width to the first eight columns. Directions collapsed
to effectively zero width, causing Address unavailable to wrap character by
character and inflate rows. Missing Job Number was incidental, not the cause.

Home now declares a named nine-column colgroup alongside its headers; widths are
assigned by column name instead of positional header selectors. All nine columns
receive positive widths totalling 100%. No fixed row height or text clipping was
introduced. The synthetic first preview job now has no number/address/drafter/note
to reproduce this case. The production CSS Modules regression checks column
coverage, nonzero widths and total allocation using that representative row.

Validation: all 141 tests, TypeScript, lint, production packaging and local browser
checks passed. Before correction the synthetic Directions cell measured about
0.05px and the first row 366px tall; afterward it measured 93px and the row 92px
at the same viewport. Desktop checks around 1,026px and 2,400px confirmed normal
row heights (108px and 78px). Existing Drafter/status editors and compact card
behavior are retained. No SharePoint data, schemas or permissions changed.
Install the candidate on the SharePoint test page before production rollout;
existing recycling/restoration acceptance still applies. No deployment, commit,
push or merge was performed.

## 1.9.0 / 1.9.0.0: Create Job test candidate

The pending 1.8.8 fixes were committed as `0febeb1` on
`codex/file-context-menu-sharing`. Work continues from that commit on
`codex/create-job`. No push, merge, deployment or live SharePoint mutation was
performed for this implementation.

Find a Job has a Create Job menu for supported desktop devices with desktop
editing enabled and Add/Edit permission in Active Projects. Width determines
layout only. The two methods share a responsive form, live field constraints,
explicit classifications, text Job Numbers, nonnegative Base Contract Amount,
fixed `1 Drafting` Status, and a generated-folder preview. Unlisted fields use
native defaults. Drafts are protected on method/estimate changes, closing,
navigation and unload; submission blocks dismissal and duplicate requests.

### Estimate configuration

Add these optional properties to each page instance's existing Environment
configuration JSON, using that environment's real identifiers:

- `estimatesListId`: Estimates library GUID.
- `estimatesRoot`: decoded server-relative library root.
- `estimateContentTypeId`: library-specific Estimate Folder Document Set ID.

The reviewed MWC values are in `mwc-operations/environments/mwc.json` and the
default configuration. Use the placeholders in `environments/test.example.json`
for the test site; replace them before using that JSON. Existing saved page JSON
is not automatically merged with new defaults. Missing/invalid estimate
configuration disables only the estimate method; manual creation stays available.
No new toggle is introduced.

Estimate suffix searches debounce for 300ms, use an adjacent fixed `EST-` prefix,
preserve leading zeros, page 20 top-level Estimate Document Sets, exclude Awarded,
and ignore stale responses. Address copying uses `Street`,
`Suite_x0028_s_x0029_`, `City`, `State`, `ZipCode` to populate the corresponding
job fields (`Street_x0020_Address`, suite, city, state, `Zip`); blanks stay blank.
Job address corrections never update the estimate.

### Creation and recovery

`DocumentSetAdapter` lazy-loads the source web's SharePoint JSOM scripts, reads
the configured library content type, and calls native DocumentSet.Create.
It never creates a regular folder and changes its content type. The relevant
Microsoft references are [DocumentSet.Create](https://learn.microsoft.com/en-us/dotnet/api/microsoft.sharepoint.client.documentset.documentset.create)
and [SP.ContentTypeId](https://learn.microsoft.com/en-us/previous-versions/office/sharepoint-visio/jj245967(v=office.15)).
Native JSOM availability, tenant policies and actual template behavior remain
test-site checks, not claims established by the local mocks.

The service verifies each stage in order: Document Set identity → job metadata →
`Estimate.url` contents and target → estimate Status-only conditional Awarded
update. Manual creation stops after metadata verification. It rechecks live
constraints, desktop eligibility, permissions, duplicates, folder collisions and
estimate identity/version before writing. Metadata and Awarded writes use ETags.
Folders sanitize invalid characters but Job Name metadata is preserved; overlong
paths are rejected, never truncated. The shortcut targets the Estimate Document
Set, uses overwrite=false, and is read and validated before Awarded is written.
Job Documents prepares a verified same-origin, in-library anchor for Estimate.url;
it never opens that shortcut in ordinary file preview.

Complete outcomes open the new workspace and mark retained finder results stale.
Partial outcomes retain known IDs and verified steps with inspection links and
an explicit Check and resume setup action. Recovery re-reads the known job and
each relevant step; it does not recreate it or overwrite concurrent changes.
Unknown creation outcomes offer inspection only, with no repeat creation action.
No automatic retries, rollback, deletion, recycling, Graph calls, schema changes
or dependencies are added. Recovery context exists in the mounted form only;
discarding it or reloading does not undo or delete a partial job. Inspect such
jobs in SharePoint rather than creating them again.

Existing-schema checks do not provide atomic Job Number uniqueness or an atomic
estimate reservation across libraries. Concurrent users can still race. Verify
and reconcile any partial jobs before retrying or assigning another estimate.

### Validation and rollout gate

Local validation: 163 automated tests, TypeScript, lint and production packaging
passed. Synthetic browser checks exercised manual creation with amount zero,
leading-zero/suffixed numbers, folder sanitization, estimate normalization and
address prefill, workspace opening, retained stale results, verified shortcut
rendering, focus return, and 600px/400px desktop layouts. No browser console errors
were reported. The first sandboxed test run hit the existing Webpack temporary
path issue (`!` in its isolated TEMP path); rerunning with a workspace-local
temporary directory passed. Local preview uses synthetic in-memory data only.

Before production, install this package on the SharePoint test site only and:

1. Configure both libraries and content types from that test site. Verify narrow
   desktop editing, phones/tablets remaining read-only, and Add/Edit restrictions.
2. Create disposable manual and estimate-based jobs. Inspect actual Document Set
   content type, folder names, metadata, optional blanks, currency, text Job Number,
   `1 Drafting` and native defaults (including Drafter).
3. Follow Estimate.url to the correct Estimate Document Set. Verify its contents,
   no overwritten shortcuts, editable copied address, and that only estimate Status
   changes to Awarded after all preceding stages are verified.
4. Verify paging, duplicate numbers, pre-existing folders, changed estimates,
   restricted accounts, failed/interrupted steps and partial-job inspection.
   Do not replay a creation whose outcome is unknown. Never clean up partial jobs
   automatically.
5. Confirm the existing file recycling AND restoration acceptance checks still
   pass. Keep production unchanged until all acceptance checks pass, then deploy
   the same tested package through the approved administrator route.

Final candidate: `mwc-operations/sharepoint/solution/mwc-operations.sppkg`;
its packaged AppManifest confirms version **1.9.0.0**. SHA-256:
`8C33D60A83625994234E56B051687B8A34A6EC4D27C29A91509D8FA4E3030454`.
Rebuilding changes the package checksum; retain the tested artifact for rollout.

## 1.9.1 / 1.9.1.0: destination existence correction

The original creation preflight requested the generated path's ListItemAllFields
and treated every successful HTTP status as a collision, without inspecting the
response. That does not establish that the requested folder actually exists.

The corrected check reads the folder resource itself, selecting Exists and
ServerRelativeUrl. An explicit boolean Exists=false or HTTP 404 allows creation;
Exists=true is a collision only when the returned folder path matches the
requested decoded path (case-insensitively). Permission failures, empty/malformed
responses, absent/nonboolean Exists, missing identity on an existing folder, and
mismatched paths stop creation with a verification error. No write is issued
when the destination cannot be verified. The post-creation Document Set/metadata
verification, duplicate Job Number check and partial recovery remain unchanged.

Regression coverage includes 200/Exists=false, the verbose d envelope, 404,
confirmed collisions, path mismatches, malformed/empty responses and 403/500.
The actual failing tenant response was not captured; this correction addresses
the verified code defect. Retry a disposable job on the SharePoint test site with
the 1.9.1.0 candidate before rollout. No live creation was performed by the agent.
Validation: all 166 automated tests, TypeScript, lint and production packaging
passed. The correction changes the service, regression tests, version files and
release documentation only; the creation form and existing recovery flow remain
unchanged. Nothing was committed, pushed, merged or deployed for this correction.

## 1.9.2 / 1.9.2.0: verify created Document Sets independently of receipt strings

The reported unexpected-location error occurred after the native create call
resolved and before metadata was written. The service compared its return URL
against three literal representations and stopped without reading the folder.
The exact tenant return string was not captured; no particular URL variant is
claimed as the tenant cause.

Creation now records native acknowledgement, then reads the requested folder's
list item and verifies its ID, exact path, top-level location, Document Set
content type and ETag. The native return string is not used as a navigation or
data-service URL. Metadata completion follows verified identity, regardless of
return-string formatting. An unrelated resource or ordinary folder still fails
verification.

Unknown outcomes expose Check created job, a read-only action available even
on read-only devices. It reads and verifies the requested Document Set and shows
its item ID. It never submits creation or metadata writes. A separate Check and
resume setup action becomes available only when continuation can be established
safely. If the first read was interrupted after native acknowledgement, current
creation fields must still match the captured native defaults (or all submitted
values) before acquiring the recovery ETag. Otherwise manual review is required.
Existing recovery ETags are never replaced by a newer version during confirmation.
Unacknowledged native requests are never automatically adopted for writing, even
if a Document Set is found at the target. Recovery cannot recreate a Document Set.

For an existing job created by 1.9.1 or earlier, use Inspect job location and native
SharePoint Details/Edit properties to verify its Job Folder content type and
complete Job Number, Job Name, Status, classifications, amount and address.
Do not run Create Job again. The old form's unsaved values were held in memory
only; a reload/package update cannot recover them from SharePoint. The new
confirmation/recovery controls apply to attempts retained in the updated form.

Validation: all 172 automated tests, TypeScript, lint and production packaging
passed. Tests include receipt representations, independent identity checks,
read-only confirmation, changed defaults, unacknowledged requests, original ETag
preservation, explicit metadata recovery, tablet confirmation and UI save guards.
No live SharePoint writes, deployment, commit, push or merge were performed.
Verify the 1.9.2.0 candidate on the test site before production rollout; existing
recycling/restoration acceptance requirements still apply.
