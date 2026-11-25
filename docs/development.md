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
