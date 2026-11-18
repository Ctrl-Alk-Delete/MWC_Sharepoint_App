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
