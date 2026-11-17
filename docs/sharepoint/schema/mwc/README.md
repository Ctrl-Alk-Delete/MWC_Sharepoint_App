# MWC SharePoint schema snapshots

Store the reviewed, actual exports for `https://midwestwc.sharepoint.com/sites/MWC/`
here: one JSON file per source plus `manifest.json`. The source titles and output
filenames are configured in [sources.json](../../../../scripts/sharepoint/sources.json).

**Status: schema exported and reviewed.** The [raw browser export](raw/mwc-schema-export.json)
was captured November 17, 2026 at 19:13 UTC and contains all ten requested sources.
See [names and terminology](../../terminology.md) for verified structure, proposed
application names, and business meanings that still require sample-data review.
Individual snapshot files have not been split from the bundle.

## Export through your signed-in browser

This option needs no PnP installation or Entra application registration.

1. Open `https://midwestwc.sharepoint.com/sites/MWC/` in Chrome or Edge and sign in.
2. Open Developer Tools with **F12**, then select **Console**. Ensure the console
   targets the main SharePoint page, rather than an embedded frame.
3. Open [Export-SiteSchema.browser.js](../../../../scripts/sharepoint/Export-SiteSchema.browser.js)
   in a text editor. Copy the entire file, paste it into the console, and press Enter.
   If the browser blocks pasting, follow its instructions only after reviewing
   the script. Do not paste passwords or authentication tokens.
4. Wait for `Export ready: 10 schemas` and the `mwc-schema-export.json` download.
   A failed source stops the export without downloading a partial bundle. The
   console error identifies the failing source.
5. Move the download into `docs/sharepoint/schema/mwc/raw/` for review. The bundle
   contains `manifest` and `exports`; each key under `exports` is the intended
   snapshot filename. It can later be split into the individual JSON files in
   this directory, with `manifest` written as `manifest.json`.

The script uses same-origin GET requests with your existing session. It does not
change SharePoint or read items, file contents, or role assignments. It captures
the same categories of metadata as the PowerShell exporter. It follows metadata
pagination, retries throttling twice, and refuses pagination outside the requested
resource. Keep its embedded source list in sync with `sources.json` if renamed.

Run offline browser-exporter checks from the repository root:

```powershell
node --test scripts/sharepoint/Export-SiteSchema.browser.test.cjs
```

## Export through PowerShell

Use PowerShell 7.4 or later and PnP.PowerShell. From the repository root:

```powershell
Install-Module PnP.PowerShell -Scope CurrentUser
./scripts/sharepoint/Export-SiteSchema.ps1 -ClientId '<your-approved-Entra-application-client-ID>'
```

The application must support PnP interactive login and have approved SharePoint
permissions sufficient to read the requested metadata. Sign in with an account
that can read all ten sources. No password, token, certificate, or client secret
belongs in this repository. The script does not register applications, grant
permissions, or change the site.

Alternatively, pass a connection already authenticated to this exact web:

```powershell
./scripts/sharepoint/Export-SiteSchema.ps1 -Connection $connection
```

See the official PnP [installation instructions](https://pnp.github.io/powershell/articles/installation.html),
[authentication instructions](https://pnp.github.io/powershell/articles/authentication.html),
and [REST command documentation](https://pnp.github.io/powershell/cmdlets/Invoke-PnPSPRestMethod.html).

## Contents and limits

- List/library IDs, titles, descriptions, template types, root paths, and selected settings.
- All fields, including hidden/system fields, internal names, types, and raw
  `SchemaXml`. Field metadata captures lookup targets, choices, formulas,
  validation, formatting, defaults, and indexing where SharePoint exposes them.
- Content types and their field links, including required/hidden flags.
- Views, their queries/settings, and ordered view fields.
- A manifest with the export time and inventory. Individual snapshots omit
  timestamps to keep schema diffs useful.

The script reads metadata only. It does not read list items, document contents,
permission principals, or role assignments. It is a design/reference snapshot,
not a full backup or provisioning template. It does not export flows, Power Apps,
term store labels, or referenced lists outside the configured sources. Lookup
targets may therefore reference external list IDs. Schema XML can contain
business defaults or formatting URLs; review exports before committing.

All sources must be retrieved successfully before output writes begin. An API
failure preserves existing snapshots; check the manifest time to distinguish an
old export. Local disk failures during writing can still leave mixed files.

Commit reviewed snapshots with related SPFx changes on a feature branch. Keep
runtime source under `src/` when the SPFx project is created; if site provisioning
is later needed, maintain its templates separately under `provisioning/`.
