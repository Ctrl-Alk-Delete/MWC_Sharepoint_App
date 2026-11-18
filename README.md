# MWC_Sharepoint_App

The SPFx **Operations Home and Job Workspace** application is in
[`mwc-operations/`](mwc-operations/). See [development and deployment](docs/development.md)
for the pinned toolchain, local preview, environment configuration, test-site setup,
and manual app-catalog deployment. No live SharePoint deployment has been performed.

SharePoint schema snapshots belong in [`docs/sharepoint/schema/mwc/`](docs/sharepoint/schema/mwc/README.md).
The repeatable metadata exporter and the ten-source configuration live in
[`scripts/sharepoint/`](scripts/sharepoint/). The ten-source schema export is
available and reviewed; see the schema README for export setup and usage.
The standalone browser-console exporter uses your signed-in SharePoint session
and downloads a single JSON bundle without PnP or an Entra app registration.

Use the proposed [names and terminology](docs/sharepoint/terminology.md) as the
reference for UI labels, entities, field mappings, and relationships.
