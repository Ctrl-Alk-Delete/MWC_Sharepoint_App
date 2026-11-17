/*
 * Paste this entire file into DevTools Console on the signed-in MWC site.
 * Reads metadata only, then downloads one JSON bundle. No dependencies.
 */
(async () => {
  "use strict";

  const siteUrl = "https://midwestwc.sharepoint.com/sites/MWC";
  // Keep in sync with sources.json; embedded so the console script is standalone.
  const sources = [
    ["Active Projects", "active-projects.json"],
    ["Estimates", "estimates.json"],
    ["Contacts", "contacts.json"],
    ["Job Contacts", "job-contacts.json"],
    ["JobSpecifications", "job-specifications.json"],
    ["OrderList", "order-list.json"],
    ["Notes", "notes.json"],
    ["General Contractors", "general-contractors.json"],
    ["Architects", "architects.json"],
    ["Products", "products.json"],
  ];
  const site = new URL(siteUrl);
  const apiPath = `${site.pathname}/_api/`;
  const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
  const sortBy = (key) => (a, b) => {
    const left = String(a[key] ?? "");
    const right = String(b[key] ?? "");
    return left < right ? -1 : left > right ? 1 : 0;
  };
  const encodeTitle = (title) =>
    encodeURIComponent(title.replace(/'/g, "''")).replace(/'/g, "%27");

  function clean(value) {
    if (Array.isArray(value)) return value.map(clean);
    if (value && typeof value === "object") {
      return Object.fromEntries(
        Object.keys(value).sort()
          .filter((key) => !/^(@?odata[.@]|__metadata$|__deferred$)/.test(key))
          .map((key) => [key, clean(value[key])]),
      );
    }
    return value;
  }

  // Pagination must remain on the exact same resource, never on items or files.
  function metadataUrl(input, expectedPath) {
    const url = new URL(input, `${siteUrl}/`);
    if (url.origin !== site.origin || !url.pathname.startsWith(apiPath) ||
        (expectedPath && url.pathname !== expectedPath) || url.username || url.password) {
      throw new Error("Refusing a metadata URL outside the requested resource.");
    }
    return url;
  }

  async function read(input, expectedPath) {
    const url = metadataUrl(input, expectedPath);
    for (let attempt = 0; attempt < 3; attempt += 1) {
      const response = await fetch(url.href, {
        method: "GET",
        credentials: "same-origin",
        headers: { Accept: "application/json;odata=nometadata" },
        redirect: "error",
        signal: AbortSignal.timeout(30000),
      });
      if ((response.status === 429 || response.status === 503) && attempt < 2) {
        const retrySeconds = Number(response.headers.get("Retry-After"));
        await pause(Math.min(30, Math.max(1, retrySeconds || 2 ** attempt)) * 1000);
        continue;
      }
      if (!response.ok) {
        throw new Error(`HTTP ${response.status} for ${url.pathname}. Check the source title and your access.`);
      }
      if (!response.headers.get("Content-Type")?.includes("application/json")) {
        throw new Error("Expected JSON metadata. Sign in to SharePoint and try again.");
      }
      const body = await response.json();
      if (body.error || body["odata.error"]) throw new Error("SharePoint returned a metadata error.");
      return body.d ?? body;
    }
  }

  async function collection(input) {
    const first = metadataUrl(input);
    const seen = new Set();
    const items = [];
    let next = first.href;
    while (next) {
      const url = metadataUrl(next, first.pathname);
      if (seen.has(url.href)) throw new Error("Repeated metadata pagination link.");
      seen.add(url.href);
      const page = await read(url.href, first.pathname);
      const values = page.value ?? page.results;
      if (!Array.isArray(values)) throw new Error(`Expected a collection from ${url.pathname}.`);
      items.push(...values);
      next = page["@odata.nextLink"] ?? page["odata.nextLink"] ?? page.__next;
    }
    return items;
  }

  try {
    if (location.origin !== site.origin ||
        !(location.pathname.toLowerCase() === site.pathname.toLowerCase() ||
          location.pathname.toLowerCase().startsWith(`${site.pathname.toLowerCase()}/`))) {
      throw new Error(`Open ${siteUrl}/ in this tab, sign in, and run the script there.`);
    }

    const web = await read(`${apiPath}web?$select=Id,Title,Url`);
    if (web.Url?.replace(/\/$/, "").toLowerCase() !== siteUrl.toLowerCase()) {
      throw new Error("The API response is from a different SharePoint web.");
    }
    const exports = {};
    const inventory = [];
    for (const [title, file] of sources) {
      console.info(`Reading schema ${inventory.length + 1}/${sources.length}: ${title}`);
      try {
        const list = await read(
          `${apiPath}web/lists/getbytitle('${encodeTitle(title)}')` +
          "?$select=Id,Title,Description,BaseTemplate,BaseType,Hidden,ContentTypesEnabled,EnableAttachments,EnableVersioning,EnableMinorVersions,ForceCheckout,HasUniqueRoleAssignments,RootFolder/ServerRelativeUrl&$expand=RootFolder",
        );
        if (!/^[0-9a-f-]{36}$/i.test(list.Id)) throw new Error("Invalid list ID returned.");
        const base = `${apiPath}web/lists(guid'${list.Id}')`;
        const fields = (await collection(`${base}/fields?$select=*,SchemaXml`)).sort(sortBy("InternalName"));
        const views = [];
        for (const view of (await collection(`${base}/views`)).sort(sortBy("Id"))) {
          if (!/^[0-9a-f-]{36}$/i.test(view.Id)) throw new Error("Invalid view ID returned.");
          views.push({
            properties: view,
            fields: await read(`${base}/views(guid'${view.Id}')/viewfields`),
          });
        }
        const contentTypes = [];
        for (const type of (await collection(`${base}/contenttypes`)).sort(sortBy("StringId"))) {
          const id = type.StringId ?? type.Id?.StringValue;
          if (!/^0x[0-9a-f]+$/i.test(id ?? "")) throw new Error("Invalid content type ID returned.");
          contentTypes.push({
            properties: type,
            fieldLinks: (await collection(`${base}/contenttypes('${id}')/fieldlinks`)).sort(sortBy("Name")),
          });
        }
        exports[file] = clean({ schemaVersion: 1, siteUrl, list, fields, contentTypes, views });
        inventory.push({ title: list.Title, id: list.Id, file, fieldCount: fields.length });
      } catch (error) {
        throw new Error(`Failed to export "${title}": ${error.message}`, { cause: error });
      }
    }

    const bundle = {
      manifest: { schemaVersion: 1, exportedAtUtc: new Date().toISOString(), site: clean(web), sources: inventory },
      exports,
    };
    const blob = new Blob([JSON.stringify(bundle, null, 2) + "\n"], { type: "application/json" });
    const objectUrl = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = objectUrl;
    link.download = "mwc-schema-export.json";
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(objectUrl), 60000);
    console.info(`Export ready: ${inventory.length} schemas. Check your downloads for mwc-schema-export.json.`);
  } catch (error) {
    console.error("Schema export stopped; no download was created.", error);
    throw error;
  }
})();
