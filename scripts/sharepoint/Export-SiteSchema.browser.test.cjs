const { test } = require('node:test');
const assert = require('node:assert/strict');
const { readFileSync } = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');

const script = readFileSync(path.join(__dirname, 'Export-SiteSchema.browser.js'), 'utf8');
const config = JSON.parse(readFileSync(path.join(__dirname, 'sources.json'), 'utf8'));
const site = config.siteUrl;
const listId = '11111111-1111-1111-1111-111111111111';
const viewId = '22222222-2222-2222-2222-222222222222';

async function run(options = {}) {
  const state = { requests: [], downloads: 0, blob: null };
  let throttled = false;
  const response = (body, status = 200) => ({
    ok: status === 200, status,
    headers: { get: (name) => name === 'Content-Type' ? 'application/json' : null },
    json: async () => body,
  });
  const context = {
    location: new URL(options.location || `${site}/SitePages/Home.aspx`),
    URL: class extends URL {
      static createObjectURL(blob) { state.blob = blob; return 'blob:test'; }
      static revokeObjectURL() {}
    },
    Blob, AbortSignal,
    console: { info() {}, error() {} },
    setTimeout(callback, delay) { if (delay !== 60000) callback(); },
    document: {
      body: { appendChild() {} },
      createElement() { return { click() { state.downloads++; }, remove() {} }; },
    },
    fetch: async (url, init) => {
      state.requests.push(url);
      assert.equal(init.method, 'GET');
      assert.equal(init.credentials, 'same-origin');
      assert.equal(init.redirect, 'error');
      const parsed = new URL(url);
      assert.equal(parsed.origin, new URL(site).origin);
      assert.ok(!/\/(items|files|roleassignments)(\/|$)/i.test(parsed.pathname));
      if (options.throttle && !throttled) { throttled = true; return response({}, 429); }
      if (parsed.pathname.endsWith('/web')) return response({ Id: 'web', Title: 'MWC', Url: site });
      if (parsed.pathname.includes('getbytitle')) {
        const title = decodeURIComponent(parsed.pathname).match(/getbytitle\('(.+)'\)/)[1];
        if (title === options.failTitle) return response({}, 403);
        return response({ Id: listId, Title: title });
      }
      if (parsed.pathname.endsWith('/fields')) {
        if (parsed.searchParams.has('page')) return response({ value: [{ InternalName: 'Alpha', SchemaXml: '<Field />' }] });
        return response({
          value: [{ InternalName: 'Zulu', __metadata: { uri: 'transport' } }],
          'odata.nextLink': options.nextLink || `${parsed.pathname}?page=2`,
        });
      }
      if (parsed.pathname.endsWith('/viewfields')) return response({ Items: ['Zulu', 'Alpha'] });
      if (parsed.pathname.endsWith('/views')) return response({ value: [{ Id: viewId, Title: 'All Items' }] });
      if (parsed.pathname.endsWith('/contenttypes')) return response({ value: [{ StringId: '0x01' }] });
      if (parsed.pathname.endsWith('/fieldlinks')) return response({ value: [{ Name: 'Alpha', Required: true }] });
      throw new Error(`Unexpected request ${url}`);
    },
  };
  try { await vm.runInNewContext(script, context); }
  catch (error) { state.error = error; }
  if (state.blob) state.bundle = JSON.parse(await state.blob.text());
  return state;
}

test('exports exactly the ten configured sources, preserving schema details and field order', async () => {
  const result = await run();
  assert.ifError(result.error);
  assert.equal(result.downloads, 1);
  assert.deepEqual(result.bundle.manifest.sources.map(s => s.title), config.sources.map(s => s.title));
  assert.deepEqual(Object.keys(result.bundle.exports), config.sources.map(s => s.file));
  const schema = result.bundle.exports['active-projects.json'];
  assert.deepEqual(schema.fields.map(f => f.InternalName), ['Alpha', 'Zulu']);
  assert.equal(schema.fields[0].SchemaXml, '<Field />');
  assert.equal(schema.fields[1].__metadata, undefined);
  assert.deepEqual(schema.views[0].fields.Items, ['Zulu', 'Alpha']);
  assert.equal(schema.contentTypes[0].fieldLinks[0].Required, true);
});

test('requires the MWC site before making requests', async () => {
  const result = await run({ location: 'https://example.com/' });
  assert.match(result.error.message, /Open https/);
  assert.equal(result.requests.length, 0);
  assert.equal(result.downloads, 0);
});

test('does not download a partial export when a source is inaccessible', async () => {
  const result = await run({ failTitle: 'Products' });
  assert.match(result.error.message, /Products.*HTTP 403/);
  assert.equal(result.downloads, 0);
});

test('rejects cross-origin pagination before fetching it', async () => {
  const result = await run({ nextLink: 'https://example.com/_api/fields' });
  assert.match(result.error.message, /outside the requested resource/);
  assert.equal(result.downloads, 0);
});

test('rejects pagination into list items', async () => {
  const result = await run({ nextLink: `${site}/_api/web/lists(guid'${listId}')/items` });
  assert.match(result.error.message, /outside the requested resource/);
  assert.equal(result.downloads, 0);
});

test('retries throttling and completes', async () => {
  const result = await run({ throttle: true });
  assert.ifError(result.error);
  assert.equal(result.downloads, 1);
});
