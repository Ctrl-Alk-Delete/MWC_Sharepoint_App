const { test, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ts = require('typescript');
const { JSDOM } = require('jsdom');
const dom = new JSDOM('<!doctype html><html><body><div id="app"></div></body></html>', { url: 'https://midwestwc.sharepoint.com/sites/MWC/SitePages/Job-Workspace.aspx?jobId=7' });
global.window = dom.window; global.document = dom.window.document;
Object.defineProperty(global, 'navigator', { value: dom.window.navigator, configurable: true });
global.IS_REACT_ACT_ENVIRONMENT = true;
const media = { matches: false, listeners: new Set(), addEventListener(event, callback) { this.listeners.add(callback); }, removeEventListener(event, callback) { this.listeners.delete(callback); } };
window.matchMedia = () => media;
const compile = (module, file) => module._compile(ts.transpileModule(fs.readFileSync(file, 'utf8'), {
  compilerOptions: { target: ts.ScriptTarget.ES2020, module: ts.ModuleKind.CommonJS, jsx: ts.JsxEmit.React }
}).outputText, file);
require.extensions['.ts'] = compile; require.extensions['.tsx'] = compile;
require.extensions['.scss'] = module => { module.exports = { default: { operations: 'operations' } }; };
const React = require('react');
const { createRoot } = require('react-dom/client');
const Operations = require('../src/webparts/operations/components/Operations.tsx').default;
const { defaultConfig: config } = require('../src/webparts/operations/data/defaultConfig.ts');
const permissions = { High: '0', Low: '7' };
const job = { Id: 7, Job_x0020_Number: '00127', Job_x0020_Name: 'Test Library', Status: '1 Drafting', FileRef: config.jobsRoot + '/Test Library', FileDirRef: config.jobsRoot, ContentTypeId: config.jobContentTypeId, EffectiveBasePermissions: permissions, 'odata.etag': '"3"' };
const calls = [];
const service = {
  jobs: async (search, completed, next) => { calls.push(['jobs', search, completed, next]); return { items: [job], next: next ? undefined : 'page2' }; },
  job: async () => job,
  metadata: async () => ({ statuses: ['1 Drafting', '5 Complete'], drafters: ['Ryan M'], notesPermissions: permissions }),
  validateAssociation: async () => {},
  documents: async folder => { calls.push(['documents', folder]); return { items: folder === job.FileRef ? [{ Id: 10, FileLeafRef: 'Drawings', FileRef: job.FileRef + '/Drawings', FSObjType: 1 }, { Id: 11, FileLeafRef: 'Plan.pdf', FileRef: job.FileRef + '/Plan.pdf', FSObjType: 0 }] : [] }; },
  notes: async () => ({ items: [{ Id: 19, JobNumber: '00127', Note: 'Original note', Resolution: '', Hide: false, EffectiveBasePermissions: permissions }, { Id: 20, JobNumber: '00127', Note: 'Hidden text', Resolution: '', Hide: true, EffectiveBasePermissions: permissions }] }),
  saveJob: async (...args) => { calls.push(['saveJob', ...args]); },
  saveNote: async (...args) => { calls.push(['saveNote', ...args]); }
};
let root;
const container = document.getElementById('app');
const flush = async () => { await React.act(async () => { await new Promise(resolve => setTimeout(resolve, 0)); }); };
async function mount(props = {}) {
  root = createRoot(container);
  await React.act(async () => { root.render(React.createElement(Operations, { config, service, mode: 'workspace', userDisplayName: 'Test User', editingEnabled: true, ...props })); });
  await flush();
}
const button = text => [...container.querySelectorAll('button')].find(node => node.textContent === text);
async function click(node) { assert.ok(node, 'Expected control missing'); await React.act(async () => node.click()); await flush(); }
async function input(node, value) {
  await React.act(async () => {
    const prototype = node.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
    Object.getOwnPropertyDescriptor(prototype, 'value').set.call(node, value);
    node.dispatchEvent(new window.Event('input', { bubbles: true }));
  });
}
async function resize(readonly) { await React.act(async () => { media.matches = readonly; media.listeners.forEach(callback => callback()); }); }
afterEach(async () => {
  if (root) await React.act(async () => root.unmount());
  root = undefined; media.matches = false; calls.length = 0;
});

test('home renders jobs and all navigation; search, completed filter, and paging reach service', async () => {
  await mount({ mode: 'home' });
  assert.match(container.textContent, /Test Library/);
  assert.equal(container.querySelectorAll('nav[aria-label="Workflows"] a').length, 4);
  assert.equal(container.querySelectorAll('nav[aria-label="Reference links"] a').length, 4);
  assert.equal(new URL(container.querySelector('.jobLink').href).searchParams.get('jobId'), '7');
  await input(container.querySelector('input[type=search]'), '00127');
  await click(button('Search jobs'));
  assert.ok(calls.some(call => call[0] === 'jobs' && call[1] === '00127'));
  await click(container.querySelector('input[type=checkbox]'));
  assert.ok(calls.some(call => call[0] === 'jobs' && call[2]));
  await click(button('Load more'));
  assert.ok(calls.some(call => call[0] === 'jobs' && call[3] === 'page2'));
});
test('job opens its files immediately and supports nested folder navigation', async () => {
  await mount();
  assert.ok(calls.some(call => call[0] === 'documents' && call[1] === job.FileRef));
  assert.match(container.textContent, /Plan.pdf/);
  await click(button('Drawings →'));
  assert.ok(calls.some(call => call[1] === job.FileRef + '/Drawings'));
  await click(button('Up one folder'));
  assert.match(container.textContent, /Plan.pdf/);
});
test('mobile blocks editing while keeping native links; desktop drafts survive resize', async () => {
  await mount(); await click(button('Edit job details'));
  const name = container.querySelector('.editForm input');
  await input(name, 'Draft retained');
  await resize(true);
  assert.equal(button('Save job'), undefined);
  assert.equal(button('Add note'), undefined);
  assert.equal(name.matches(':disabled'), true);
  assert.equal(container.querySelectorAll('nav[aria-label="Job-related workflows"] a').length, 3);
  await resize(false);
  assert.equal(name.value, 'Draft retained');
  await click(button('Save job'));
  assert.equal(calls.find(call => call[0] === 'saveJob')[2].Job_x0020_Name, 'Draft retained');
});
test('save conflicts preserve job draft and display comparison link', async () => {
  await mount({ service: { ...service, saveJob: async () => { throw new Error('Someone changed this record.'); } } });
  await click(button('Edit job details')); await input(container.querySelector('.editForm input'), 'Keep this draft');
  await click(button('Save job'));
  assert.equal(container.querySelector('.editForm input').value, 'Keep this draft');
  assert.match(container.querySelector('[role=alert]').textContent, /Someone changed/);
  assert.ok(container.querySelector('.editForm a[target=_blank]'));
});
test('notes default to visible records and allow adding text on desktop', async () => {
  await mount(); assert.ok(!container.textContent.includes('Hidden text'));
  await click(container.querySelector('#notesHeading').closest('section').querySelector('input[type=checkbox]'));
  assert.match(container.textContent, /Hidden text/);
  await click(button('Add note')); await input(container.querySelector('.editForm textarea'), 'New note');
  await click(button('Save note'));
  assert.equal(calls.find(call => call[0] === 'saveNote')[2].Note, 'New note');
});
test('permission denial and duplicate job number suppress edit actions', async () => {
  await mount({ service: { ...service, job: async () => ({ ...job, EffectiveBasePermissions: { High: '0', Low: '1' } }), validateAssociation: async () => { throw new Error('Duplicate Job Number'); } } });
  assert.equal(button('Edit job details'), undefined);
  assert.equal(button('Add note'), undefined);
  assert.equal(button('Edit note #19'), undefined);
  assert.match(container.textContent, /Duplicate Job Number/);
});
