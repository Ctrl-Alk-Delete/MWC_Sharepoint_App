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
window.HTMLDialogElement.prototype.showModal = function () { this.setAttribute('open', ''); };
window.HTMLDialogElement.prototype.close = function () { this.removeAttribute('open'); };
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
  documents: async (_job, folder) => { calls.push(['documents', folder]); return { items: folder === job.FileRef ? [{ Id: 10, FileLeafRef: 'Drawings', FileRef: job.FileRef + '/Drawings', FSObjType: 1 }, { Id: 11, FileLeafRef: 'Plan.pdf', FileRef: job.FileRef + '/Plan.pdf', FSObjType: 0 }] : [] }; },
  fileActions: async (_job, file) => ({ previewUrl: file.FileLeafRef.endsWith('.pdf') ? 'https://midwestwc.sharepoint.com/sites/MWC/_layouts/15/WopiFrame.aspx?action=view' : undefined, browserUrl: 'https://midwestwc.sharepoint.com/view', downloadUrl: 'https://midwestwc.sharepoint.com/download' }),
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
const button = text => [...container.querySelectorAll('button')].find(node => node.textContent === text && !node.closest('dialog:not([open])'));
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
  await click(button('Job Documents'));
  assert.match(container.textContent, /Plan.pdf/);
});
test('mobile blocks editing while keeping native links; desktop drafts survive resize', async () => {
  await mount(); await click(button('Edit job'));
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
  await click(button('Edit job')); await input(container.querySelector('.editForm input'), 'Keep this draft');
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
  assert.equal(button('Edit job'), undefined);
  assert.equal(button('Add note'), undefined);
  assert.equal(button('Edit note #19'), undefined);
  assert.match(container.textContent, /Duplicate Job Number/);
});

test('home has compact navigation before the eight-column job table and no installation-date column', async () => {
  await mount({ mode: 'home' });
  assert.deepEqual([...container.querySelectorAll('.jobsTable th')].map(node => node.textContent), ['Job Number', 'Job Name', 'Status', 'Quartz', 'Tax', 'In-Walls', 'Note', 'Directions']);
  assert.ok(container.querySelector('.navigationStrip').compareDocumentPosition(container.querySelector('#jobsHeading')) & window.Node.DOCUMENT_POSITION_FOLLOWING);
  assert.equal(container.querySelector('.hero'), null);
});
test('narrow home uses stacked cards and preserves literal No versus blank values', async () => {
  await mount({ mode: 'home', service: { ...service, jobs: async () => ({ items: [{ ...job, Job_x0020_Name: '', FileLeafRef: 'Actual job folder', Quartz: 'No', Tax: 'No Tax', In_x002d_Wall: '', Note: 'Long note '.repeat(30) }] }) } });
  await resize(true);
  assert.equal(container.querySelector('table'), null);
  assert.match(container.querySelector('.jobCard').textContent, /Actual job folder/);
  const values = [...container.querySelectorAll('.classifications dd')].map(node => node.textContent);
  assert.deepEqual(values, ['No', 'No Tax', 'Not set']);
  const toggle = button('Show more'); await click(toggle); assert.equal(toggle.getAttribute('aria-expanded'), 'true');
});
test('header consolidates details and address while keeping directions external', async () => {
  await mount({ service: { ...service, job: async () => ({ ...job, Street_x0020_Address: '100 Main Street', City: 'Chicago', State: 'IL', Zip: '60601', Drafter: 'Ryan M', Quartz: 'Quartz', Tax: 'No Tax' }) } });
  assert.equal(container.querySelector('#overviewHeading'), null);
  assert.match(container.querySelector('.jobHeader address').textContent, /100 Main StreetChicago, IL, 60601/);
  const direction = container.querySelector('.jobHeader a.directions'); assert.equal(direction.target, '_blank');
  assert.equal(new URL(direction.href).hostname, 'www.google.com');
  assert.match(container.querySelector('.backLink').textContent, /Back to Operations Home/);
});
test('load-more failure keeps rows and retries the same continuation without restarting', async () => {
  let fail = true;
  const requests = [];
  const jobs = async (_search, _completed, next) => {
    requests.push(next);
    if (next && fail) { fail = false; throw new Error('SharePoint busy'); }
    return next ? { items: [{ ...job, Id: 8, Job_x0020_Name: 'Second job' }, job] } : { items: [job], next: 'continuation-100' };
  };
  await mount({ mode: 'home', service: { ...service, jobs } }); await click(button('Load more'));
  assert.match(container.textContent, /Test Library/); assert.ok(button('Retry load more')); assert.equal(button('Retry loading'), undefined);
  await click(button('Retry load more'));
  assert.deepEqual(requests, [undefined, 'continuation-100', 'continuation-100']);
  assert.equal(container.querySelectorAll('tbody tr').length, 2);
});
test('100 initial jobs and two further continuations render once per job; changing search resets results', async () => {
  const jobs = async (search, _completed, next) => search ? { items: [{ ...job, Id: 999, Job_x0020_Name: 'Search result' }] }
    : { items: Array.from({ length: 100 }, (_, index) => ({ ...job, Id: index + 1 + (next ? Number(next) : 0) })), next: !next ? '100' : next === '100' ? '200' : undefined };
  await mount({ mode: 'home', service: { ...service, jobs } });
  assert.equal(container.querySelectorAll('tbody tr').length, 100);
  await click(button('Load more')); await click(button('Load more'));
  assert.equal(container.querySelectorAll('tbody tr').length, 300);
  await input(container.querySelector('input[type=search]'), 'Search'); await click(button('Search jobs'));
  assert.equal(container.querySelectorAll('tbody tr').length, 1); assert.match(container.textContent, /Search result/);
});
test('file name opens a preview with explicit actions, Escape closes it and restores focus', async () => {
  await mount(); const open = button('Plan.pdf'); open.focus(); await click(open);
  const dialog = container.querySelector('dialog[open]'); assert.ok(dialog);
  assert.match(dialog.querySelector('iframe').title, /Read-only preview of Plan.pdf/);
  assert.deepEqual([...dialog.querySelectorAll('.fileActions a')].map(node => node.textContent), ['Open in new tab ↗', 'Download']);
  await React.act(async () => dialog.dispatchEvent(new window.Event('cancel', { bubbles: false, cancelable: true })));
  assert.equal(container.querySelector('dialog[open]'), null); assert.equal(document.activeElement, open);
});
test('unsupported preview explains the fallback without silently starting a download', async () => {
  await mount({ service: { ...service, fileActions: async () => ({ browserUrl: 'https://midwestwc.sharepoint.com/view', downloadUrl: 'https://midwestwc.sharepoint.com/download' }) } });
  await click(button('Plan.pdf'));
  const dialog = container.querySelector('dialog[open]'); assert.match(dialog.textContent, /embedded preview is unavailable/);
  assert.equal(dialog.querySelector('iframe'), null); assert.ok(dialog.querySelector('a[target=_blank]'));
});
test('side panel can close and reopen without discarding the draft', async () => {
  await mount(); await click(button('Edit job'));
  const editor = container.querySelector('dialog[open]'); await input(editor.querySelector('input'), 'Draft kept after closing');
  await click(editor.querySelector('.modalHeading button')); await click(button('Edit job'));
  assert.equal(container.querySelector('dialog[open] input').value, 'Draft kept after closing');
});

test('multi-level breadcrumbs navigate to any ancestor but never show a parent above the job', async () => {
  const documents = async (_job, folder) => {
    calls.push(['documents', folder]);
    return { items: folder === job.FileRef ? [{ Id: 10, FileLeafRef: 'Drawings', FileRef: folder + '/Drawings', FSObjType: 1 }]
      : folder.endsWith('/Drawings') ? [{ Id: 12, FileLeafRef: 'Approved', FileRef: folder + '/Approved', FSObjType: 1 }] : [] };
  };
  await mount({ service: { ...service, documents } });
  await click(button('Drawings →')); await click(button('Approved →'));
  const crumbs = container.querySelector('nav[aria-label="Job documents path"]');
  assert.equal(crumbs.querySelector('[aria-current=page]').textContent, 'Approved');
  assert.deepEqual([...crumbs.querySelectorAll('button')].map(node => node.textContent), ['Job Documents', 'Drawings']);
  await click(button('Drawings'));
  assert.equal(calls.filter(call => call[0] === 'documents').at(-1)[1], job.FileRef + '/Drawings');
  await click(button('Job Documents'));
  assert.equal(crumbs.querySelectorAll('button').length, 0);
});
