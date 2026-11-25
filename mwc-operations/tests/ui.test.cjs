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
window.scrollTo = () => {};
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
  statusMetadata: async () => ({ choices: ['1 Drafting', '5 Complete'], required: false, readOnly: false }),
  saveJobStatus: async (job, status) => ({ ...job, Status: status, 'odata.etag': '"4"' }),
  jobs: async (search, completed, next) => { calls.push(['jobs', search, completed, next]); return { items: [job], next: next ? undefined : 'page2' }; },
  job: async () => job,
  metadata: async () => ({ statuses: ['1 Drafting', '5 Complete'], drafters: ['Ryan M'], notesPermissions: permissions, documentType: { choices: ['Architectural Drawings', 'Photos'], required: false, readOnly: false, fillIn: false } }),
  validateAssociation: async () => {},
  documents: async (_job, folder) => { calls.push(['documents', folder]); return { items: folder === job.FileRef ? [{ Id: 10, FileLeafRef: 'Drawings', FileRef: job.FileRef + '/Drawings', FSObjType: 1 }, { Id: 11, FileLeafRef: 'Plan.pdf', FileRef: job.FileRef + '/Plan.pdf', FSObjType: 0, EffectiveBasePermissions: permissions, 'odata.etag': '"4"' }] : [] }; },
  saveDocumentType: async (_job, file, value) => ({ ...file, Document_x0020_Type: value, Modified: '2026-11-24T12:00:00Z', 'odata.etag': '"5"' }),
  fileActions: async (_job, file) => ({ previewUrl: file.FileLeafRef.endsWith('.pdf') ? 'https://midwestwc.sharepoint.com/sites/MWC/_layouts/15/WopiFrame.aspx?action=view' : undefined, browserUrl: 'https://midwestwc.sharepoint.com/view', sharePointUrl: 'https://midwestwc.sharepoint.com/library' }),
  notes: async () => ({ items: [{ Id: 19, JobNumber: '00127', Note: 'Original note', Resolution: '', Hide: false, EffectiveBasePermissions: permissions }, { Id: 20, JobNumber: '00127', Note: 'Hidden text', Resolution: '', Hide: true, EffectiveBasePermissions: permissions }] }),
  saveJob: async (...args) => { calls.push(['saveJob', ...args]); },
  saveNote: async (...args) => { calls.push(['saveNote', ...args]); }
};
let root;
const container = document.getElementById('app');
const flush = async () => { await React.act(async () => { await new Promise(resolve => setTimeout(resolve, 0)); }); };
async function mount(props = {}) {
  const initial = props.initialUrl || (props.mode === 'home' ? '/sites/MWC/SitePages/Operations-Home.aspx' : '/sites/MWC/SitePages/Job-Workspace.aspx?jobId=7');
  window.history.replaceState({}, '', initial);
  root = createRoot(container);
  await React.act(async () => { root.render(React.createElement(Operations, { config, service, mode: 'workspace', userDisplayName: 'Test User', editingEnabled: true, ...props })); });
  await flush();
}
const button = text => [...container.querySelectorAll('button')].find(node => node.textContent === text && !node.closest('[hidden], dialog:not([open])'));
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
  await mount({ mode: 'home', service: { ...service, jobs } });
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
  assert.deepEqual([...dialog.querySelectorAll('.fileActions a')].map(node => node.textContent), ['Open in new tab ↗']);
  await React.act(async () => dialog.dispatchEvent(new window.Event('cancel', { bubbles: false, cancelable: true })));
  assert.equal(container.querySelector('dialog[open]'), null); assert.equal(document.activeElement, open);
});
test('unsupported preview explains the fallback without silently starting a download', async () => {
  await mount({ service: { ...service, fileActions: async () => ({ browserUrl: 'https://midwestwc.sharepoint.com/view', sharePointUrl: 'https://midwestwc.sharepoint.com/library' }) } });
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

async function waitHistory() { await React.act(async () => { await new Promise(resolve => setTimeout(resolve, 45)); }); await flush(); }
async function traverse(method) { await React.act(async () => { window.history[method](); await new Promise(resolve => setTimeout(resolve, 45)); }); await flush(); }
async function openOverlay(props = {}) {
  await mount({ mode: 'home', ...props });
  const link = container.querySelector('.jobLink'); link.focus(); await click(link); return link;
}

test('job click opens a single overlay without fetching or resetting Home again', async () => {
  let jobsRead = 0, jobRead = 0;
  const selectedService = { ...service, jobs: async (...args) => { jobsRead++; return service.jobs(...args); }, job: async () => { jobRead++; return job; } };
  await mount({ mode: 'home', service: selectedService });
  assert.equal(jobRead, 0); assert.equal(jobsRead, 2);
  const search = container.querySelector('input[type=search]'); await input(search, '00127'); await click(button('Search jobs'));
  await click(container.querySelector('input[type=checkbox]'));
  const home = container.querySelector('.homeHeading'); const reads = jobsRead;
  const opener = container.querySelector('.jobLink'); opener.focus(); await click(opener);
  assert.equal(window.location.search, '?jobId=7'); assert.equal(container.querySelectorAll('dialog[open]').length, 1);
  assert.equal(jobRead, 1); assert.equal(jobsRead, reads);
  await click(button('Close workspace')); await waitHistory();
  assert.equal(container.querySelector('dialog[open]'), null); assert.equal(container.querySelector('.homeHeading'), home);
  assert.equal(search.value, '00127'); assert.equal(container.querySelector('input[type=checkbox]').checked, true);
  assert.equal(button('Load more'), undefined); assert.equal(jobsRead, reads); assert.equal(document.activeElement, opener);
});
test('plain job links intercept navigation while modified and middle clicks retain native link behavior', async () => {
  await mount({ mode: 'home' });
  const link = container.querySelector('.jobLink'); const href = link.href;
  assert.equal(link.getAttribute('data-interception'), 'off', 'SharePoint router must leave job links to the web part');
  for (const options of [{ ctrlKey: true }, { metaKey: true }, { shiftKey: true }, { button: 1 }]) {
    let intercepted;
    document.addEventListener('click', event => { intercepted = event.defaultPrevented; event.preventDefault(); }, { once: true });
    await React.act(async () => link.dispatchEvent(new window.MouseEvent('click', { bubbles: true, cancelable: true, ...options })));
    assert.equal(intercepted, false); assert.equal(window.location.search, '');
  }
  assert.equal(link.href, href); assert.match(href, /Job-Workspace.aspx\?jobId=7/);
  assert.equal(container.querySelector('nav[aria-label=Workflows] a').getAttribute('href'), config.workflowLinks[0].url.startsWith('http') ? config.workflowLinks[0].url : new URL(config.workflowLinks[0].url, config.siteUrl).href);
});
test('Back closes and Forward reopens a job opened from Home', async () => {
  await openOverlay(); await traverse('back');
  assert.equal(container.querySelector('dialog[open]'), null); assert.equal(window.location.search, '');
  await traverse('forward');
  assert.equal(container.querySelectorAll('dialog[open]').length, 1); assert.equal(window.location.search, '?jobId=7');
});
test('a directly linked Home restores its overlay and closes in place without losing other URL parameters', async () => {
  await mount({ mode: 'home', initialUrl: '/sites/MWC/SitePages/Operations-Home.aspx?view=team&jobId=7' });
  const historyLength = window.history.length;
  assert.ok(container.querySelector('.workspaceOverlay[open]'));
  await click(button('Close workspace')); await flush();
  assert.equal(window.location.search, '?view=team'); assert.equal(window.history.length, historyLength);
  assert.equal(container.querySelector('dialog[open]'), null);
});
test('editor and file preview replace the embedded view without nested dialogs and retain folders', async () => {
  await openOverlay(); await click(button('Drawings →'));
  const folderReads = calls.filter(call => call[0] === 'documents').length;
  await click(button('Edit job'));
  assert.equal(container.querySelectorAll('dialog[open]').length, 1);
  assert.ok(container.querySelector('.workspaceSurface .editForm')); assert.ok(button('← Back to job'));
  await input(container.querySelector('.workspaceSurface input'), 'Kept job draft'); await click(button('← Back to job'));
  assert.equal(container.querySelector('nav[aria-label="Job documents path"] [aria-current]').textContent, 'Drawings');
  assert.equal(calls.filter(call => call[0] === 'documents').length, folderReads);
  await click(button('Job Documents')); await click(button('Plan.pdf'));
  assert.equal(container.querySelectorAll('dialog[open]').length, 1); assert.ok(container.querySelector('.workspaceSurface iframe'));
  await click(button('← Back to job')); assert.equal(container.querySelector('iframe'), null);
  await click(button('Edit job')); assert.equal(container.querySelector('.workspaceSurface input').value, 'Kept job draft');
});
test('closing a dirty overlay offers Keep editing or Discard changes, including kept hidden drafts', async () => {
  await openOverlay(); await click(button('Edit job')); await input(container.querySelector('.workspaceSurface input'), 'Unsaved');
  await click(button('← Back to job')); await click(button('Close workspace'));
  assert.match(container.querySelector('.discardConfirmation').textContent, /Unsaved changes/);
  assert.equal(container.querySelectorAll('dialog[open]').length, 1);
  await click(button('Keep editing')); await click(button('Edit job'));
  assert.equal(container.querySelector('.workspaceSurface input').value, 'Unsaved');
  await click(button('Close workspace')); await click(button('Discard changes')); await waitHistory();
  assert.equal(container.querySelector('dialog[open]'), null); assert.equal(window.location.search, '');
});
test('dirty browser Back restores the selected route before confirmation and preserves Forward history', async () => {
  await openOverlay(); await click(button('Edit job')); await input(container.querySelector('.workspaceSurface input'), 'Back draft');
  const length = window.history.length;
  await traverse('back');
  assert.equal(window.location.search, '?jobId=7'); assert.ok(button('Keep editing')); assert.equal(window.history.length, length);
  await click(button('Keep editing')); assert.equal(container.querySelector('.workspaceSurface input').value, 'Back draft');
  await traverse('back'); await click(button('Discard changes')); await waitHistory();
  assert.equal(window.location.search, ''); assert.equal(container.querySelector('dialog[open]'), null);
  await traverse('forward'); assert.equal(window.location.search, '?jobId=7'); assert.ok(container.querySelector('dialog[open]'));
});
test('note drafts survive returning to the job and are protected on close and unload', async () => {
  await openOverlay(); await click(button('Add note')); await input(container.querySelector('.workspaceSurface textarea'), 'New kept note');
  assert.equal(container.querySelectorAll('dialog[open]').length, 1);
  await click(button('← Back to job')); assert.ok(button('Resume note draft'));
  const unload = new window.Event('beforeunload', { cancelable: true }); window.dispatchEvent(unload); assert.equal(unload.defaultPrevented, true);
  await click(button('Close workspace')); await click(button('Keep editing')); await click(button('Resume note draft'));
  assert.equal(container.querySelector('.workspaceSurface textarea').value, 'New kept note');
  await click(button('Discard draft')); await click(button('Close workspace')); await waitHistory();
  const cleanUnload = new window.Event('beforeunload', { cancelable: true }); window.dispatchEvent(cleanUnload); assert.equal(cleanUnload.defaultPrevented, false);
});
test('successful editing marks retained Home results stale until an explicit refresh', async () => {
  await openOverlay(); const reads = calls.filter(call => call[0] === 'jobs').length;
  await click(button('Edit job')); await input(container.querySelector('.workspaceSurface input'), 'Saved'); await click(button('Save job'));
  assert.equal(calls.filter(call => call[0] === 'jobs').length, reads);
  await click(button('Close workspace')); await waitHistory();
  assert.ok(button('Refresh jobs')); await click(button('Refresh jobs'));
  assert.equal(calls.filter(call => call[0] === 'jobs').length, reads + 2); assert.equal(button('Refresh jobs'), undefined);
});
test('save-in-progress blocks close and browser Back; failure keeps the protected draft', async () => {
  let failSave;
  await openOverlay({ service: { ...service, saveJob: () => new Promise((_resolve, reject) => { failSave = reject; }) } });
  await click(button('Edit job')); await input(container.querySelector('.workspaceSurface input'), 'Pending save'); await click(button('Save job'));
  assert.equal(button('Close workspace').disabled, true);
  await traverse('back'); assert.equal(window.location.search, '?jobId=7'); assert.ok(container.querySelector('dialog[open]'));
  await React.act(async () => failSave(new Error('Save conflict'))); await flush();
  assert.equal(container.querySelector('.workspaceSurface input').value, 'Pending save'); assert.match(container.textContent, /Save conflict/);
  await click(button('Close workspace')); assert.ok(button('Keep editing'));
});
test('native same-window workflow navigation is cancelled when drafts need a decision', async () => {
  await openOverlay(); await click(button('Edit job')); await input(container.querySelector('.workspaceSurface input'), 'Workflow draft'); await click(button('← Back to job'));
  const link = container.querySelector('nav[aria-label="Job-related workflows"] a');
  const event = new window.MouseEvent('click', { bubbles: true, cancelable: true });
  await React.act(async () => link.dispatchEvent(event)); await flush();
  assert.equal(event.defaultPrevented, true); assert.ok(button('Keep editing'));
  await click(button('Keep editing')); await click(button('Edit job'));
  assert.equal(container.querySelector('.workspaceSurface input').value, 'Workflow draft');
});
test('Escape returns from preview before closing the overlay, and cleanup releases the iframe', async () => {
  await openOverlay(); await click(button('Plan.pdf')); const dialog = container.querySelector('dialog[open]'); assert.ok(dialog.querySelector('iframe'));
  await React.act(async () => dialog.dispatchEvent(new window.Event('cancel', { cancelable: true }))); await flush();
  assert.equal(container.querySelector('iframe'), null); assert.ok(container.querySelector('.workspaceOverlay[open]'));
  await React.act(async () => dialog.dispatchEvent(new window.Event('cancel', { cancelable: true }))); await waitHistory();
  assert.equal(container.querySelector('dialog[open]'), null);
});
test('mobile embedded workspace remains read-only while its URL and full-page option remain available', async () => {
  await openOverlay(); await resize(true);
  assert.equal(button('Edit job'), undefined); assert.equal(button('Add note'), undefined);
  assert.equal(window.location.search, '?jobId=7');
  const full = container.querySelector('.workspaceToolbar a'); assert.equal(full.target, '_blank'); assert.match(full.href, /Job-Workspace.aspx\?jobId=7/);
});

test('progressive jobs render the first batch before the next response and stop automatically at 100', async () => {
  const waiting = []; const requests = [];
  const jobs = (_search, _completed, next) => { requests.push(next); return new Promise(resolve => waiting.push(resolve)); };
  await mount({ mode: 'home', service: { ...service, jobs } });
  assert.equal(container.querySelectorAll('.jobPlaceholder').length, 5);
  const resolveBatch = async offset => { await React.act(async () => waiting.shift()({ items: Array.from({ length: 20 }, (_, index) => ({ ...job, Id: offset + index + 1 })), next: String(offset + 20) })); await flush(); };
  await resolveBatch(0);
  assert.equal(container.querySelectorAll('.jobLink').length, 20); assert.equal(requests.length, 2);
  for (const offset of [20, 40, 60, 80]) await resolveBatch(offset);
  assert.equal(container.querySelectorAll('.jobLink').length, 100); assert.equal(requests.length, 5);
  await click(button('Load more')); assert.equal(requests.length, 6);
  await resolveBatch(100); assert.equal(container.querySelectorAll('.jobLink').length, 120); assert.equal(requests.length, 6);
});

test('workspace pauses automatic continuation and resumes on close without refetching rows', async () => {
  let finishSecond; const requests = [];
  const jobs = async (_search, _completed, next) => {
    requests.push(next);
    if (next === 'second') return new Promise(resolve => { finishSecond = resolve; });
    return { items: [{ ...job, Id: next ? 8 : 7 }], next: next ? undefined : 'second' };
  };
  await openOverlay({ service: { ...service, jobs } });
  await React.act(async () => finishSecond({ items: [{ ...job, Id: 8 }], next: 'third' })); await flush();
  assert.deepEqual(requests, [undefined, 'second']);
  await click(button('Close workspace')); await waitHistory();
  assert.deepEqual(requests, [undefined, 'second', 'third']);
  assert.equal(container.querySelectorAll('.jobLink').length, 2);
});

test('changing search ignores an old continuation and keeps only new results', async () => {
  let oldResponse;
  const jobs = async (search, _completed, next) => search ? { items: [{ ...job, Id: 99, Job_x0020_Name: 'New search' }] }
    : next ? new Promise(resolve => { oldResponse = resolve; }) : { items: [job], next: 'old' };
  await mount({ mode: 'home', service: { ...service, jobs } });
  await input(container.querySelector('input[type=search]'), 'New'); await click(button('Search jobs'));
  await React.act(async () => oldResponse({ items: [{ ...job, Id: 88 }], next: 'obsolete' })); await flush();
  assert.equal(container.querySelectorAll('.jobLink').length, 1); assert.match(container.querySelector('.jobLink').textContent, /New search/);
});

const classificationButton = () => container.querySelector('button[aria-label="Edit Document Type for Plan.pdf"]');
async function classify(value) {
  await React.act(async () => { const select = container.querySelector('.classificationEditor select'); select.value = value; select.dispatchEvent(new window.Event('change', { bubbles: true })); });
}
test('document table has accessible icons first and files-only inline classification with row refresh', async () => {
  await mount();
  assert.deepEqual([...container.querySelectorAll('[aria-label="Job documents"] th')].map(node => node.textContent), ['Type', 'Name', 'Document Type', 'Modified', 'Actions']);
  assert.ok(container.querySelector('[role=img][aria-label=Folder]')); assert.ok(container.querySelector('[role=img][aria-label=PDF]'));
  assert.equal(container.querySelectorAll('button[aria-label^="Edit Document Type"]').length, 1);
  const reads = calls.filter(call => call[0] === 'documents').length;
  await click(classificationButton()); await classify('Photos'); await click(button('Save'));
  assert.match(classificationButton().textContent, /Photos/);
  assert.equal(document.activeElement, classificationButton());
  assert.match(container.querySelector('[aria-label="Job documents"]').textContent, /Nov 24, 2026/);
  assert.equal(calls.filter(call => call[0] === 'documents').length, reads);
});

test('classification failed save retains draft, guards folder navigation and survives resizing', async () => {
  await openOverlay({ service: { ...service, saveDocumentType: async () => { throw new Error('Someone changed this file'); } } });
  await click(classificationButton()); await classify('Photos'); await click(button('Save'));
  assert.match(container.textContent, /Someone changed this file/);
  await resize(true); assert.equal(container.querySelector('.classificationEditor select').value, 'Photos'); assert.equal(button('Save').disabled, true);
  await resize(false); await click(button('Drawings →'));
  assert.ok(button('Keep editing')); await click(button('Keep editing')); assert.equal(container.querySelector('.classificationEditor select').value, 'Photos');
  await click(button('Close workspace')); assert.ok(button('Discard changes')); await click(button('Keep editing'));
  await click(button('Drawings →')); await click(button('Discard changes'));
  assert.equal(container.querySelector('.classificationEditor'), null); assert.match(container.textContent, /No files or folders here/);
});

test('classification saving blocks close and folder changes, mobile and denied permissions cannot edit', async () => {
  let finish;
  await openOverlay({ service: { ...service, saveDocumentType: async (_job, file, value) => new Promise(resolve => { finish = () => resolve({ ...file, Document_x0020_Type: value }); }) } });
  await click(classificationButton()); await classify('Photos'); await click(button('Save'));
  assert.equal(button('Close workspace').disabled, true); assert.equal(button('Drawings →').disabled, true);
  await React.act(async () => finish()); await flush();
  await resize(true); assert.equal(classificationButton(), null);
  await resize(false); assert.ok(classificationButton());
});

test('legacy classification remains selectable, Cancel clears drafts, and denied files have no editor', async () => {
  const documents = async () => ({ items: [
    { Id: 11, FileLeafRef: 'Plan.pdf', FileRef: job.FileRef + '/Plan.pdf', FSObjType: 0, Document_x0020_Type: 'Legacy class', EffectiveBasePermissions: permissions },
    { Id: 12, FileLeafRef: 'Denied.pdf', FileRef: job.FileRef + '/Denied.pdf', FSObjType: 0, Document_x0020_Type: 'Photos', EffectiveBasePermissions: { High: '0', Low: '1' } }
  ] });
  await mount({ service: { ...service, documents } });
  assert.equal(container.querySelectorAll('button[aria-label^="Edit Document Type"]').length, 1);
  await click(classificationButton()); assert.equal(container.querySelector('.classificationEditor select').value, 'Legacy class');
  await classify('Photos'); await click(button('Cancel')); assert.match(classificationButton().textContent, /Legacy class/);
  const unload = new window.Event('beforeunload', { cancelable: true }); window.dispatchEvent(unload); assert.equal(unload.defaultPrevented, false);
});

test('all file icon families are labelled without altering folder or preview actions', async () => {
  const files = ['a.docx', 'a.xlsx', 'a.pptx', 'a.jpg', 'a.dwg', 'a.unknown'];
  await mount({ service: { ...service, documents: async () => ({ items: files.map((name, index) => ({ Id: index + 40, FileLeafRef: name, FileRef: job.FileRef + '/' + name, FSObjType: 0 })) }) } });
  assert.deepEqual([...container.querySelectorAll('.fileTypeIcon')].map(node => node.getAttribute('aria-label')), ['Word', 'Excel', 'PowerPoint', 'Image', 'CAD', 'File']);
  assert.equal(container.querySelectorAll('[aria-label="Job documents"] tbody button').length, 12);
});

test('unavailable previews explain lookup failure and viewing actions bypass SharePoint interception', async () => {
  await mount({ service: { ...service, fileActions: async () => ({ browserUrl: config.siteUrl + '/view', sharePointUrl: config.siteUrl + '/library', previewMessage: 'SharePoint did not return a viewing URL for this file.' }) } });
  await click(button('Plan.pdf'));
  const preview = container.querySelector('dialog[open]');
  assert.match(preview.textContent, /did not return a viewing URL/);
  assert.ok([...preview.querySelectorAll('.fileActions a')].every(link => link.getAttribute('data-interception') === 'off'));
});

test('preview omits native edit action and default-app instructions, retaining the new-tab action', async () => {
  await mount(); await click(button('Plan.pdf'));
  const preview = container.querySelector('dialog[open]');
  const view = preview.querySelector('.fileActions a');
  assert.equal(view.getAttribute('target'), '_blank'); assert.equal(view.getAttribute('data-interception'), 'off');
  assert.doesNotMatch(preview.textContent, /Edit in SharePoint|To edit in your default app|PDF pilot:/);
  assert.equal([...preview.querySelectorAll('a,button')].some(node => node.textContent === 'Download'), false);
});

test('Windows desktop PDF handoff is a prepared link, preserves workspace, and hides during narrow resizing', async () => {
  Object.defineProperty(navigator, 'platform', { value: 'Win32', configurable: true });
  try {
    await openOverlay({ service: { ...service, fileActions: async () => ({ browserUrl: config.siteUrl + '/view', sharePointUrl: config.siteUrl + '/library', pdfAppUrl: 'odopen://openFile/?fileId=test' }) } });
    await click(button('Plan.pdf'));
    const link = [...container.querySelectorAll('.fileActions a')].find(node => node.textContent === 'Open in app');
    assert.ok(link); assert.equal(link.getAttribute('data-interception'), 'off'); assert.equal(link.getAttribute('target'), null);
    assert.match(link.getAttribute('href'), /^odopen:/); assert.doesNotMatch(container.textContent, /PDF pilot:|To edit in your default app|Edit in SharePoint/);
    const fullPage = container.querySelector('.workspaceToolbar a');
    assert.equal(fullPage.textContent, 'Open full page workspace ↗');
    assert.equal(fullPage.getAttribute('target'), '_blank');
    let prevented;
    document.addEventListener('click', event => { prevented = event.defaultPrevented; event.preventDefault(); }, { once: true });
    await React.act(async () => link.click());
    assert.equal(prevented, false); assert.equal(container.querySelectorAll('dialog[open]').length, 1);
    await resize(true); assert.equal([...container.querySelectorAll('.fileActions a')].some(node => node.textContent === 'Open in app'), false);
    await resize(false); await flush(); assert.ok([...container.querySelectorAll('.fileActions a')].some(node => node.textContent === 'Open in app'));
    assert.equal([...container.querySelectorAll('.fileActions a')].some(node => node.textContent === 'Download'), false);
  } finally { Object.defineProperty(navigator, 'platform', { value: '', configurable: true }); }
});

const statusButton = () => container.querySelector('button[aria-label="Edit Status for Test Library"]');
async function statusValue(value) { await React.act(async () => { const select = container.querySelector('.statusEditor select'); select.value = value; select.dispatchEvent(new window.Event('change', { bubbles: true })); }); }
test('Home status saves only after Save and keeps completed rows until Refresh jobs', async () => {
  const saved = []; let complete = false;
  await mount({ mode: 'home', service: { ...service, jobs: async () => ({ items: complete ? [] : [job] }), saveJobStatus: async (record, value) => { saved.push(value); complete = true; return { ...record, Status: value }; } } });
  await click(statusButton()); await statusValue('5 Complete'); assert.equal(saved.length, 0);
  await click(button('Save')); assert.deepEqual(saved, ['5 Complete']);
  assert.match(statusButton().textContent, /5 Complete/); assert.equal(document.activeElement, statusButton());
  assert.ok(button('Refresh jobs')); await click(button('Refresh jobs')); assert.equal(container.querySelectorAll('.jobLink').length, 0);
});

test('Home Status draft guards search, filters and opening workspace, and survives narrow resizing', async () => {
  await mount({ mode: 'home' }); await click(statusButton()); await statusValue('5 Complete');
  await click(container.querySelector('.jobLink')); assert.ok(button('Keep editing')); assert.equal(container.querySelector('dialog[open]'), null);
  await click(button('Keep editing'));
  await resize(true); assert.equal(container.querySelector('.statusEditor select').value, '5 Complete'); assert.equal(button('Save').disabled, true);
  await resize(false); await input(container.querySelector('input[type=search]'), 'Other'); await click(button('Search jobs'));
  assert.ok(button('Discard changes')); await click(button('Keep editing')); assert.equal(container.querySelector('.statusEditor select').value, '5 Complete');
  await click(container.querySelector('input[type=checkbox]')); assert.ok(button('Keep editing')); await click(button('Keep editing'));
  await click(container.querySelector('.jobLink')); await click(button('Discard changes')); assert.ok(container.querySelector('dialog[open]'));
});

test('Home Status save failure keeps draft and saving blocks navigation', async () => {
  let fail;
  await mount({ mode: 'home', service: { ...service, saveJobStatus: () => new Promise((_resolve, reject) => { fail = reject; }) } });
  await click(statusButton()); await statusValue('5 Complete'); await click(button('Save'));
  await click(container.querySelector('.jobLink')); assert.equal(container.querySelector('dialog[open]'), null); assert.match(container.textContent, /Please wait/);
  await React.act(async () => fail(new Error('Someone changed this job'))); await flush();
  assert.match(container.textContent, /Someone changed/); assert.equal(container.querySelector('.statusEditor select').value, '5 Complete');
  await click(button('Cancel')); assert.match(statusButton().textContent, /1 Drafting/);
});

test('Status editing respects desktop setting, permission, required choices and field read-only state', async () => {
  await mount({ mode: 'home', service: { ...service, statusMetadata: async () => ({ choices: ['1 Drafting'], required: true, readOnly: false }) } });
  await click(statusButton()); assert.equal(container.querySelector('.statusEditor option[value=""]').disabled, true); await click(button('Cancel'));
  await resize(true); assert.equal(statusButton(), null); await resize(false);
});

test('Status and Document Type badges include complete labels and decorative icons with neutral unknowns', async () => {
  const { renderToStaticMarkup } = require('react-dom/server');
  const Badge = require('../src/webparts/operations/components/ChoiceBadge.tsx').default;
  for (const value of ['0 Recurring', '1 Drafting', '2 Out For Review', '2.1 Revise & Resubmit', '3 Need To Measure', '4 Production', '5 Complete']) {
    const markup = renderToStaticMarkup(React.createElement(Badge, { value }));
    assert.ok(!markup.includes('tone-neutral')); assert.match(markup, /aria-hidden="true"/); assert.ok(markup.includes(value.replace('&', '&amp;')));
  }
  assert.match(renderToStaticMarkup(React.createElement(Badge, { value: 'New choice' })), /tone-neutral/);
  assert.match(renderToStaticMarkup(React.createElement(Badge, { kind: 'document', value: 'Submittals' })), /tone-indigo/);
  assert.match(renderToStaticMarkup(React.createElement(Badge, {})), /Not set/);
});

test('Home status editor is suppressed for disabled editing and denied item permissions', async () => {
  await mount({ mode: 'home', editingEnabled: false }); assert.equal(statusButton(), null);
  await React.act(async () => root.unmount()); root = undefined;
  await mount({ mode: 'home', service: { ...service, jobs: async () => ({ items: [{ ...job, EffectiveBasePermissions: { High: '0', Low: '1' } }] }) } });
  assert.equal(statusButton(), null);
});

test('Home status draft cancels Forward opening a workspace and protects a later draft after discard', async () => {
  await openOverlay(); await click(button('Close workspace')); await waitHistory();
  await click(statusButton()); await statusValue('5 Complete');
  await traverse('forward'); assert.ok(button('Keep editing')); assert.equal(container.querySelector('dialog[open]'), null);
  await click(button('Keep editing')); assert.equal(container.querySelector('.statusEditor select').value, '5 Complete');
  await click(button('Search jobs')); await click(button('Discard changes'));
  await click(statusButton()); await statusValue('5 Complete');
  const unload = new window.Event('beforeunload', { cancelable: true }); window.dispatchEvent(unload); assert.equal(unload.defaultPrevented, true);
});

test('an in-flight continuation cannot overwrite a saved Status with its older duplicate row', async () => {
  let finish;
  const jobs = async (_search, _completed, next) => next ? new Promise(resolve => { finish = resolve; }) : { items: [job], next: 'pending' };
  await mount({ mode: 'home', service: { ...service, jobs } });
  await click(statusButton()); await statusValue('5 Complete'); await click(button('Save'));
  await React.act(async () => finish({ items: [job] })); await flush();
  assert.match(statusButton().textContent, /5 Complete/); assert.equal(container.querySelectorAll('.jobLink').length, 1);
});
