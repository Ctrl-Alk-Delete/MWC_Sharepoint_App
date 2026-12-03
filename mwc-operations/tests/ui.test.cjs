const { test, afterEach } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ts = require('typescript');
const { JSDOM } = require('jsdom');
const dom = new JSDOM('<!doctype html><html><body><div id="app"></div></body></html>', { url: 'https://midwestwc.sharepoint.com/sites/MWC/SitePages/Job-Workspace.aspx?jobId=7' });
global.window = dom.window; global.document = dom.window.document;
Object.defineProperty(global, 'navigator', { value: dom.window.navigator, configurable: true });
function device(mobile = false) {
  Object.defineProperty(navigator, 'userAgent', { value: mobile ? 'Mozilla/5.0 (iPad)' : 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)', configurable: true });
  Object.defineProperty(navigator, 'platform', { value: mobile ? 'iPad' : 'Win32', configurable: true });
  Object.defineProperty(navigator, 'maxTouchPoints', { value: mobile ? 5 : 0, configurable: true });
}
device();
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
  creationMetadata: async () => require('../preview/creationFixtures.ts').creationMetadata,
  estimates: async () => ({ items: require('../preview/creationFixtures.ts').estimates }),
  estimate: async id => require('../preview/creationFixtures.ts').estimates.find(item => item.Id === id),
  createJob: async () => { throw new Error('Creation fixture not configured.'); },
  recoverJobCreation: async () => { throw new Error('Recovery fixture not configured.'); },
  confirmJobCreation: async progress => ({ state: 'unknown', progress, message: 'No verified creation fixture.' }),
  estimateShortcutUrl: async () => config.siteUrl + '/Estimates/EST-001%20Sample',
  drafterMetadata: async () => ({ choices: ['Ryan M', 'Anthony D', 'Not Assigned'], required: false, readOnly: false }),
  saveJobDrafter: async (job, drafter) => ({ ...job, Drafter: drafter, 'odata.etag': '"4"' }),
  sharingDialogUrl: async (_job, file) => config.siteUrl + '/_layouts/15/sharedialog.aspx?listItemId=' + file.Id,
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
async function openCreation(method = 'Enter all details manually') { await click(button('Create Job')); await click(button(method)); }
async function fillCreation() {
  for (const [name, value] of Object.entries({ Job_x0020_Number: '00127N', Job_x0020_Name: 'New/A Job', BaseContractAmount: '0' })) await input(container.querySelector('#create-' + name), value);
  for (const [name, value] of Object.entries({ Quartz: 'Quartz', Tax: 'No Tax', In_x002d_Wall: 'No' })) await React.act(async () => { const select = container.querySelector('#create-' + name); select.value = value; select.dispatchEvent(new window.Event('change', { bubbles: true })); });
}
async function click(node) { assert.ok(node, 'Expected control missing'); await React.act(async () => node.click()); await flush(); }
async function input(node, value) {
  await React.act(async () => {
    const prototype = node.tagName === 'TEXTAREA' ? window.HTMLTextAreaElement.prototype : window.HTMLInputElement.prototype;
    Object.getOwnPropertyDescriptor(prototype, 'value').set.call(node, value);
    node.dispatchEvent(new window.Event('input', { bubbles: true }));
  });
}
async function resize(narrow) { await React.act(async () => { media.matches = narrow; media.listeners.forEach(callback => callback()); }); }
afterEach(async () => {
  if (root) await React.act(async () => root.unmount());
  root = undefined; media.matches = false; calls.length = 0; device();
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
test('narrow desktop retains editing and drafts while keeping native links', async () => {
  await mount(); await click(button('Edit job'));
  const name = container.querySelector('.editForm input');
  await input(name, 'Draft retained');
  await resize(true);
  assert.ok(button('Save job'));
  assert.ok(button('Add note'));
  assert.equal(name.matches(':disabled'), false);
  assert.equal(container.querySelectorAll('nav[aria-label="Job-related workflows"] a').length, 3);
  await resize(false);
  assert.equal(name.value, 'Draft retained');
  await resize(true); await click(button('Save job'));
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

test('home has compact navigation before the nine-column job table and no installation-date column', async () => {
  await mount({ mode: 'home' });
  assert.deepEqual([...container.querySelectorAll('.jobsTable th')].map(node => node.textContent), ['Job Number', 'Job Name', 'Status', 'Drafter', 'Quartz', 'Tax', 'In-Walls', 'Note', 'Directions']);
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
  device(true); await openOverlay(); await resize(true);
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
  await resize(true); assert.equal(container.querySelector('.classificationEditor select').value, 'Photos'); assert.equal(button('Save').disabled, false);
  await resize(false); await click(button('Drawings →'));
  assert.ok(button('Keep editing')); await click(button('Keep editing')); assert.equal(container.querySelector('.classificationEditor select').value, 'Photos');
  await click(button('Close workspace')); assert.ok(button('Discard changes')); await click(button('Keep editing'));
  await click(button('Drawings →')); await click(button('Discard changes'));
  assert.equal(container.querySelector('.classificationEditor'), null); assert.match(container.textContent, /No files or folders here/);
});

test('classification saving blocks close and folder changes while narrow desktops remain editable', async () => {
  let finish;
  await openOverlay({ service: { ...service, saveDocumentType: async (_job, file, value) => new Promise(resolve => { finish = () => resolve({ ...file, Document_x0020_Type: value }); }) } });
  await click(classificationButton()); await classify('Photos'); await click(button('Save'));
  assert.equal(button('Close workspace').disabled, true); assert.equal(button('Drawings →').disabled, true);
  await React.act(async () => finish()); await flush();
  await resize(true); assert.ok(classificationButton());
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
  await resize(true); assert.equal(container.querySelector('.statusEditor select').value, '5 Complete'); assert.equal(button('Save').disabled, false);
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
  await resize(true); assert.ok(statusButton()); await resize(false);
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

test('mobile removes layout and PDF pilot notices while retaining preview alternatives', async () => {
  media.matches = true;
  await mount({ service: { ...service, fileActions: async () => ({ browserUrl: config.siteUrl + '/view', pdfAppMessage: 'PDF app launching is available on Windows above 1,024 pixels. Use Open in new tab.' }) } });
  assert.doesNotMatch(container.textContent, /Read-only layout/);
  await click(button('Plan.pdf'));
  assert.doesNotMatch(container.textContent, /PDF app launching/);
  assert.match(container.textContent, /Open in new tab|embedded preview is unavailable/);
});
test('Document Type badge remains editable without pencil decoration', async () => {
  await mount(); const edit = container.querySelector('[aria-label="Edit Document Type for Plan.pdf"]');
  assert.ok(edit); assert.doesNotMatch(edit.textContent, /✎/); await click(edit); assert.ok(container.querySelector('#documentType-11'));
});
test('right-click, Actions and keyboard share the same menu with focus return', async () => {
  await mount(); const actions = container.querySelector('[aria-label="File actions for Plan.pdf"]');
  const options = () => [...container.querySelectorAll('[role=menuitem]')].map(node => node.textContent);
  await click(actions); assert.deepEqual(options(), ['Rename', 'Delete', 'Share']);
  assert.equal(document.activeElement.textContent, 'Rename'); assert.equal(button('Delete').disabled, true);
  const key = async (node, key, shiftKey = false) => React.act(async () => node.dispatchEvent(new window.KeyboardEvent('keydown', { key, shiftKey, bubbles: true })));
  await key(document.activeElement, 'Escape'); assert.equal(container.querySelector('[role=menu]'), null); assert.equal(document.activeElement, actions);
  await React.act(async () => actions.closest('tr').dispatchEvent(new window.MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 9999, clientY: 9999 })));
  assert.deepEqual(options(), ['Rename', 'Delete', 'Share']); assert.ok(parseFloat(container.querySelector('[role=menu]').style.left) <= window.innerWidth - 8);
  await key(document.activeElement, 'Escape'); await key(actions, 'F10', true); assert.deepEqual(options(), ['Rename', 'Delete', 'Share']);
  await React.act(async () => document.body.dispatchEvent(new window.Event('pointerdown', { bubbles: true })));
  assert.equal(container.querySelector('[role=menu]'), null); await click(button('Plan.pdf')); assert.ok(container.querySelector('iframe'));
});
test('mobile file menus disable mutations', async () => {
  device(true); await mount(); await resize(true); await click(button('Actions'));
  assert.ok([...container.querySelectorAll('[role=menuitem]')].filter(node => node.textContent !== 'Share').every(node => node.disabled));
  await resize(false); await click(button('Actions')); assert.equal(button('Rename').disabled, true);
});
test('rename updates only its row, announces above the list and restores focus', async () => {
  media.matches = true;
  let file = { Id: 11, FileLeafRef: 'Plan.pdf', FileRef: job.FileRef + '/Plan.pdf', FSObjType: 0, EffectiveBasePermissions: { High: '0', Low: '15' } };
  let saved; let documentReads = 0;
  await mount({ service: { ...service, documents: async () => { documentReads++; return { items: [{ ...file }] }; }, renameFile: async (_job, original, base) => { saved = [original.Id, base]; file = { ...file, FileLeafRef: base + '.pdf', FileRef: job.FileRef + '/' + base + '.pdf' }; return file; } } });
  await click(button('Actions')); await click(button('Rename')); assert.match(container.textContent, /Extension: .pdf/);
  await input(container.querySelector('.editForm input'), 'Updated'); await click(button('Save filename'));
  assert.equal(documentReads, 1, 'rename does not reload the folder'); assert.ok(container.querySelector('.fileSuccess').compareDocumentPosition(container.querySelector('.tableScroll')) & window.Node.DOCUMENT_POSITION_FOLLOWING); assert.deepEqual(saved, [11, 'Updated']); assert.ok(button('Updated.pdf')); assert.match(container.textContent, /File renamed/);
  assert.equal(document.activeElement.getAttribute('aria-label'), 'File actions for Updated.pdf');
});

test('rename failure retains draft and save availability across resizing and cancel protects changes', async () => {
  await mount({ service: { ...service, renameFile: async () => { throw new Error('A file with that name already exists.'); } } });
  await click(button('Actions')); await click(button('Rename')); await input(container.querySelector('.editForm input'), 'Retained'); await click(button('Save filename'));
  assert.match(container.textContent, /already exists/); assert.equal(container.querySelector('.editForm input').value, 'Retained');
  await resize(true); assert.ok(button('Save filename')); assert.equal(container.querySelector('.editForm input').value, 'Retained');
  await resize(false); await click(button('Cancel')); assert.match(container.textContent, /Discard the filename change/);
  await click(button('Keep editing')); assert.equal(container.querySelector('.editForm input').value, 'Retained');
  await click(button('Cancel')); await click(button('Discard changes')); assert.ok(button('Actions'));
});
test('rename uses embedded draft guard and blocks workspace close during save', async () => {
  let resolveSave;
  await openOverlay({ service: { ...service, renameFile: () => new Promise(resolve => { resolveSave = resolve; }) } });
  await click(button('Actions')); await click(button('Rename')); await input(container.querySelector('.editForm input'), 'Changed');
  await click(button('Close workspace')); assert.ok(button('Keep editing')); await click(button('Keep editing'));
  await click(button('Save filename')); assert.equal(button('Close workspace').disabled, true); assert.equal(button('Cancel').disabled, true);
  await React.act(async () => resolveSave({})); await flush(); assert.equal(button('Close workspace').disabled, false);
});

test('editing setting and file permissions disable commands and folders keep native context behavior', async () => {
  await mount({ editingEnabled: false }); await click(button('Actions'));
  assert.ok([...container.querySelectorAll('[role=menuitem]')].filter(node => node.textContent !== 'Share').every(node => node.disabled));
  await React.act(async () => document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'Escape', bubbles: true })));
  const folderEvent = new window.MouseEvent('contextmenu', { bubbles: true, cancelable: true });
  await React.act(async () => button('Drawings →').dispatchEvent(folderEvent));
  assert.equal(folderEvent.defaultPrevented, false); assert.equal(container.querySelector('[role=menu]'), null);
});
test('read-only file permissions disable both menu commands', async () => {
  await mount({ service: { ...service, documents: async () => ({ items: [{ Id: 11, FileLeafRef: 'Plan.pdf', FileRef: job.FileRef + '/Plan.pdf', FSObjType: 0, EffectiveBasePermissions: { High: '0', Low: '1' } }] }) } });
  await click(button('Actions')); assert.ok([...container.querySelectorAll('[role=menuitem]')].filter(node => node.textContent !== 'Share').every(node => node.disabled));
});
test('menu navigation skips unavailable commands and guards an existing Document Type draft', async () => {
  await mount(); await click(container.querySelector('[aria-label="Edit Document Type for Plan.pdf"]'));
  await React.act(async () => { const select = container.querySelector('#documentType-11'); select.value = 'Photos'; select.dispatchEvent(new window.Event('change', { bubbles: true })); });
  await click(button('Actions')); assert.equal(container.querySelector('[role=menu]'), null);
  await click(button('Keep editing')); assert.equal(container.querySelector('#documentType-11').value, 'Photos');
  await click(button('Actions')); await click(button('Discard changes')); assert.ok(container.querySelector('[role=menu]'));
  await React.act(async () => document.activeElement.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'ArrowDown', bubbles: true })));
  assert.equal(document.activeElement.textContent, 'Share');
});


test('production CSS Modules apply fixed positioning to the rendered file menu', async () => {
  const path = require('node:path');
  const os = require('node:os');
  const webpack = require('webpack');
  const sass = require('sass-embedded');
  const temporary = fs.mkdtempSync(path.join(os.tmpdir(), 'mwc-menu-css-'));
  try {
    // Unlike preview/loader.cjs, keep CSS Modules enabled as in the SPFx bundle.
    const source = path.resolve(__dirname, '../src/webparts/operations/components/Operations.module.scss');
    const compiled = await sass.compileAsync(source);
    const entry = path.join(temporary, 'Operations.module.css');
    fs.writeFileSync(entry, compiled.css);
    await new Promise((resolve, reject) => {
      const compiler = webpack({
        mode: 'production', entry,
        output: { path: temporary, filename: 'styles.cjs', library: { type: 'commonjs2' } },
        module: { rules: [{ test: /\.css$/, use: [{ loader: require.resolve('css-loader'), options: { esModule: false, modules: { namedExport: false } } }] }] }
      });
      compiler.run((error, stats) => compiler.close(closeError => {
        if (error || closeError || stats?.hasErrors()) reject(error || closeError || new Error(stats.toString({ all: false, errors: true })));
        else resolve();
      }));
    });
    const styles = require(path.join(temporary, 'styles.cjs'));
    await mount();
    container.querySelector('main').className = styles.locals.operations;
    const sheet = document.createElement('style'); sheet.textContent = styles.toString(); document.head.appendChild(sheet);
    try {
      await click(button('Actions'));
      const menu = container.querySelector('[role=menu]');
      assert.equal(window.getComputedStyle(menu).position, 'fixed');
      assert.equal(window.getComputedStyle(menu).zIndex, '100');
      assert.equal(window.getComputedStyle(menu.querySelector('button')).display, 'flex');
      assert.equal(window.getComputedStyle(menu.querySelector('button')).alignItems, 'center');
      assert.equal(container.querySelector('main').contains(menu), true);
      await React.act(async () => root.unmount()); root = undefined;
      await mount({ mode: 'home', service: { ...service, jobs: async () => ({ items: [{ ...job, Job_x0020_Number: undefined, Note: undefined }] }) } });
      container.querySelector('main').className = styles.locals.operations;
      const columns = [...container.querySelectorAll('.jobsTable col')];
      assert.equal(columns.length, container.querySelectorAll('.jobsTable th').length);
      const widths = columns.map(column => parseFloat(window.getComputedStyle(column).width));
      assert.ok(widths.every(width => width > 0), 'every column including Directions receives space');
      assert.equal(widths.reduce((total, width) => total + width, 0), 100);
      assert.match(container.querySelector('.jobsTable tbody tr').textContent, /Missing number/);
      assert.match(container.querySelector('.jobsTable tbody tr td:last-child').textContent, /Address unavailable/);
    } finally { sheet.remove(); }
  } finally { fs.rmSync(temporary, { recursive: true, force: true }); }
});

for (const device of [
  { name: 'iPhone', userAgent: 'Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X)', platform: 'iPhone', maxTouchPoints: 5, narrow: true },
  { name: 'Android phone', userAgent: 'Mozilla/5.0 (Linux; Android 15; Pixel 9)', platform: 'Linux armv8l', maxTouchPoints: 5, narrow: true },
  { name: 'wide iPad in desktop mode', userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X)', platform: 'MacIntel', maxTouchPoints: 5, narrow: false },
  { name: 'wide Android tablet', userAgent: 'Mozilla/5.0 (Linux; Android 15; Tablet)', platform: 'Linux armv8l', maxTouchPoints: 5, narrow: false }
]) test(`${device.name} PDF action opens original HTTPS file outside the iframe`, async () => {
  const descriptors = Object.fromEntries(['userAgent', 'platform', 'maxTouchPoints'].map(key => [key, Object.getOwnPropertyDescriptor(navigator, key)]));
  try {
    for (const key of Object.keys(descriptors)) Object.defineProperty(navigator, key, { value: device[key], configurable: true });
    media.matches = device.narrow;
    const fileUrl = config.siteUrl + '/Active%20Projects/Test%20Library/Plan.pdf';
    await openOverlay({ editingEnabled: false, service: { ...service, fileActions: async () => ({ fileUrl, browserUrl: config.siteUrl + '/view', previewUrl: config.siteUrl + '/_layouts/15/embed.aspx?UniqueId=sample' }) } });
    await click(button('Plan.pdf'));
    const link = [...container.querySelectorAll('.fileActions a')].find(node => node.textContent === 'Open file');
    assert.ok(link); assert.equal(link.href, fileUrl);
    assert.equal([...container.querySelectorAll('.fileActions a')].some(node => /^intent:/.test(node.href)), false);
    assert.doesNotMatch(container.querySelector('.fileActions').textContent, /Copilot|OneDrive/);
    assert.equal(link.target, '_blank'); assert.equal(link.getAttribute('data-interception'), 'off');
    assert.match(link.rel, /noopener/); assert.equal(link.hasAttribute('download'), false);
    assert.ok(container.querySelector('iframe')); assert.match(container.textContent, /Open in new tab/);
    assert.equal([...container.querySelectorAll('.fileActions a')].some(node => /^odopen:/.test(node.href)), false);
    await resize(!device.narrow); assert.equal(link.isConnected, true);
  } finally {
    for (const [key, descriptor] of Object.entries(descriptors)) { if (descriptor) Object.defineProperty(navigator, key, descriptor); else delete navigator[key]; }
  }
});
test('narrow desktop PDFs retain existing actions without mobile PDF link', async () => {
  const descriptors = Object.fromEntries(['userAgent', 'platform', 'maxTouchPoints'].map(key => [key, Object.getOwnPropertyDescriptor(navigator, key)]));
  try {
    Object.defineProperty(navigator, 'userAgent', { value: 'Desktop', configurable: true });
    Object.defineProperty(navigator, 'platform', { value: 'Win32', configurable: true });
    Object.defineProperty(navigator, 'maxTouchPoints', { value: 10, configurable: true });
    media.matches = true;
    await mount({ service: { ...service, fileActions: async () => ({ fileUrl: config.siteUrl + '/Plan.pdf', browserUrl: config.siteUrl + '/view' }) } });
    await click(button('Plan.pdf')); assert.equal([...container.querySelectorAll('.fileActions a')].some(node => /^(Open file|Open in M365 Copilot)$/.test(node.textContent)), false);
  } finally {
    for (const [key, descriptor] of Object.entries(descriptors)) { if (descriptor) Object.defineProperty(navigator, key, descriptor); else delete navigator[key]; }
  }
});
test('mobile Office files keep their Office action without the PDF Open file action', async () => {
  const descriptor = Object.getOwnPropertyDescriptor(navigator, 'userAgent');
  Object.defineProperty(navigator, 'userAgent', { value: 'Mozilla/5.0 (Linux; Android 15)', configurable: true });
  try {
    const file = { Id: 11, FileLeafRef: 'Estimate.xlsx', FileRef: job.FileRef + '/Estimate.xlsx', FSObjType: 0 };
    await mount({ service: { ...service, documents: async () => ({ items: [file] }), fileActions: async () => ({ fileUrl: config.siteUrl + '/Estimate.xlsx', browserUrl: config.siteUrl + '/view', appUrl: 'ms-excel:ofv|u|https://midwestwc.sharepoint.com/Estimate.xlsx' }) } });
    await click(button('Estimate.xlsx'));
    const links = [...container.querySelectorAll('.fileActions a')];
    assert.equal(links.some(node => node.textContent === 'Open file'), false);
    assert.ok(links.some(node => node.textContent === 'Open in app' && node.href.startsWith('ms-excel:')));
  } finally { if (descriptor) Object.defineProperty(navigator, 'userAgent', descriptor); else delete navigator.userAgent; }
});

test('file context menu actions retain text labels and have decorative aligned SVG icons', async () => {
  await mount(); await click(button('Actions'));
  const items = [...container.querySelectorAll('[role=menuitem]')];
  assert.deepEqual(items.map(item => item.textContent), ['Rename', 'Delete', 'Share']);
  for (const item of items) {
    const icon = item.querySelector('svg.fileCommandIcon');
    assert.ok(icon); assert.equal(icon.getAttribute('aria-hidden'), 'true');
    assert.equal(icon.getAttribute('focusable'), 'false'); assert.ok(icon.querySelector('path').getAttribute('d'));
  }
});

test('Share opens a sized dialog above the embedded workspace, releases its iframe and restores focus', async () => {
  await openOverlay(); const opener = container.querySelector('[aria-label="File actions for Plan.pdf"]');
  await click(opener); await click(button('Share'));
  assert.equal(container.querySelectorAll('dialog[open]').length, 2);
  assert.ok(container.querySelector('dialog.fileShareDialog[open]'));
  assert.equal(container.querySelector('.workspaceSurface').hidden, true);
  const iframe = container.querySelector('.sharingFrame'); assert.ok(iframe);
  assert.equal(iframe.title, 'Share Plan.pdf in SharePoint'); assert.match(iframe.src, /sharedialog.aspx/);
  assert.match(container.textContent, /Loading SharePoint sharing dialog/);
  await React.act(async () => iframe.dispatchEvent(new window.Event('load')));
  assert.doesNotMatch(container.textContent, /Loading SharePoint sharing dialog/);
  assert.doesNotMatch(container.textContent, /successfully shared|File shared\./i);
  await click(button('Back to job')); assert.equal(container.querySelector('.sharingFrame'), null);
  assert.equal(document.activeElement, opener); assert.ok(container.querySelector('dialog[open]'));
});

test('Share resolution and explicit frame failures offer Retry without switching to a library page', async () => {
  let reads = 0;
  await mount({ service: { ...service, sharingDialogUrl: async () => { if (++reads === 1) throw new Error('The file moved'); return config.siteUrl + '/_layouts/15/sharedialog.aspx?listItemId=11'; } } });
  await click(button('Actions')); await click(button('Share')); assert.match(container.textContent, /file moved/);
  assert.equal(container.querySelector('.sharingFrame'), null); await click(button('Retry'));
  const frame = container.querySelector('.sharingFrame'); assert.ok(frame);
  await click(button('Dialog not displaying?')); assert.equal(container.querySelector('.sharingFrame'), null);
  assert.match(container.textContent, /could not be displayed/); await click(button('Retry')); assert.equal(reads, 3);
  assert.ok(container.querySelector('.sharingFrame')); await click(button('Back to job'));
});

test('Share remains available when custom mutations are disabled and native sharing owns permission decisions', async () => {
  await mount({ editingEnabled: false }); await click(button('Actions'));
  assert.equal(button('Rename').disabled, true); assert.equal(button('Delete').disabled, true); assert.equal(button('Share').disabled, false);
  await click(button('Share')); assert.ok(container.querySelector('.sharingFrame'));
  assert.equal(container.querySelectorAll('dialog[open]').length, 1);
});

test('Escape cancels only the top file-action popup and retains the workspace', async () => {
  await openOverlay(); const opener = container.querySelector('[aria-label="File actions for Plan.pdf"]');
  await click(opener); await click(button('Rename'));
  const popup = container.querySelector('dialog.fileActionDialog[open]');
  assert.ok(popup); assert.equal(container.querySelectorAll('dialog[open]').length, 2);
  await React.act(async () => popup.dispatchEvent(new window.Event('cancel', { bubbles: true, cancelable: true })));
  await flush(); assert.equal(container.querySelectorAll('dialog[open]').length, 1);
  assert.ok(button('Close workspace')); assert.equal(document.activeElement, opener);
});

test('verified recycling refreshes folder and presents filename and Recycle Bin link', async () => {
  let deleted = false; let writes = 0;
  await mount({ service: { ...service,
    documents: async () => ({ items: deleted ? [] : [{ Id: 11, FileLeafRef: 'Plan.pdf', FileRef: job.FileRef + '/Plan.pdf', FSObjType: 0, EffectiveBasePermissions: { High: '0', Low: '15' } }] }),
    recycleFile: async () => { writes++; deleted = true; return { state: 'verified', recycleBinId: '12345678-1234-1234-1234-123456789abc' }; }
  } });
  await click(button('Actions')); await click(button('Delete')); assert.equal(writes, 0);
  await click(button('Move to Recycle Bin')); assert.equal(writes, 1);
  assert.equal(button('Plan.pdf'), undefined); assert.match(container.querySelector('.fileSuccess').textContent, /Plan.pdf moved/);
  assert.match(container.querySelector('.fileSuccess a').href, /RecycleBin.aspx/);
  assert.equal(document.activeElement.id, 'filesHeading');
});

test('pending recycling checks only verification and unknown outcomes cannot resubmit', async () => {
  for (const state of ['pending', 'unknown']) {
    let writes = 0; let checks = 0;
    await mount({ service: { ...service,
      documents: async () => ({ items: [{ Id: 11, FileLeafRef: 'Plan.pdf', FileRef: job.FileRef + '/Plan.pdf', FSObjType: 0, EffectiveBasePermissions: { High: '0', Low: '15' } }] }),
      recycleFile: async () => { writes++; return { state, recycleBinId: '12345678-1234-1234-1234-123456789abc' }; },
      verifyRecycledFile: async () => { checks++; return { state: 'pending', recycleBinId: '12345678-1234-1234-1234-123456789abc' }; }
    } });
    await click(button('Actions')); await click(button('Delete')); await click(button('Move to Recycle Bin'));
    assert.equal(button('Move to Recycle Bin'), undefined); assert.equal(writes, 1);
    if (state === 'pending') { await click(button('Check again')); assert.equal(checks, 1); }
    else { assert.equal(button('Check again'), undefined); assert.match(container.textContent, /outcome is unknown/); }
    assert.equal(writes, 1); await click(button('Back to job')); assert.ok(button('Plan.pdf'));
    await React.act(async () => root.unmount()); root = undefined;
  }
});

test('embedded recycling prevents double submission and dismissal while verification runs', async () => {
  let writes = 0; let finish;
  await openOverlay({ service: { ...service,
    documents: async () => ({ items: [{ Id: 11, FileLeafRef: 'Plan.pdf', FileRef: job.FileRef + '/Plan.pdf', FSObjType: 0, EffectiveBasePermissions: { High: '0', Low: '15' } }] }),
    recycleFile: () => { writes++; return new Promise(resolve => { finish = resolve; }); }
  } });
  await click(button('Actions')); await click(button('Delete'));
  const form = container.querySelector('.editForm');
  await React.act(async () => { form.dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true })); form.dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true })); });
  await resize(true); assert.equal(writes, 1); assert.equal(button('Cancel').disabled, true); assert.equal(button('Close workspace').disabled, true);
  const popup = container.querySelector('dialog.fileActionDialog[open]');
  await React.act(async () => popup.dispatchEvent(new window.Event('cancel', { bubbles: true, cancelable: true })));
  assert.ok(container.querySelector('dialog.fileActionDialog[open]'));
  await React.act(async () => finish({ state: 'unknown' })); await flush();
  assert.match(container.textContent, /outcome is unknown/); assert.equal(writes, 1);
});

test('narrow desktop cards can start, retain and save Status without changing editing eligibility', async () => {
  media.matches = true;
  await mount({ mode: 'home' }); assert.ok(container.querySelector('.jobCards')); assert.ok(statusButton());
  await click(statusButton()); await statusValue('5 Complete');
  const narrowSelect = container.querySelector('.statusEditor select'); assert.equal(document.activeElement, narrowSelect);
  await resize(false); assert.equal(container.querySelector('.statusEditor select').value, '5 Complete');
  await resize(true); assert.equal(container.querySelector('.statusEditor select').value, '5 Complete');
  assert.equal(container.querySelectorAll('.statusEditor').length, 1); assert.equal(button('Save').disabled, false);
  await click(button('Save')); assert.match(statusButton().textContent, /5 Complete/);
});

test('wide phones, tablets and unknown devices keep all custom editors read-only', async () => {
  for (const profile of [
    { userAgent: 'Mozilla/5.0 (Linux; Android 15)', platform: 'Linux armv8l', maxTouchPoints: 5 },
    { userAgent: 'Mozilla/5.0 (iPhone)', platform: 'iPhone', maxTouchPoints: 5 },
    { userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X)', platform: 'MacIntel', maxTouchPoints: 5 },
    { userAgent: 'Unknown', platform: '', maxTouchPoints: 0 }
  ]) {
    for (const [key, value] of Object.entries(profile)) Object.defineProperty(navigator, key, { value, configurable: true });
    media.matches = false; await mount();
    assert.equal(button('Edit job'), undefined); assert.equal(button('Add note'), undefined);
    assert.equal(classificationButton(), null); assert.equal(button('Edit note #19'), undefined);
    await click(button('Actions')); assert.equal(button('Rename').disabled, true); assert.equal(button('Delete').disabled, true); assert.equal(button('Share').disabled, false);
    await React.act(async () => root.unmount()); root = undefined;
    await mount({ mode: 'home' }); assert.equal(statusButton(), null); assert.ok(container.querySelector('table'));
    await React.act(async () => root.unmount()); root = undefined;
  }
});

test('narrow desktop notes and permission-aware file commands remain editable', async () => {
  media.matches = true; await mount();
  assert.ok(button('Edit job')); assert.ok(classificationButton());
  await click(button('Add note')); await input(container.querySelector('.editForm textarea'), 'Narrow note');
  await resize(false); await resize(true); assert.equal(container.querySelector('.editForm textarea').value, 'Narrow note');
  await click(button('Save note')); assert.equal(calls.find(call => call[0] === 'saveNote')[2].Note, 'Narrow note');
  await click(button('Actions')); assert.equal(button('Rename').disabled, false); assert.equal(button('Delete').disabled, true);
});

const drafterButton = () => container.querySelector('button[aria-label="Edit Drafter for Test Library"]');
test('Drafter badges use no icons, red unassigned values and one slate assigned palette', () => {
  const { renderToStaticMarkup } = require('react-dom/server'); const Badge = require('../src/webparts/operations/components/ChoiceBadge.tsx').default;
  for (const value of [undefined, '', '   ', 'Not Assigned', 'Ryan M', 'Anthony D', 'Legacy person']) {
    const html = renderToStaticMarkup(React.createElement(Badge, { kind: 'drafter', value }));
    assert.doesNotMatch(html, /<svg/); assert.match(html, !value?.trim() || value === 'Not Assigned' ? /tone-red/ : /tone-drafter/);
    assert.ok(html.includes(!value?.trim() || value === 'Not Assigned' ? 'Not Assigned' : value));
  }
});

test('Drafter follows Status, saves only after Save, updates in place and distinguishes clearing from Not Assigned', async () => {
  let saves = []; let reads = 0;
  await mount({ mode: 'home', service: { ...service, jobs: async () => { reads++; return { items: [job] }; }, saveJobDrafter: async (original, value) => { saves.push(value); return { ...original, Drafter: value }; } } });
  assert.equal(container.querySelectorAll('th')[3].textContent, 'Drafter');
  assert.match(drafterButton().textContent, /Not Assigned/); assert.equal(saves.length, 0);
  await click(drafterButton()); assert.equal(container.querySelector('.drafterEditor option[value=""]').textContent, 'Clear assignment');
  assert.ok(container.querySelector('.drafterEditor option[value="Not Assigned"]'));
  await statusValue('Ryan M'); assert.equal(saves.length, 0); await click(button('Save'));
  assert.deepEqual(saves, ['Ryan M']); assert.match(drafterButton().textContent, /Ryan M/); assert.equal(document.activeElement, drafterButton()); assert.equal(reads, 1);
  assert.ok(button('Refresh jobs')); assert.match(statusButton().textContent, /1 Drafting/);
  await click(drafterButton()); await statusValue(''); await click(button('Save'));
  assert.deepEqual(saves, ['Ryan M', '']); assert.match(drafterButton().textContent, /Not Assigned/);
  await click(drafterButton()); await statusValue('Not Assigned'); await click(button('Save'));
  assert.deepEqual(saves, ['Ryan M', '', 'Not Assigned']); assert.equal(reads, 1);
});

test('Status and Drafter share one editor and protect drafts before switching fields, rows or navigation', async () => {
  await mount({ mode: 'home' }); await click(drafterButton()); await statusValue('Ryan M');
  await click(statusButton()); assert.match(container.textContent, /Unsaved Drafter/); await click(button('Keep editing'));
  assert.equal(container.querySelector('.drafterEditor select').value, 'Ryan M'); assert.equal(container.querySelectorAll('.statusEditor').length, 1);
  await click(statusButton()); await click(button('Discard changes')); assert.equal(container.querySelector('.drafterEditor'), null);
  await statusValue('5 Complete'); await click(drafterButton()); assert.match(container.textContent, /Unsaved Status/);
  await click(button('Discard changes')); assert.ok(container.querySelector('.drafterEditor'));
  await statusValue('Ryan M');
  const unload = new window.Event('beforeunload', { cancelable: true }); window.dispatchEvent(unload); assert.equal(unload.defaultPrevented, true);
  await input(container.querySelector('input[type=search]'), 'Other'); await click(button('Search jobs')); assert.ok(button('Keep editing')); await click(button('Keep editing'));
  await click(container.querySelector('input[type=checkbox]')); assert.ok(button('Keep editing')); await click(button('Keep editing'));
  await click(container.querySelector('.jobLink')); assert.ok(button('Discard changes')); assert.equal(container.querySelector('dialog[open]'), null);
  await click(button('Keep editing')); await resize(true); assert.equal(container.querySelector('.drafterEditor select').value, 'Ryan M'); assert.equal(button('Save').disabled, false);
  await resize(false); await click(button('Cancel')); assert.equal(document.activeElement, drafterButton());
});

test('Drafter failure preserves draft/error across layout changes; saving blocks transitions', async () => {
  let rejectSave;
  await mount({ mode: 'home', service: { ...service, saveJobDrafter: () => new Promise((_resolve, reject) => { rejectSave = reject; }) } });
  await click(drafterButton()); await statusValue('Ryan M'); await click(button('Save'));
  await click(statusButton()); assert.match(container.textContent, /Please wait/); assert.ok(container.querySelector('.drafterEditor')); assert.equal(button('Cancel').disabled, true);
  await React.act(async () => rejectSave(new Error('Someone changed this job'))); await flush();
  await resize(true); assert.match(container.querySelector('.drafterEditor').textContent, /Someone changed/); assert.equal(container.querySelector('.drafterEditor select').value, 'Ryan M');
  await resize(false); assert.equal(button('Save').disabled, false); await click(button('Cancel'));
});

test('Drafter respects configured constraints, legacy choices, permissions and mobile policy', async () => {
  const scenarios = [
    { metadata: { choices: ['Ryan M', 'Not Assigned'], required: true, readOnly: false }, job: { ...job, Drafter: 'Ryan M' } },
    { metadata: { choices: ['Ryan M'], required: false, readOnly: false }, job: { ...job, Drafter: 'Legacy person' } },
    { metadata: { choices: ['Ryan M'], required: false, readOnly: true }, job },
    { metadata: { choices: ['Ryan M'], required: false, readOnly: false }, job: { ...job, EffectiveBasePermissions: { High: '0', Low: '1' } } },
    { metadata: { choices: ['Ryan M'], required: false, readOnly: false }, job, mobile: true }
  ];
  for (const scenario of scenarios) {
    if (scenario.mobile) device(true);
    await mount({ mode: 'home', service: { ...service, jobs: async () => ({ items: [scenario.job] }), drafterMetadata: async () => scenario.metadata } });
    if (scenario.metadata.readOnly || scenario.mobile || scenario.job.EffectiveBasePermissions.Low === '1') assert.equal(drafterButton(), null);
    else {
      await click(drafterButton()); const select = container.querySelector('.drafterEditor select');
      if (scenario.metadata.required) assert.equal(select.querySelector('option[value=""]'), null);
      else assert.match(select.querySelector('option[value="Legacy person"]').textContent, /existing value/);
    }
    await React.act(async () => root.unmount()); root = undefined; device();
  }
});

test('narrow desktop cards can start Drafter editing and retain the Status icon', async () => {
  media.matches = true; await mount({ mode: 'home' });
  assert.ok(container.querySelector('.jobCard')); assert.ok(statusButton().querySelector('svg')); assert.equal(drafterButton().querySelector('svg'), null);
  await click(drafterButton()); await statusValue('Anthony D'); await click(button('Save')); assert.match(drafterButton().textContent, /Anthony D/);
});

test('Create Job menu supports keyboard navigation and disables only the unconfigured estimate path', async () => {
 const metadata = structuredClone(require('../preview/creationFixtures.ts').creationMetadata); metadata.estimateAvailable=false; metadata.estimateExplanation='Estimate source missing';
 await mount({ mode:'home', service: { ...service, creationMetadata: async()=>metadata } });
 await click(button('Create Job')); const menu=container.querySelector('[role=menu]'); assert.ok(menu);
 assert.equal(document.activeElement.textContent,'Enter all details manually'); assert.equal([...menu.querySelectorAll('button')][1].disabled,true);
 assert.match(menu.textContent,/Estimate source missing/);
 await React.act(async()=>menu.dispatchEvent(new window.KeyboardEvent('keydown',{key:'Escape',bubbles:true})));
 assert.equal(container.querySelector('[role=menu]'),null); assert.equal(document.activeElement.textContent,'Create Job');
 await openCreation(); assert.ok(container.querySelector('.createJobDialog[open]')); assert.equal(container.querySelector('#create-Job_x0020_Number').maxLength,7);
 assert.equal(container.querySelector('#create-Quartz').value,''); assert.equal(container.querySelector('#create-State').value,'IL');
});
test('Create Job uses the desktop policy and add permissions rather than layout width', async () => {
 device(true); await mount({mode:'home'}); assert.equal(button('Create Job'),undefined);
 await React.act(async()=>root.unmount()); root=undefined; device(false); await resize(true);
 await mount({mode:'home'}); await openCreation(); assert.ok(container.querySelector('.createJobDialog[open]'));
 await React.act(async()=>root.unmount()); root=undefined;
 const metadata=structuredClone(require('../preview/creationFixtures.ts').creationMetadata); metadata.permissions={High:'0',Low:'5'};
 await mount({mode:'home',service:{...service,creationMetadata:async()=>metadata}}); assert.equal(button('Create Job'),undefined);
});
test('creation draft survives resize, guards closing/method changes, and never writes during cancellation', async () => {
 await mount({mode:'home'}); await openCreation(); await input(container.querySelector('#create-Job_x0020_Name'),'My Draft');
 await resize(true); assert.equal(container.querySelector('#create-Job_x0020_Name').value,'My Draft'); assert.equal(container.querySelector('#create-Job_x0020_Name').disabled,false);
 await click(button('Use an existing estimate')); assert.match(container.querySelector('.createJobDialog').textContent,/Unsaved job creation/);
 await click(button('Keep editing')); assert.equal(container.querySelector('#estimateSuffix'),null);
 await click(button('Cancel')); assert.ok(container.querySelector('#creationDiscard')); await click(button('Keep editing'));
 await click(button('Use an existing estimate')); await click(button('Discard changes')); assert.ok(container.querySelector('#estimateSuffix')); assert.equal(container.querySelector('#create-Job_x0020_Name').value,'');
 await click(button('Cancel')); assert.equal(container.querySelector('.createJobDialog[open]'),null);
});
test('manual creation previews sanitized folder name, blocks repeat submission and dismissal, then opens retained workspace', async () => {
 let resolve, writes=0, submitted;
 const local={...service,createJob:async draft=>{writes++;submitted=draft;return new Promise(done=>resolve=done);}};
 await mount({mode:'home',service:local}); await openCreation(); await fillCreation(); assert.match(container.querySelector('.folderPreview').textContent,/00127N - New-A Job/);
 const form=container.querySelector('.createJobForm');
 await React.act(async()=>{form.dispatchEvent(new window.Event('submit',{bubbles:true,cancelable:true}));form.dispatchEvent(new window.Event('submit',{bubbles:true,cancelable:true}));});
 assert.equal(writes,1); assert.equal(container.querySelector('.createJobDialog .modalHeading button').disabled,true);
 assert.equal(submitted.Job_x0020_Name,'New/A Job'); assert.equal(submitted.BaseContractAmount,'0');
 const count=calls.filter(call=>call[0]==='jobs').length;
 await React.act(async()=>resolve({state:'complete',progress:{draft:submitted,folder:job.FileRef,job,completed:['documentSet','metadata']},message:'Done'})); await flush();
 assert.equal(container.querySelector('.createJobDialog[open]'),null); assert.ok(container.querySelector('.workspaceOverlay[open]')); assert.equal(new URL(window.location.href).searchParams.get('jobId'),'7');
 assert.equal(calls.filter(call=>call[0]==='jobs').length,count); assert.match(container.textContent,/Results may have changed/);
});
test('estimate selection debounces normalized prefixes and copies editable addresses without modifying estimate', async () => {
 const estimates=require('../preview/creationFixtures.ts').estimates; const searches=[];
 await mount({mode:'home',service:{...service,estimates:async(suffix)=>{searches.push(suffix);return {items:estimates};}}});
 await openCreation('Use an existing estimate'); const suffix=container.querySelector('#estimateSuffix'); await input(suffix,'EST-001');
 await React.act(async()=>{await new Promise(done=>setTimeout(done,330));}); await flush(); assert.deepEqual(searches,['001']); assert.equal(suffix.value,'001');
 await click(container.querySelector('.estimateResults button')); assert.equal(container.querySelector('#create-Street_x0020_Address').value,'100 Main Street');
 await input(container.querySelector('#create-Street_x0020_Address'),'Corrected Street'); assert.equal(estimates[0].Street,'100 Main Street');
 await click(container.querySelectorAll('.estimateResults button')[1]); assert.ok(container.querySelector('#creationDiscard')); await click(button('Keep editing')); assert.equal(container.querySelector('#create-Street_x0020_Address').value,'Corrected Street');
});
test('partial creation offers recovery with original progress; unknown outcome has no repeat-write action', async () => {
 let creates=0, recoveries=0, state='partial'; const progress={job,folder:job.FileRef,completed:['documentSet']};
 const local={...service,createJob:async draft=>{creates++;progress.draft=draft;return {state,progress,message:'Inspect this job'};},recoverJobCreation:async value=>{recoveries++;assert.equal(value,progress);return {state:'partial',progress,message:'Still incomplete'};}};
 await mount({mode:'home',service:local}); await openCreation(); await fillCreation(); await click(container.querySelector('.createJobForm [type=submit]'));
 assert.match(container.querySelector('.creationOutcome').textContent,/Job setup unfinished/); await click(button('Check and resume setup')); assert.equal(creates,1);assert.equal(recoveries,1);
 await click(button('Back to Operations Home')); await click(button('Discard changes')); state='unknown'; await openCreation(); await fillCreation(); await click(container.querySelector('.createJobForm [type=submit]'));
 assert.match(container.querySelector('.creationOutcome').textContent,/Creation outcome unknown/); assert.equal(button('Check and resume setup'),undefined); assert.equal(container.querySelector('.createJobForm'),null);
});
test('Estimate.url becomes a verified new-tab link instead of an ordinary file preview', async () => {
 let previews=0;
 await mount({service:{...service,documents:async()=>({items:[{Id:81,FSObjType:0,FileRef:job.FileRef+'/Estimate.url',FileLeafRef:'Estimate.url'}]}),estimateShortcutUrl:async()=>config.siteUrl+'/Estimates/EST-001',fileActions:async()=>{previews++;return {};}}});
 const link=[...container.querySelectorAll('a')].find(node=>node.textContent==='Estimate.url ↗');assert.ok(link);assert.equal(link.target,'_blank');assert.equal(link.dataset.interception,'off');assert.equal(previews,0);
});

test('estimate search ignores stale responses and retains paged results on retry', async () => {
 const examples=require('../preview/creationFixtures.ts').estimates; let stale, pageCalls=0;
 const local={...service,estimates:async(suffix,next)=>{if(suffix==='0')return new Promise(done=>stale=done); if(next){pageCalls++;if(pageCalls===1)throw new Error('Paging failed');return {items:[examples[1]]};}return {items:[examples[0]],next:'next20'};}};
 await mount({mode:'home',service:local});await openCreation('Use an existing estimate');
 await input(container.querySelector('#estimateSuffix'),'0');await React.act(async()=>{await new Promise(done=>setTimeout(done,320));});
 await input(container.querySelector('#estimateSuffix'),'00');await React.act(async()=>{await new Promise(done=>setTimeout(done,320));});await flush();
 await React.act(async()=>stale({items:[{...examples[1],ProjectNumber:'STALE'}]}));await flush();assert.doesNotMatch(container.querySelector('.estimateResults').textContent,/STALE/);
 await click(button('More estimates'));assert.match(container.querySelector('.estimateResults').textContent,/EST-001/);assert.match(container.textContent,/Paging failed/);
 await click(button('Retry estimates'));assert.equal(container.querySelectorAll('.estimateResults li').length,2);
});
test('creation failure keeps entered values and draft protection on navigation and unload', async () => {
 await mount({mode:'home',service:{...service,createJob:async()=>{throw new Error('Permission changed');}}});await openCreation();await fillCreation();
 await click(container.querySelector('.createJobForm [type=submit]'));assert.match(container.querySelector('.createJobDialog').textContent,/Permission changed/);assert.equal(container.querySelector('#create-Job_x0020_Number').value,'00127N');
 const event=new window.Event('beforeunload',{cancelable:true});window.dispatchEvent(event);assert.equal(event.defaultPrevented,true);
 await React.act(async()=>container.querySelector('.jobLink').dispatchEvent(new window.MouseEvent('click',{bubbles:true,cancelable:true,button:0})));await flush();
 assert.ok(container.querySelector('#creationDiscard'));assert.equal(container.querySelector('.workspaceOverlay[open]'),null);await click(button('Keep editing'));assert.equal(container.querySelector('#create-Job_x0020_Number').value,'00127N');
});

test('unknown creation can be confirmed read-only before a separate setup recovery', async () => {
 let creates=0, checks=0, resumes=0; let original;
 const local={...service,createJob:async draft=>{creates++;original={draft,folder:job.FileRef,completed:[],creationAcknowledged:true};return {state:'unknown',progress:original,message:'Verification interrupted'};},confirmJobCreation:async progress=>{checks++;assert.equal(progress,original);return {state:'partial',progress:{...progress,job,baselineEtag:'"3"',completed:['documentSet']},message:'Document Set item 7 confirmed. No changes made.'};},recoverJobCreation:async progress=>{resumes++;return {state:'complete',progress:{...progress,completed:['documentSet','metadata']},message:'Done'};}};
 await mount({mode:'home',service:local});await openCreation();await fillCreation();await click(container.querySelector('.createJobForm [type=submit]'));
 assert.ok(button('Check created job'));assert.equal(button('Check and resume setup'),undefined);
 await click(button('Check created job'));assert.equal(checks,1);assert.equal(creates,1);assert.equal(resumes,0);assert.match(container.querySelector('.creationOutcome').textContent,/Confirmed Document Set item ID: 7/);
 await click(button('Check and resume setup'));assert.equal(resumes,1);assert.equal(creates,1);assert.ok(container.querySelector('.workspaceOverlay[open]'));
});
test('confirmation stays read-only on tablets and blocks duplicate checks and dismissal while pending', async () => {
 let checks=0, done;const progress={folder:job.FileRef,completed:[]};
 const local={...service,createJob:async draft=>({state:'unknown',progress:{...progress,draft},message:'Interrupted'}),confirmJobCreation:async value=>{checks++;return new Promise(resolve=>done=()=>resolve({state:'unknown',progress:{...value,job},message:'Found; inspect existing metadata. No changes made.'}));}};
 await mount({mode:'home',service:local});await openCreation();await fillCreation();await click(container.querySelector('.createJobForm [type=submit]'));device(true);await resize(true);
 assert.equal(button('Check created job').disabled,false);await click(button('Check created job'));assert.equal(container.querySelector('.createJobDialog .modalHeading button').disabled,true);assert.equal(checks,1);
 await React.act(async()=>done());await flush();assert.ok(button('Check created job'));assert.equal(button('Check and resume setup'),undefined);assert.match(container.querySelector('.creationOutcome').textContent,/Found; inspect/);
});
