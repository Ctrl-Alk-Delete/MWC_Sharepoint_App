const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ts = require('typescript');
// Compile the actual TypeScript modules in memory, without a second implementation.
require.extensions['.ts'] = (module, file) => module._compile(ts.transpileModule(fs.readFileSync(file, 'utf8'), {
  compilerOptions: { target: ts.ScriptTarget.ES2020, module: ts.ModuleKind.CommonJS }
}).outputText, file);
const { OperationsService } = require('../src/webparts/operations/data/OperationsService.ts');
const rules = require('../src/webparts/operations/data/rules.ts');
const { defaultConfig: config } = require('../src/webparts/operations/data/defaultConfig.ts');
const permissions = { High: '0', Low: '7' };
const job = { Id: 7, Job_x0020_Number: '00127', Job_x0020_Name: 'Library', FileRef: config.jobsRoot + '/00127 Library', FileDirRef: config.jobsRoot, ContentTypeId: config.jobContentTypeId, EffectiveBasePermissions: permissions, 'odata.etag': '"3"' };
const note = { Id: 19, JobNumber: '00127', Note: 'Original', Hide: false, EffectiveBasePermissions: permissions, 'odata.etag': '"2"' };
const draft = { Job_x0020_Name: 'New name', Status: '1 Drafting', Drafter: 'Ryan M', Install_x0020_Date: '', Note: 'Updated' };
const file = { Id: 11, FileLeafRef: 'Plan #2 100%.pdf', FileRef: job.FileRef + '/Plan #2 100%.pdf', FSObjType: 0, EffectiveBasePermissions: permissions, 'odata.etag': '"4"' };
function fixture(options = {}) {
  const calls = [];
  let renamed;
  const transport = { async request(url, method, headers, body) {
    const parsed = new URL(url); calls.push({ url: parsed, method, headers, body: body ? JSON.parse(body) : undefined });
    const reply = (value, status = 200) => ({ ok: status >= 200 && status < 300, status, json: async () => value });
    if (parsed.pathname.endsWith('/_api/site')) return reply({ Id: options.siteId || '12345678-1234-1234-1234-123456789abc' }, options.siteStatus || 200);
    if (parsed.searchParams.get('$select') === 'DefaultViewUrl') return reply({ DefaultViewUrl: config.jobsRoot + '/Forms/Folder Documents.aspx' });
    if (parsed.pathname.endsWith('/getWOPIFrameUrl(0)')) return reply({ value: options.wopi === undefined ? `${config.siteUrl}/_layouts/15/WopiFrame.aspx?sourcedoc=abc&action=view` : options.wopi }, options.viewerStatus || 200);
    if (method === 'POST') { if (body && JSON.parse(body).FileLeafRef) renamed = JSON.parse(body).FileLeafRef; return reply({}, options.writeStatus || 204); }
    if (parsed.pathname.includes('UTCToLocalTime')) return reply({ value: '2026-11-17T00:00:00' });
    if (parsed.pathname.includes('LocalTimeToUTC')) return reply({ value: '2026-11-18T06:00:00Z' });
    if (parsed.pathname.includes("getbyinternalnameortitle('Status')")) return reply({ Choices: ['1 Drafting', '5 Complete'], ...options.statusField });
    if (parsed.pathname.includes("getbyinternalnameortitle('Drafter')")) return reply({ Choices: ['Ryan M', 'Not Assigned'], ...options.drafterField });
    if (parsed.pathname.includes("getbyinternalnameortitle('Document_x0020_Type')")) return reply({ Choices: ['Architectural Drawings', 'Photos'], Required: false, ReadOnlyField: false, FillInChoice: false, ...options.documentField });
    if (parsed.pathname.includes(`guid'${config.notesListId}'`)) {
      if (parsed.pathname.endsWith('/items(19)')) return reply({ ...note, ...options.note });
      if (parsed.pathname.endsWith('/items')) return reply({ value: [note], 'odata.nextLink': options.next });
      return reply({ EffectiveBasePermissions: options.permissions || permissions });
    }
    if (parsed.pathname.endsWith('/items(7)')) return reply({ ...job, ...options.job });
    if (parsed.pathname.endsWith('/items(11)')) return reply({ ...file, ...options.file, ...(renamed ? { FileLeafRef: renamed, FileRef: job.FileRef + '/' + renamed } : {}) });
    if (parsed.searchParams.get('$select') === 'Id') return reply({ value: options.duplicates ? [{ Id: 7 }, { Id: 8 }] : [{ Id: 7 }] });
    return reply({ value: options.items || [job], 'odata.nextLink': options.next });
  } };
  return { service: new OperationsService(options.config || config, transport, options.editingBlocked || (() => false), options.pdfLaunch), calls };
}

test('job query selects top-level document sets and preserves exact numbers and escaped prefixes', async () => {
  const { service, calls } = fixture(); await service.jobs("00'O", false);
  const filter = calls[0].url.searchParams.get('$filter');
  assert.ok(filter.includes(`FileDirRef eq '${config.jobsRoot}'`));
  assert.ok(filter.includes(`startswith(ContentTypeId,'${config.jobContentTypeId}')`));
  assert.ok(filter.includes("Job_x0020_Number eq '00''O'"));
  assert.ok(filter.includes("startswith(Job_x0020_Name,'00''O')"));
  assert.ok(filter.includes("Status eq null"));
  assert.equal(calls[0].url.searchParams.get('$top'), '20');
  assert.equal(calls[0].url.searchParams.get('$orderby'), 'Status asc,Job_x0020_Number asc,Id asc');
  await service.jobs('', true); assert.ok(!calls[1].url.searchParams.get('$filter').includes('Status'));
});
test('paging follows a server continuation without a source-wide fetch', async () => {
  const base = `${config.siteUrl}/_api/web/lists(guid'${config.jobsListId}')/items`;
  const next = `${base}?%24skiptoken=Paged%3DTRUE%26p_ID%3D30`;
  const { service, calls } = fixture({ next });
  const first = await service.jobs('', false); await service.jobs('', false, first.next);
  assert.equal(calls[1].url.href, new URL(next).href);
  await assert.rejects(service.jobs('', false, 'https://example.com/_api/items'), /pagination/);
});
test('deep links reject files, nested document sets and invalid IDs', async () => {
  await assert.rejects(fixture().service.job(0), /positive/);
  await assert.rejects(fixture({ job: { ContentTypeId: '0x0101' } }).service.job(7), /top-level/);
  await assert.rejects(fixture({ job: { FileDirRef: job.FileRef } }).service.job(7), /top-level/);
});
test('note reads preserve leading zeros; duplicate and blank parents block writes', async () => {
  const normal = fixture(); await normal.service.notes('00127');
  assert.equal(normal.calls[0].url.searchParams.get('$filter'), "JobNumber eq '00127'");
  const duplicate = fixture({ duplicates: true });
  await assert.rejects(duplicate.service.saveNote(job, { Note: 'New', Resolution: '', Hide: false }), /ambiguous/);
  assert.ok(duplicate.calls.every(c => c.method === 'GET'));
  await assert.rejects(normal.service.validateAssociation({ ...job, Job_x0020_Number: '' }), /no Job Number/);
});
test('desktop creation derives immutable job number and sends no wildcard overwrite', async () => {
  const { service, calls } = fixture(); await service.saveNote(job, { Note: 'New', Resolution: '', Hide: false, JobNumber: 'HACK' });
  const write = calls.find(c => c.method === 'POST');
  assert.deepEqual(write.body, { Note: 'New', Resolution: '', Hide: false, JobNumber: '00127' });
  assert.equal(write.headers['X-HTTP-Method'], undefined);
});
test('permission loss, reassociation and stale versions prevent note edits', async () => {
  for (const changes of [{ EffectiveBasePermissions: { High: '0', Low: '1' } }, { JobNumber: '999' }, { 'odata.etag': '"9"' }]) {
    const { service, calls } = fixture({ note: changes });
    await assert.rejects(service.saveNote(job, { Note: 'Changed', Resolution: '', Hide: false }, note));
    assert.ok(calls.every(c => c.method === 'GET'));
  }
});
test('job update whitelists fields and protects with the original ETag', async () => {
  const { service, calls } = fixture(); await service.saveJob(job, { ...draft, Job_x0020_Number: 'HACK' });
  const write = calls.find(c => c.method === 'POST');
  assert.equal(write.headers['IF-MATCH'], '"3"'); assert.equal(write.headers['X-HTTP-Method'], 'MERGE');
  assert.equal(write.body.Job_x0020_Number, undefined); assert.equal(write.body.Job_x0020_Name, 'New name');
});
test('412 conflicts and 403 writes surface actionable errors without retrying', async () => {
  for (const [status, text] of [[412, /Someone changed/], [403, /permission/], [503, /busy/]]) {
    const { service, calls } = fixture({ writeStatus: status });
    await assert.rejects(service.saveJob(job, draft), text);
    assert.equal(calls.filter(c => c.method === 'POST').length, 1);
  }
});
test('editing policy blocks all writes and rechecks after async validation', async () => {
  const blocked = fixture({ editingBlocked: () => true });
  await assert.rejects(blocked.service.saveJob(job, draft), /Custom editing/);
  await assert.rejects(blocked.service.saveNote(job, { Note: 'new', Resolution: '', Hide: false }), /Custom editing/);
  assert.equal(blocked.calls.length, 0);
  let checks = 0; const resized = fixture({ editingBlocked: () => ++checks > 1 });
  await assert.rejects(resized.service.saveJob(job, draft), /Custom editing/);
  assert.ok(resized.calls.every(c => c.method === 'GET'));
});
test('installation date conversion uses site timezone and preserves untouched timestamps', async () => {
  const original = { ...job, Install_x0020_Date: '2026-11-17T06:00:00Z', installationDateLocal: '2026-11-17' };
  const changed = fixture({ job: original });
  await changed.service.saveJob(original, { ...draft, Install_x0020_Date: '2026-11-18' });
  assert.equal(changed.calls.find(c => c.method === 'POST').body.Install_x0020_Date, '2026-11-18T06:00:00Z');
  const unchanged = fixture({ job: original });
  await unchanged.service.saveJob(original, { ...draft, Install_x0020_Date: '2026-11-17' });
  assert.equal(unchanged.calls.find(c => c.method === 'POST').body.Install_x0020_Date, original.Install_x0020_Date);
});
test('job-specific URLs encode values; unsafe navigation/configuration is rejected', () => {
  const link = rules.workflowUrl(config.workflowLinks[1].url, config.siteUrl, "001&'7", 'JobNumber');
  assert.equal(new URL(link).searchParams.get('FilterValue1'), "001&'7");
  assert.equal(new URL(rules.workspaceUrl(config, 7)).searchParams.get('jobId'), '7');
  assert.throws(() => rules.safeUrl('javascript:alert(1)', config.siteUrl));
  assert.throws(() => rules.validateConfig({ ...config, notesListId: '' }));
  rules.validateConfig(config);
});
test('file links preserve literal percent, hash, question mark and spaces', () => {
  const raw = `${config.jobsRoot}/00127/Plan #2 100%?.pdf`;
  const url = new URL(rules.documentUrl(raw, config.siteUrl));
  assert.equal(decodeURIComponent(url.pathname), raw);
  assert.equal(url.hash, ''); assert.equal(url.search, '');
});

test('equivalent continuation casing, quotes and GUID selectors are accepted without changing tokens', async () => {
  for (const selector of [`Lists(guid%27${config.jobsListId.toUpperCase()}%27)/Items`, `lists('${config.jobsListId}')/items`, `lists/getById('${config.jobsListId}')/items`]) {
    const next = `${config.siteUrl}/_api/Web/${selector}?%24skiptoken=Paged%3DTRUE%26p_Status%3D2%2520Out%2520For%2520Review%26p_ID%3D100`;
    const { service, calls } = fixture();
    await service.jobs('', false, next);
    assert.equal(calls[0].url.search, new URL(next).search);
  }
});
test('paging rejects other webs, lists, credentials and non-item resources before fetching', async () => {
  for (const next of [
    `${config.siteUrl}/_api/web/lists(guid'${config.notesListId}')/items`,
    `${config.siteUrl}-Other/_api/web/lists(guid'${config.jobsListId}')/items`,
    `${config.siteUrl}/_api/web/lists(guid'${config.jobsListId}')/fields`,
    `${config.siteUrl.replace('https://', 'https://user:password@')}/_api/web/lists(guid'${config.jobsListId}')/items`
  ]) {
    const { service, calls } = fixture(); await assert.rejects(service.jobs('', false, next), /pagination/); assert.equal(calls.length, 0);
  }
});
test('shared pagination also accepts equivalent Notes and Documents resources', async () => {
  const { service, calls } = fixture({ items: [file] });
  await service.notes('00127', `${config.siteUrl}/_api/Web/Lists('${config.notesListId}')/Items?$skiptoken=next`);
  await service.documents(job, job.FileRef, `${config.siteUrl}/_api/Web/Lists('${config.jobsListId}')/Items?$skiptoken=next`);
  assert.equal(calls.length, 2);
});
test('folder navigation and returned documents stay inside the selected Document Set', async () => {
  const { service } = fixture();
  for (const path of [config.jobsRoot, job.FileRef + '/../Other', job.FileRef + 'Sibling', job.FileRef + '/../../Other']) {
    assert.throws(() => service.documents(job, path), /inside/);
  }
  await assert.rejects(fixture({ items: [{ ...file, FileRef: config.jobsRoot + '/Other/secret.pdf' }] }).service.documents(job, job.FileRef), /inside/);
});
test('file previews resolve viewing, native library editing and Office app actions without file edits', async () => {
  const { service, calls } = fixture(); const result = await service.fileActions(job, file);
  assert.match(result.previewUrl, /WopiFrame.aspx/); assert.equal(result.browserUrl, result.previewUrl);
  const edit = new URL(result.sharePointUrl);
  assert.equal(edit.searchParams.get('FilterField1'), 'ID'); assert.equal(edit.searchParams.get('FilterValue1'), '11');
  assert.equal(edit.searchParams.get('RootFolder'), job.FileRef);
  assert.equal(edit.searchParams.has('id'), false); assert.equal(edit.searchParams.has('parent'), false);
  assert.equal(result.downloadUrl, undefined);
  assert.equal(result.appUrl, undefined);
  assert.equal(calls.filter(call => call.method === 'POST').length, 1);
  assert.ok(calls.every(call => !call.headers['X-HTTP-Method']));
  const office = { ...file, FileLeafRef: 'Estimate.xlsx', FileRef: job.FileRef + '/Estimate.xlsx' };
  const officeResult = await fixture({ file: office }).service.fileActions(job, office);
  assert.match(officeResult.appUrl, /^ms-excel:ofv\|u\|https:/);
});
test('unsupported, untrusted and unavailable viewers fall back to SharePoint without downloading', async () => {
  for (const options of [{ wopi: '' }, { wopi: 'https://evil.example/preview' }, { wopi: rules.documentUrl(file.FileRef, config.siteUrl) }, { viewerStatus: 403 }]) {
    const result = await fixture(options).service.fileActions(job, file);
    assert.equal(result.previewUrl, undefined);
    assert.match(decodeURIComponent(new URL(result.browserUrl).pathname), /Forms\/Folder Documents.aspx/);
    assert.equal(new URL(result.browserUrl).searchParams.get('id'), file.FileRef);
  }
});
test('image previews use an image URL; moving files cannot escape a job', async () => {
  const image = { ...file, FileLeafRef: 'Photo.png', FileRef: job.FileRef + '/Photo.png' };
  const result = await fixture({ file: image }).service.fileActions(job, image);
  assert.equal(result.imageUrl, rules.documentUrl(image.FileRef, config.siteUrl)); assert.equal(result.previewUrl, undefined);
  await assert.rejects(fixture({ file: { FileRef: config.jobsRoot + '/Other/Plan.pdf' } }).service.fileActions(job, file), /inside/);
});
test('directions require an identifiable address; job-name fallback and literal choice values are preserved', () => {
  assert.equal(rules.directionsUrl(job), undefined);
  const addressed = { ...job, Street_x0020_Address: '100 A & B Street', City: 'Chicago', State: 'IL', Zip: '00127' };
  assert.equal(new URL(rules.directionsUrl(addressed)).searchParams.get('destination'), '100 A & B Street, Chicago, IL, 00127');
  assert.equal(rules.jobName({ ...job, Job_x0020_Name: '', FileLeafRef: 'Actual folder name' }), 'Actual folder name');
  assert.equal(rules.officeAppUrl('Plan.pdf', 'https://example.com/Plan.pdf'), undefined);
});

test('primary palette has readable contrast on light surfaces and white header text', () => {
  const luminance = hex => {
    const channels = hex.match(/../g).map(pair => parseInt(pair, 16) / 255).map(value => value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4);
    return channels[0] * 0.2126 + channels[1] * 0.7152 + channels[2] * 0.0722;
  };
  for (const [foreground, background] of [['ffffff', '363f59'], ['363f59', 'ffffff'], ['596378', 'ffffff'], ['dce2f1', '363f59']]) {
    const values = [luminance(foreground), luminance(background)].sort((a, b) => b - a);
    assert.ok((values[0] + 0.05) / (values[1] + 0.05) >= 4.5, `${foreground} on ${background}`);
  }
});

test('classification updates only its field with original ETag and rereads the saved row', async () => {
  const { service, calls } = fixture();
  const updated = await service.saveDocumentType(job, file, 'Photos');
  const write = calls.find(call => call.method === 'POST');
  assert.deepEqual(write.body, { Document_x0020_Type: 'Photos' });
  assert.equal(write.headers['IF-MATCH'], '"4"');
  assert.equal(updated.Id, file.Id);
  assert.ok(calls.at(-1).url.searchParams.get('$select').includes('Modified'));
  const cleared = fixture(); await cleared.service.saveDocumentType(job, file, '');
  assert.deepEqual(cleared.calls.find(call => call.method === 'POST').body, { Document_x0020_Type: null });
});

test('classification rejects folders, moved files, lost permission, missing ETags and concurrent edits without writes', async () => {
  for (const changes of [{ FSObjType: 1 }, { FileRef: config.jobsRoot + '/Other/file.pdf' }, { EffectiveBasePermissions: { High: '0', Low: '1' } }, { 'odata.etag': '"9"' }, { 'odata.etag': undefined }]) {
    const { service, calls } = fixture({ file: changes });
    await assert.rejects(service.saveDocumentType(job, file, 'Photos'));
    assert.ok(calls.every(call => call.method === 'GET'));
  }
  const folder = fixture(); await assert.rejects(folder.service.saveDocumentType(job, { ...file, FSObjType: 1 }, 'Photos'), /Only files/);
  const movedJob = fixture({ job: { FileRef: job.FileRef + ' renamed' } });
  await assert.rejects(movedJob.service.saveDocumentType(job, file, 'Photos'), /job folder moved/);
});

test('classification respects required/read-only choices, legacy values, mobile and write conflicts', async () => {
  await assert.rejects(fixture({ documentField: { Required: true } }).service.saveDocumentType(job, file, ''), /Choose/);
  await assert.rejects(fixture({ documentField: { ReadOnlyField: true } }).service.saveDocumentType(job, file, 'Photos'), /read-only/);
  await assert.rejects(fixture().service.saveDocumentType(job, file, 'Invented'), /existing/);
  await fixture({ file: { Document_x0020_Type: 'Legacy' } }).service.saveDocumentType(job, { ...file, Document_x0020_Type: 'Legacy' }, 'Legacy');
  await assert.rejects(fixture({ editingBlocked: () => true }).service.saveDocumentType(job, file, 'Photos'), /Custom editing is unavailable/);
  let desktopChecks = 0;
  await assert.rejects(fixture({ editingBlocked: () => ++desktopChecks > 1 }).service.saveDocumentType(job, file, 'Photos'), /Custom editing is unavailable/);
  await assert.rejects(fixture({ writeStatus: 412 }).service.saveDocumentType(job, file, 'Photos'), /Someone changed/);
});

test('SharePoint-provided embed URLs are accepted without using the download endpoint', async () => {
  const embedUrl = config.siteUrl + '/_layouts/15/embed.aspx?UniqueId=12345678-1234-1234-1234-123456789abc';
  const { service, calls } = fixture({ wopi: embedUrl });
  const result = await service.fileActions(job, file);
  assert.equal(result.previewUrl, embedUrl); assert.equal(result.previewMessage, undefined);
  assert.equal(calls[0].url.searchParams.get('$expand'), 'File');
  assert.ok(calls[0].url.searchParams.get('$select').includes('File/UniqueId'));
});

test('PDFs without WOPI use only the verified file GUID for the SharePoint embed fallback', async () => {
  const guid = '12345678-1234-1234-1234-123456789abc';
  for (const options of [{ wopi: '' }, { viewerStatus: 403 }, { wopi: 'https://evil.example/embed.aspx' }]) {
    const { service, calls } = fixture({ ...options, file: { File: { UniqueId: '{' + guid + '}' } } });
    const result = await service.fileActions(job, file);
    const preview = new URL(result.previewUrl);
    assert.equal(preview.origin, new URL(config.siteUrl).origin);
    assert.equal(preview.pathname, '/sites/MWC/_layouts/15/embed.aspx');
    assert.equal(preview.searchParams.get('UniqueId'), guid);
    assert.match(decodeURIComponent(new URL(result.browserUrl).pathname), /Forms\/Folder Documents.aspx/);
    assert.equal(result.previewMessage, undefined);
    assert.ok(calls.every(call => !call.headers['X-HTTP-Method']));
  }
  const invalid = await fixture({ wopi: '', file: { File: { UniqueId: 'not-a-guid' } } }).service.fileActions(job, file);
  assert.equal(invalid.previewUrl, undefined); assert.match(invalid.previewMessage, /identifier.*unavailable/);
});

test('viewer failures and unsupported URLs have distinct explanations and non-PDFs do not get PDF fallback', async () => {
  const empty = await fixture({ wopi: '' }).service.fileActions(job, file);
  assert.match(empty.previewMessage, /did not return a viewing URL/);
  const denied = await fixture({ viewerStatus: 403 }).service.fileActions(job, file);
  assert.match(denied.previewMessage, /lookup failed.*permission/);
  const unsupported = await fixture({ wopi: config.siteUrl + '/Forms/View.aspx' }).service.fileActions(job, file);
  assert.match(unsupported.previewMessage, /does not support/);
  const cad = { ...file, FileLeafRef: 'Plan.dwg', FileRef: job.FileRef + '/Plan.dwg' };
  const result = await fixture({ wopi: '', file: { ...cad, File: { UniqueId: '12345678-1234-1234-1234-123456789abc' } } }).service.fileActions(job, cad);
  assert.equal(result.previewUrl, undefined);
});

test('native edit routes identify the verified file in nested folders and cache the actual library view', async () => {
  const path = job.FileRef + '/Sub #1 100%/Plan #2 100%.pdf';
  const nested = { ...file, FileRef: path };
  const { service, calls } = fixture({ file: nested });
  for (let index = 0; index < 2; index++) {
    const result = await service.fileActions(job, nested);
    const edit = new URL(result.sharePointUrl);
    assert.equal(edit.origin, new URL(config.siteUrl).origin);
    assert.match(decodeURIComponent(edit.pathname), /Forms\/Folder Documents.aspx/);
    assert.equal(edit.searchParams.get('RootFolder'), job.FileRef + '/Sub #1 100%');
    assert.equal(edit.searchParams.get('FilterValue1'), String(file.Id));
    assert.equal(edit.searchParams.get('FilterType1'), 'Counter');
    assert.equal(edit.hash, ''); assert.ok(!result.sharePointUrl.includes('download.aspx'));
  }
  assert.equal(calls.filter(call => call.url.searchParams.get('$select') === 'DefaultViewUrl').length, 1);
});

const pdfContext = { enabled: true, eligible: () => true, email: 'pilot+test@example.com', userId: '33333333-3333-3333-3333-333333333333' };
const pdfGuid = '22222222-2222-2222-2222-222222222222';
test('PDF pilot constructs the direct handoff from verified GUIDs, cached source site and signed-in identity', async () => {
  const name = 'Résumé #1 100% & notes.PDF';
  const { service, calls } = fixture({ pdfLaunch: pdfContext, file: { FileLeafRef: name, File: { UniqueId: '{' + pdfGuid + '}' } } });
  for (let index = 0; index < 2; index++) {
    const result = await service.fileActions(job, file); const url = new URL(result.pdfAppUrl);
    assert.equal(url.protocol, 'odopen:'); assert.equal(url.pathname, '/');
    assert.equal(url.searchParams.get('fileId'), pdfGuid); assert.notEqual(url.searchParams.get('fileId'), String(file.Id));
    assert.equal(url.searchParams.get('siteId'), '{12345678-1234-1234-1234-123456789abc}');
    assert.equal(url.searchParams.get('listId'), '{' + config.jobsListId + '}');
    assert.equal(url.searchParams.get('webUrl'), config.siteUrl);
    assert.equal(url.searchParams.get('fileName'), name); assert.equal(url.searchParams.get('userEmail'), pdfContext.email);
    assert.equal(url.searchParams.get('userId'), pdfContext.userId);
    assert.ok(result.sharePointUrl); assert.equal(result.pdfAppMessage, undefined);
  }
  const siteReads = calls.filter(call => call.url.pathname.endsWith('/_api/site'));
  assert.equal(siteReads.length, 1); assert.equal(siteReads[0].url.origin + siteReads[0].url.pathname, config.siteUrl + '/_api/site');
  assert.ok(calls.every(call => !call.headers['X-HTTP-Method']));
});

test('PDF pilot defaults off and degrades safely for ineligible devices or missing launch information', async () => {
  for (const options of [{}, { pdfLaunch: { ...pdfContext, enabled: false } }, { pdfLaunch: { ...pdfContext, eligible: () => false } },
    { pdfLaunch: { ...pdfContext, userId: undefined } }, { pdfLaunch: { ...pdfContext, email: undefined } },
    { pdfLaunch: pdfContext, siteStatus: 403 }, { pdfLaunch: pdfContext, siteId: 'invalid' },
    { pdfLaunch: { ...pdfContext, userId: '7' } }]) {
    const result = await fixture({ file: { File: { UniqueId: pdfGuid } }, ...options }).service.fileActions(job, file);
    assert.equal(result.pdfAppUrl, undefined); assert.ok(result.sharePointUrl); assert.ok(result.previewUrl);
    if (options.pdfLaunch?.enabled) assert.ok(result.pdfAppMessage);
  }
  const missing = await fixture({ pdfLaunch: pdfContext }).service.fileActions(job, file);
  assert.equal(missing.pdfAppUrl, undefined); assert.match(missing.pdfAppMessage, /file information/);
});

test('pilot never gives non-PDF files the OneDrive PDF handoff and preserves Office actions', async () => {
  const office = { ...file, FileLeafRef: 'Estimate.xlsx', FileRef: job.FileRef + '/Estimate.xlsx', File: { UniqueId: pdfGuid } };
  const { service, calls } = fixture({ pdfLaunch: pdfContext, file: office });
  const result = await service.fileActions(job, office);
  assert.equal(result.pdfAppUrl, undefined); assert.match(result.appUrl, /^ms-excel:/);
  assert.ok(!calls.some(call => call.url.pathname.endsWith('/_api/site')));
});

test('PDF launch builder rejects numeric or invalid GUIDs, unsafe source URLs and non-PDF names', () => {
  const { pdfLaunchUrl } = require('../src/webparts/operations/data/pdfLaunch.ts');
  const valid = { fileId: pdfGuid, siteId: pdfGuid, listId: config.jobsListId, userId: pdfContext.userId, email: pdfContext.email, webUrl: config.siteUrl, fileName: 'a.pdf' };
  for (const change of [{ fileId: '11' }, { siteId: '' }, { listId: 'bad' }, { email: 'bad' }, { webUrl: 'http://example.com' }, { webUrl: 'https://user@example.com' }, { fileName: 'a.pdf.exe' }]) assert.throws(() => pdfLaunchUrl({ ...valid, ...change }));
});

test('PDF pilot queries the configured source site when the page is hosted elsewhere', async () => {
  const source = { ...config, siteUrl: 'https://midwestwc.sharepoint.com/sites/PilotData', jobsRoot: '/sites/PilotData/Active Projects' };
  const sourceJob = { ...job, FileRef: source.jobsRoot + '/Job', FileDirRef: source.jobsRoot };
  const sourceFile = { ...file, FileRef: sourceJob.FileRef + '/Plan.pdf', File: { UniqueId: pdfGuid } };
  const { service, calls } = fixture({ config: source, file: sourceFile, pdfLaunch: pdfContext });
  const result = await service.fileActions(sourceJob, sourceFile);
  const link = new URL(result.pdfAppUrl);
  assert.equal(link.searchParams.get('webUrl'), source.siteUrl);
  assert.ok(calls.some(call => call.url.href === source.siteUrl + '/_api/site?$select=Id'));
  assert.ok(calls.every(call => call.url.pathname.startsWith('/sites/PilotData/')));
});

test('Status-only saves whitelist the field and work without a Job Number or association query', async () => {
  const { service, calls } = fixture({ job: { Job_x0020_Number: '' }, duplicates: true });
  await service.saveJobStatus({ ...job, Job_x0020_Number: '' }, '5 Complete');
  const write = calls.find(call => call.method === 'POST');
  assert.deepEqual(write.body, { Status: '5 Complete' }); assert.equal(write.headers['IF-MATCH'], '"3"');
  assert.equal(write.headers['X-HTTP-Method'], 'MERGE');
  assert.ok(!calls.some(call => call.url.searchParams.get('$select') === 'Id'));
  assert.equal(calls.at(-1).method, 'GET');
});

test('Status metadata is cached and shared without fetching unrelated metadata for Home', async () => {
  const { service, calls } = fixture();
  await service.statusMetadata(); await service.statusMetadata();
  assert.equal(calls.length, 1); await service.metadata();
  assert.equal(calls.filter(call => call.url.pathname.includes("getbyinternalnameortitle('Status')")).length, 1);
});

test('Status-only saves reject permissions, stale ETags, invalid choices and mobile writes', async () => {
  for (const options of [{ job: { EffectiveBasePermissions: { High: '0', Low: '1' } } }, { job: { 'odata.etag': '"9"' } }, { editingBlocked: () => true }]) {
    const { service, calls } = fixture(options); await assert.rejects(service.saveJobStatus(job, '5 Complete'));
    assert.ok(calls.every(call => call.method === 'GET'));
  }
  await assert.rejects(fixture().service.saveJobStatus(job, 'Invented'), /Choose/);
  await assert.rejects(fixture({ writeStatus: 412 }).service.saveJobStatus(job, '5 Complete'), /Someone changed/);
});

test('Status save enforces required and read-only field constraints and rechecks desktop after validation', async () => {
  await assert.rejects(fixture({ statusField: { Required: true } }).service.saveJobStatus(job, ''), /Choose/);
  await assert.rejects(fixture({ statusField: { ReadOnlyField: true } }).service.saveJobStatus(job, '5 Complete'), /read-only/);
  const optional = fixture(); await optional.service.saveJobStatus(job, '');
  assert.deepEqual(optional.calls.find(call => call.method === 'POST').body, { Status: null });
  let checks = 0; await assert.rejects(fixture({ editingBlocked: () => ++checks > 1 }).service.saveJobStatus(job, '5 Complete'), /Custom editing is unavailable/);
});

test('all badge text palettes meet normal-text contrast on their light surfaces', () => {
  const css = fs.readFileSync(require('node:path').join(__dirname, '../src/webparts/operations/components/Operations.module.scss'), 'utf8');
  const luminance = hex => { const values = hex.match(/../g).map(channel => parseInt(channel, 16) / 255).map(value => value <= .04045 ? value / 12.92 : ((value + .055) / 1.055) ** 2.4); return values[0] * .2126 + values[1] * .7152 + values[2] * .0722; };
  const palettes = [...css.matchAll(/\.tone-\w+ \{ background: #([a-f0-9]{6}); color: #([a-f0-9]{6});/g)];
  assert.equal(palettes.length, 12);
  for (const [, background, foreground] of palettes) assert.ok((luminance(background) + .05) / (luminance(foreground) + .05) >= 4.5, foreground);
});


test('file rename preserves extension and changes only FileLeafRef with original ETag', async () => {
  const { service, calls } = fixture();
  const saved = await service.renameFile(job, file, "New #100% O'Brien");
  const writes = calls.filter(call => call.method === 'POST');
  assert.equal(writes.length, 1);
  assert.deepEqual(writes[0].body, { FileLeafRef: "New #100% O'Brien.pdf" });
  assert.equal(writes[0].headers['IF-MATCH'], file['odata.etag']);
  assert.equal(writes[0].headers['X-HTTP-Method'], 'MERGE');
  assert.equal(saved.FileLeafRef, "New #100% O'Brien.pdf");
});

test('rename and recycle reject stale files, moved files, folders, missing versions and permissions', async () => {
  for (const method of ['renameFile', 'recycleFile']) {
    for (const changes of [
      { EffectiveBasePermissions: { High: '0', Low: '1' } }, { 'odata.etag': '"9"' },
      { 'odata.etag': undefined }, { FSObjType: 1 }, { Id: 99 },
      { FileRef: job.FileRef + '/Elsewhere.pdf' }, { FileRef: config.jobsRoot + '/Other/file.pdf' }
    ]) {
      const { service, calls } = fixture({ file: changes });
      await assert.rejects(service[method](job, file, 'Changed'));
      assert.ok(calls.every(call => call.method === 'GET'));
    }
    const mobile = fixture({ editingBlocked: () => true });
    await assert.rejects(mobile.service[method](job, file, 'Changed'), /Custom editing is unavailable/);
    assert.equal(mobile.calls.length, 0);
    const movedJob = fixture({ job: { FileRef: config.jobsRoot + '/Moved' } });
    await assert.rejects(movedJob.service[method](job, file, 'Changed'), /folder moved/);
    assert.ok(movedJob.calls.every(call => call.method === 'GET'));
    const folder = fixture();
    await assert.rejects(folder.service[method](job, { ...file, FSObjType: 1 }, 'Changed'), /folder/);
  }
});
test('file writes recheck desktop after reads and never repeat failed mutations', async () => {
  for (const method of ['renameFile', 'recycleFile']) {
    let checks = 0;
    const changed = fixture({ editingBlocked: () => ++checks > 1, file: { EffectiveBasePermissions: { High: '0', Low: '15' } } });
    await assert.rejects(changed.service[method](job, file, 'Changed'), /Custom editing is unavailable/);
    assert.ok(changed.calls.every(call => call.method === 'GET'));
    for (const status of [403, 409, 412, 429, 503]) {
      const failed = fixture({ writeStatus: status, file: { EffectiveBasePermissions: { High: '0', Low: '15' } } });
      if (method === 'recycleFile') assert.equal((await failed.service[method](job, file)).state, 'unknown');
      else await assert.rejects(failed.service[method](job, file, 'Changed'));
      assert.equal(failed.calls.filter(call => call.method === 'POST').length, 1);
    }
  }
});
test('filename validation preserves extensions and rejects invalid or reserved names', () => {
  assert.equal(rules.renamedFileName('Old.PDF', 'New'), 'New.PDF');
  assert.equal(rules.renamedFileName('README', 'Guide'), 'Guide');
  for (const name of ['', '  ', ' Leading', 'Trailing ', 'Trailing.', '../other', 'a/b', 'a\\b', 'a:b', 'a?b', 'a*b', 'CON', '~$temp', 'a'.repeat(256), 'a' + String.fromCharCode(0)]) {
    assert.throws(() => rules.renamedFileName('Old.pdf', name));
  }
  assert.throws(() => rules.renamedFileName('README', 'Guide.pdf'), /extensionless/);
  assert.throws(() => rules.renamedFileName('old.ini', 'desktop'));
});

test('mobile file link uses verified original path independently of the embedded viewer and PDF pilot', async () => {
  const path = job.FileRef + "/Nested #100%/Plan ? O'Brien.pdf";
  const nested = { ...file, FileRef: path, FileLeafRef: "Plan ? O'Brien.pdf" };
  const { service, calls } = fixture({ file: nested, editingBlocked: () => true });
  const actions = await service.fileActions(job, nested);
  const url = new URL(actions.fileUrl);
  assert.equal(actions.fileUrl, rules.documentUrl(path, config.siteUrl));
  assert.equal(url.origin, new URL(config.siteUrl).origin);
  assert.equal(decodeURIComponent(url.pathname), path);
  assert.equal(url.search, ''); assert.equal(url.hash, '');
  assert.notEqual(actions.fileUrl, actions.previewUrl); assert.notEqual(actions.fileUrl, actions.browserUrl);
  assert.equal(actions.pdfAppUrl, undefined);
  assert.ok(calls.every(call => call.method === 'GET' || call.url.pathname.endsWith('/getWOPIFrameUrl(0)')));
  for (const changes of [{ FileRef: job.FileRef + '/Moved.pdf' }, { FileRef: '/sites/Other/Plan.pdf' }, { FSObjType: 1 }]) {
    await assert.rejects(fixture({ file: changes }).service.fileActions(job, file));
  }
});
test('mobile PDF platform detection includes desktop-mode iPads without using viewport width', () => {
  const { isMobilePdfPlatform } = require('../src/webparts/operations/data/pdfLaunch.ts');
  for (const userAgent of ['Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X)', 'Mozilla/5.0 (iPad; CPU OS 18_0 like Mac OS X)', 'Mozilla/5.0 (Linux; Android 15; Pixel 9)']) {
    assert.equal(isMobilePdfPlatform({ userAgent, platform: '', maxTouchPoints: 0 }), true);
  }
  assert.equal(isMobilePdfPlatform({ userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X)', platform: 'MacIntel', maxTouchPoints: 5 }), true);
  for (const platform of ['Win32', 'Linux x86_64', 'MacIntel']) {
    assert.equal(isMobilePdfPlatform({ userAgent: 'Desktop', platform, maxTouchPoints: 0 }), false);
  }
  assert.equal(isMobilePdfPlatform({ userAgent: 'Desktop', platform: 'Win32', maxTouchPoints: 10 }), false);
});

test('native sharing URL uses the configured web, library and verified item, with read-only requests only', async () => {
  const nested = { ...file, FileRef: job.FileRef + '/Plans #1 100%/A & B.pdf', FileLeafRef: 'A & B.pdf', EffectiveBasePermissions: { High: '0', Low: '1' } };
  const { service, calls } = fixture({ file: nested, editingBlocked: () => true });
  const url = new URL(await service.sharingDialogUrl(job, nested));
  assert.equal(url.origin + url.pathname, config.siteUrl + '/_layouts/15/sharedialog.aspx');
  assert.equal(url.searchParams.get('listId'), '{' + config.jobsListId + '}');
  assert.equal(url.searchParams.get('listItemId'), String(file.Id)); assert.equal(url.searchParams.get('clientId'), 'sharePoint');
  assert.equal(url.searchParams.size, 3); assert.equal(url.hash, '');
  assert.ok(calls.every(call => call.method === 'GET'));
});

test('sharing revalidates the job and file and rejects folders, unrelated or moved records', async () => {
  for (const changes of [{ Id: 12 }, { FSObjType: 1 }, { FileRef: config.jobsRoot + '/Other/Plan.pdf' }, { FileLeafRef: 'Renamed.pdf' }]) {
    const { service, calls } = fixture({ file: changes });
    await assert.rejects(service.sharingDialogUrl(job, file)); assert.ok(calls.every(call => call.method === 'GET'));
  }
  await assert.rejects(fixture().service.sharingDialogUrl(job, { ...file, FSObjType: 1 }), /file/);
  await assert.rejects(fixture().service.sharingDialogUrl(job, { ...file, Id: 0 }), /file/);
  await assert.rejects(fixture({ job: { FileRef: job.FileRef + ' moved' } }).service.sharingDialogUrl(job, file), /folder moved/);
});

test('sharing targets the data site rather than the page hosting site', async () => {
  const source = { ...config, siteUrl: 'https://midwestwc.sharepoint.com/sites/Data', jobsRoot: '/sites/Data/Jobs' };
  const parent = { ...job, FileRef: source.jobsRoot + '/00127', FileDirRef: source.jobsRoot };
  const document = { ...file, FileRef: parent.FileRef + '/Plan.pdf' };
  const { service, calls } = fixture({ config: source, job: parent, file: document });
  assert.equal(new URL(await service.sharingDialogUrl(parent, document)).pathname, '/sites/Data/_layouts/15/sharedialog.aspx');
  assert.ok(calls.every(call => call.url.pathname.startsWith('/sites/Data/')));
});

test('sharing starts minimal parent and file reads together without workspace date conversion', async () => {
  const started = []; const pending = [];
  const transport = { request(url, method) {
    const parsed = new URL(url); started.push({ url: parsed, method });
    return new Promise(resolve => pending.push(value => resolve({ ok: true, status: 200, json: async () => value })));
  } };
  const service = new OperationsService(config, transport, () => false);
  const result = service.sharingDialogUrl(job, file);
  assert.equal(started.length, 2, 'both reads start before either response is available');
  assert.equal(started[0].url.searchParams.get('$select'), 'Id,FileRef,FileDirRef,ContentTypeId');
  assert.equal(started[1].url.searchParams.get('$select'), 'Id,FileRef,FileLeafRef,FSObjType');
  assert.ok(started.every(call => call.method === 'GET' && !call.url.searchParams.has('$expand')));
  pending[1](file); pending[0]({ ...job, Install_x0020_Date: '2026-11-17T06:00:00Z' });
  assert.equal(new URL(await result).searchParams.get('listItemId'), String(file.Id));
  assert.equal(started.length, 2, 'no timezone or other workspace requests');
});

test('parallel sharing validation still rejects invalid parents and read failures', async () => {
  for (const changes of [{ ContentTypeId: '0x0101' }, { FileDirRef: job.FileRef }, { Id: 8 }]) {
    await assert.rejects(fixture({ job: changes }).service.sharingDialogUrl(job, file));
  }
  for (const failedId of [job.Id, file.Id]) {
    const transport = { async request(url) {
      if (new URL(url).pathname.endsWith(`/items(${failedId})`)) return { ok: false, status: 403, json: async () => ({}) };
      return { ok: true, status: 200, json: async () => new URL(url).pathname.endsWith(`/items(${job.Id})`) ? job : file };
    } };
    await assert.rejects(new OperationsService(config, transport, () => false).sharingDialogUrl(job, file));
  }
});

test('rename validates parent and file concurrently with minimal fields before its conditional write', async () => {
  const reads = []; const pending = []; const writes = [];
  const transport = { async request(url, method, headers, body) {
    const parsed = new URL(url);
    if (method === 'POST') { writes.push({ headers, body: JSON.parse(body) }); return { ok: true, status: 204, json: async () => ({}) }; }
    reads.push(parsed);
    if (reads.length <= 2) return new Promise(resolve => pending.push(value => resolve({ ok: true, status: 200, json: async () => value })));
    return { ok: true, status: 200, json: async () => ({ ...file, FileLeafRef: 'New.pdf', FileRef: job.FileRef + '/New.pdf' }) };
  } };
  const result = new OperationsService(config, transport, () => false).renameFile(job, file, 'New');
  assert.equal(reads.length, 2); assert.equal(writes.length, 0);
  assert.equal(reads[0].searchParams.get('$select'), 'Id,FileRef,FileDirRef,ContentTypeId');
  assert.equal(reads[1].searchParams.get('$select'), 'Id,FileRef,FileLeafRef,FSObjType,EffectiveBasePermissions');
  pending[1](file); pending[0]({ ...job, Install_x0020_Date: '2026-11-17T06:00:00Z' });
  assert.equal((await result).FileLeafRef, 'New.pdf'); assert.equal(reads.length, 3);
  assert.equal(writes.length, 1); assert.equal(writes[0].headers['IF-MATCH'], file['odata.etag']);
});

const recycleId = '12345678-1234-1234-1234-123456789abc';
function recyclingFixture(options = {}) {
  const calls = [];
  const service = new OperationsService(config, { async request(url, method, headers, body) {
    const parsed = new URL(url); calls.push({ url: parsed, method, headers, body });
    const reply = value => ({ ok: true, status: 200, json: async () => value });
    if (method === 'POST') {
      if (options.interrupted) throw new Error('Connection lost');
      if (options.status) return { ok: false, status: options.status, json: async () => ({}) };
      if (options.empty) return { ok: true, status: 204, json: async () => { throw new Error('Empty'); } };
      return reply(options.receipt === undefined ? { value: recycleId } : options.receipt);
    }
    if (parsed.pathname.includes('/RecycleBin(')) {
      if (options.denied) return { ok: false, status: 403, json: async () => ({}) };
      return reply({ Id: recycleId, LeafName: file.FileLeafRef, DirName: job.FileRef, ItemState: 1, ...options.entry });
    }
    return reply(parsed.pathname.endsWith('/items(7)') ? job : { ...file, EffectiveBasePermissions: { High: '0', Low: '15' } });
  } }, options.editingBlocked || (() => false));
  return { service, calls };
}

test('explicit recycle posts once with JSON headers then verifies the receipt without DELETE', async () => {
  const { service, calls } = recyclingFixture();
  assert.deepEqual(await service.recycleFile(job, file), { state: 'verified', recycleBinId: recycleId });
  const writes = calls.filter(call => call.method === 'POST');
  assert.equal(writes.length, 1); assert.ok(writes[0].url.pathname.endsWith('/items(11)/recycle()'));
  assert.equal(writes[0].headers['Content-Type'], 'application/json;odata=nometadata');
  assert.equal(writes[0].headers['X-HTTP-Method'], undefined); assert.equal(writes[0].body, undefined);
  assert.ok(calls.at(-1).url.pathname.endsWith(`/RecycleBin('${recycleId}')`));
});

test('recycle parses verbose, minimal and scalar receipts', async () => {
  for (const receipt of [{ d: { Recycle: recycleId } }, { d: recycleId }, { value: recycleId }, { Recycle: recycleId }, recycleId]) {
    assert.equal((await recyclingFixture({ receipt }).service.recycleFile(job, file)).state, 'verified');
  }
});

test('empty, invalid and interrupted recycling outcomes are unknown and never repeated', async () => {
  for (const options of [{ empty: true }, { interrupted: true }, { receipt: {} }, { receipt: { value: 'invalid' } }, { receipt: { value: '00000000-0000-0000-0000-000000000000' } }, { status: 503 }]) {
    const { service, calls } = recyclingFixture(options);
    assert.deepEqual(await service.recycleFile(job, file), { state: 'unknown' });
    assert.equal(calls.filter(call => call.method === 'POST').length, 1);
    assert.equal(calls.filter(call => call.url.pathname.includes('/RecycleBin(')).length, 0);
  }
});

test('verification failures retain receipts, and checking again only reads', async () => {
  for (const options of [{ denied: true }, { entry: { Id: 'bad' } }, { entry: { LeafName: 'Other.pdf' } }, { entry: { DirName: 'Other' } }, { entry: { ItemState: 0 } }]) {
    const { service, calls } = recyclingFixture(options);
    const result = await service.recycleFile(job, file); assert.equal(result.state, 'pending');
    assert.equal(result.recycleBinId, recycleId);
    await service.verifyRecycledFile(job, file, recycleId);
    assert.equal(calls.filter(call => call.method === 'POST').length, 1);
  }
});

test('verification accepts source-web-relative directories and nested unusual filenames', async () => {
  const { service } = recyclingFixture({ entry: { DirName: job.FileRef.slice(new URL(config.siteUrl).pathname.length + 1), ItemState: 2 } });
  assert.equal((await service.verifyRecycledFile(job, file, recycleId)).state, 'verified');
  await assert.rejects(service.verifyRecycledFile(job, file, '../bad'));
  await assert.rejects(service.verifyRecycledFile(job, { ...file, FSObjType: 1 }, recycleId));
});

const devicePolicy = require('../src/webparts/operations/data/device.ts');
const desktopDevices = [
  { userAgent: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)', platform: 'Win32', maxTouchPoints: 0 },
  { userAgent: 'Mozilla/5.0 (Windows NT 10.0; ARM64)', platform: 'Win32', maxTouchPoints: 10 },
  { userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X)', platform: 'MacIntel', maxTouchPoints: 0 },
  { userAgent: 'Mozilla/5.0 (X11; Linux x86_64)', platform: 'Linux x86_64', maxTouchPoints: 0 },
  { userAgent: 'Mozilla/5.0 (X11; CrOS x86_64)', platform: 'Linux x86_64', maxTouchPoints: 0 }
];
const readOnlyDevices = [
  { userAgent: 'Mozilla/5.0 (Linux; Android 15; Phone)', platform: 'Linux armv8l', maxTouchPoints: 5 },
  { userAgent: 'Mozilla/5.0 (Linux; Android 15; Tablet)', platform: 'Linux armv8l', maxTouchPoints: 5 },
  { userAgent: 'Mozilla/5.0 (iPhone; CPU iPhone OS 18)', platform: 'iPhone', maxTouchPoints: 5 },
  { userAgent: 'Mozilla/5.0 (iPod)', platform: 'iPod', maxTouchPoints: 5 },
  { userAgent: 'Mozilla/5.0 (iPad)', platform: 'iPad', maxTouchPoints: 5 },
  { userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X)', platform: 'MacIntel', maxTouchPoints: 5 },
  { userAgent: 'Mozilla/5.0 (Windows NT 10.0)', platform: 'Win32', maxTouchPoints: 0, userAgentData: { mobile: true } },
  { userAgent: 'Unrecognized', platform: '', maxTouchPoints: 0 }
];
test('device policy recognizes desktops, gives mobile signals precedence and defaults unknown to read-only', () => {
  for (const device of desktopDevices) {
    assert.equal(devicePolicy.isDesktopDevice(device), true);
    assert.equal(devicePolicy.canEditOnDevice(true, device), true);
    assert.equal(devicePolicy.canEditOnDevice(false, device), false);
  }
  for (const device of readOnlyDevices) assert.equal(devicePolicy.canEditOnDevice(true, device), false);
  assert.match(devicePolicy.editingRestriction(false, desktopDevices[0]), /disabled for this web part/);
  assert.match(devicePolicy.editingRestriction(true, readOnlyDevices[0]), /phones and tablets/);
  assert.match(devicePolicy.editingRestriction(true, readOnlyDevices.at(-1)), /not recognized/);
});

test('all custom write entry points use the shared device/configuration policy independent of layout width', async () => {
  const invoke = [
    service => service.saveJob(job, draft), service => service.saveJobStatus(job, '1 Drafting'), service => service.saveJobDrafter(job, 'Ryan M'),
    service => service.saveNote(job, { Note: 'New', Resolution: '', Hide: false }),
    service => service.saveDocumentType(job, file, 'Photos'), service => service.renameFile(job, file, 'New'),
    service => service.recycleFile(job, file)
  ];
  for (const device of readOnlyDevices) {
    for (const call of invoke) {
      const blocked = fixture({ editingBlocked: () => !devicePolicy.canEditOnDevice(true, device) });
      await assert.rejects(call(blocked.service), /Custom editing is unavailable/);
      assert.equal(blocked.calls.length, 0);
    }
  }
  for (const device of desktopDevices) {
    for (const call of invoke) {
      const allowed = fixture({ editingBlocked: () => !devicePolicy.canEditOnDevice(true, device), file: { EffectiveBasePermissions: { High: '0', Low: '15' } } });
      await call(allowed.service); assert.equal(allowed.calls.filter(call => call.method === 'POST').length, 1);
    }
  }
  for (const call of invoke) {
    const disabled = fixture({ editingBlocked: () => !devicePolicy.canEditOnDevice(false, desktopDevices[0]) });
    await assert.rejects(call(disabled.service), /Custom editing is unavailable/); assert.equal(disabled.calls.length, 0);
  }
});

test('Drafter saves whitelist the field, preserve exact choices and do not depend on Job Number associations', async () => {
  for (const number of ['', '00127']) {
    const parent = { ...job, Job_x0020_Number: number, Drafter: 'Not Assigned', Status: '4 Production', Note: 'Keep' };
    const { service, calls } = fixture({ job: parent, duplicates: true });
    const saved = await service.saveJobDrafter(parent, 'Ryan M'); assert.equal(saved.Id, parent.Id);
    const writes = calls.filter(call => call.method === 'POST'); assert.equal(writes.length, 1);
    assert.deepEqual(writes[0].body, { Drafter: 'Ryan M' }); assert.equal(writes[0].headers['IF-MATCH'], parent['odata.etag']);
    assert.equal(writes[0].headers['X-HTTP-Method'], 'MERGE'); assert.ok(!calls.some(call => call.url.searchParams.has('$filter')));
  }
  const blank = fixture(); await blank.service.saveJobDrafter(job, ''); assert.deepEqual(blank.calls.find(call => call.method === 'POST').body, { Drafter: null });
  const unassigned = fixture(); await unassigned.service.saveJobDrafter(job, 'Not Assigned'); assert.deepEqual(unassigned.calls.find(call => call.method === 'POST').body, { Drafter: 'Not Assigned' });
});

test('Drafter metadata loads only its own field and shares its cache with workspace metadata', async () => {
  const { service, calls } = fixture({ drafterField: { Choices: { results: ['Ryan M', 'Not Assigned'] }, Required: true } });
  const [first, second] = await Promise.all([service.drafterMetadata(), service.drafterMetadata()]);
  assert.deepEqual(first, { choices: ['Ryan M', 'Not Assigned'], required: true, readOnly: false }); assert.equal(first, second);
  assert.equal(calls.length, 1); assert.equal(calls[0].url.searchParams.get('$select'), 'Choices,Required,ReadOnlyField');
  const metadata = await service.metadata(); assert.deepEqual(metadata.drafters, first.choices);
  assert.equal(calls.filter(call => call.url.pathname.includes("getbyinternalnameortitle('Drafter')")).length, 1);
  const invalid = fixture({ drafterField: { Choices: ['Ryan M', 2] } });
  await assert.rejects(invalid.service.drafterMetadata(), /unavailable/); await assert.rejects(invalid.service.drafterMetadata());
  assert.equal(invalid.calls.length, 2, 'failed metadata loads can be retried');
});

test('Drafter saves enforce live permissions, versions, field constraints and desktop guards', async () => {
  for (const options of [
    { job: { EffectiveBasePermissions: { High: '0', Low: '1' } } }, { job: { 'odata.etag': '"99"' } },
    { job: { FileRef: job.FileRef + ' moved' } }, { job: { ContentTypeId: '0x0101' } },
    { drafterField: { Required: true }, value: '' }, { drafterField: { ReadOnlyField: true } }, { value: 'Unconfigured person' },
    { editingBlocked: () => true }
  ]) {
    const { service, calls } = fixture(options);
    await assert.rejects(service.saveJobDrafter(job, options.value === undefined ? 'Ryan M' : options.value));
    assert.ok(calls.every(call => call.method === 'GET'));
  }
  const legacyJob = { ...job, Drafter: 'Legacy person' }; const legacy = fixture({ job: legacyJob });
  await legacy.service.saveJobDrafter(legacyJob, 'Legacy person'); assert.deepEqual(legacy.calls.find(call => call.method === 'POST').body, { Drafter: 'Legacy person' });
  let checks = 0; const switched = fixture({ editingBlocked: () => ++checks > 1 });
  await assert.rejects(switched.service.saveJobDrafter(job, 'Ryan M'), /Custom editing/); assert.ok(switched.calls.every(call => call.method === 'GET'));
  for (const writeStatus of [403, 409, 412, 429, 503]) {
    const failed = fixture({ writeStatus }); await assert.rejects(failed.service.saveJobDrafter(job, 'Ryan M'));
    assert.equal(failed.calls.filter(call => call.method === 'POST').length, 1);
  }
});
