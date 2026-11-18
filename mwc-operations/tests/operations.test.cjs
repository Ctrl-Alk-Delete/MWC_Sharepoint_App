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
const file = { Id: 11, FileLeafRef: 'Plan #2 100%.pdf', FileRef: job.FileRef + '/Plan #2 100%.pdf', FSObjType: 0 };
function fixture(options = {}) {
  const calls = [];
  const transport = { async request(url, method, headers, body) {
    const parsed = new URL(url); calls.push({ url: parsed, method, headers, body: body ? JSON.parse(body) : undefined });
    const reply = (value, status = 200) => ({ ok: status >= 200 && status < 300, status, json: async () => value });
    if (parsed.searchParams.get('$select') === 'DefaultViewUrl') return reply({ DefaultViewUrl: config.jobsRoot + '/Forms/Folder Documents.aspx' });
    if (parsed.pathname.endsWith('/getWOPIFrameUrl(0)')) return reply({ value: options.wopi === undefined ? `${config.siteUrl}/_layouts/15/WopiFrame.aspx?sourcedoc=abc&action=view` : options.wopi }, options.viewerStatus || 200);
    if (method === 'POST') return reply({}, options.writeStatus || 204);
    if (parsed.pathname.includes('UTCToLocalTime')) return reply({ value: '2026-11-17T00:00:00' });
    if (parsed.pathname.includes('LocalTimeToUTC')) return reply({ value: '2026-11-18T06:00:00Z' });
    if (parsed.pathname.includes("getbyinternalnameortitle('Status')")) return reply({ Choices: ['1 Drafting', '5 Complete'] });
    if (parsed.pathname.includes("getbyinternalnameortitle('Drafter')")) return reply({ Choices: ['Ryan M'] });
    if (parsed.pathname.includes(`guid'${config.notesListId}'`)) {
      if (parsed.pathname.endsWith('/items(19)')) return reply({ ...note, ...options.note });
      if (parsed.pathname.endsWith('/items')) return reply({ value: [note], 'odata.nextLink': options.next });
      return reply({ EffectiveBasePermissions: options.permissions || permissions });
    }
    if (parsed.pathname.endsWith('/items(7)')) return reply({ ...job, ...options.job });
    if (parsed.pathname.endsWith('/items(11)')) return reply({ ...file, ...options.file });
    if (parsed.searchParams.get('$select') === 'Id') return reply({ value: options.duplicates ? [{ Id: 7 }, { Id: 8 }] : [{ Id: 7 }] });
    return reply({ value: options.items || [job], 'odata.nextLink': options.next });
  } };
  return { service: new OperationsService(config, transport, options.mobile || (() => false)), calls };
}

test('job query selects top-level document sets and preserves exact numbers and escaped prefixes', async () => {
  const { service, calls } = fixture(); await service.jobs("00'O", false);
  const filter = calls[0].url.searchParams.get('$filter');
  assert.ok(filter.includes(`FileDirRef eq '${config.jobsRoot}'`));
  assert.ok(filter.includes(`startswith(ContentTypeId,'${config.jobContentTypeId}')`));
  assert.ok(filter.includes("Job_x0020_Number eq '00''O'"));
  assert.ok(filter.includes("startswith(Job_x0020_Name,'00''O')"));
  assert.ok(filter.includes("Status eq null"));
  assert.equal(calls[0].url.searchParams.get('$top'), '100');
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
test('mobile guard blocks all writes and rechecks after async validation', async () => {
  const blocked = fixture({ mobile: () => true });
  await assert.rejects(blocked.service.saveJob(job, draft), /Editing/);
  await assert.rejects(blocked.service.saveNote(job, { Note: 'new', Resolution: '', Hide: false }), /Editing/);
  assert.equal(blocked.calls.length, 0);
  let checks = 0; const resized = fixture({ mobile: () => ++checks > 1 });
  await assert.rejects(resized.service.saveJob(job, draft), /Editing/);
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
test('file previews resolve a view URL, explicit download and Office app actions without file edits', async () => {
  const { service, calls } = fixture(); const result = await service.fileActions(job, file);
  assert.match(result.previewUrl, /WopiFrame.aspx/); assert.equal(result.browserUrl, result.previewUrl);
  assert.equal(new URL(result.downloadUrl).searchParams.get('SourceUrl'), rules.documentUrl(file.FileRef, config.siteUrl));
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
