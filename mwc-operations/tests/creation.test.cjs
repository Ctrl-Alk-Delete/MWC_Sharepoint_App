const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const ts = require('typescript');
require.extensions['.ts'] = (module, file) => module._compile(ts.transpileModule(fs.readFileSync(file, 'utf8'), { compilerOptions: { target: ts.ScriptTarget.ES2020, module: ts.ModuleKind.CommonJS } }).outputText, file);
const { JobCreationService } = require('../src/webparts/operations/data/JobCreationService.ts');
const { creationFields } = require('../src/webparts/operations/data/creationModels.ts');
const { creationDefaults, creationValues, estimateAddress, estimateSuffix, folderName, validateCreation } = require('../src/webparts/operations/data/creationRules.ts');
const { defaultConfig: config } = require('../src/webparts/operations/data/defaultConfig.ts');
const { creationMetadata: metadata, estimates } = require('../preview/creationFixtures.ts');
const { documentUrl } = require('../src/webparts/operations/data/rules.ts');
const draft = { ...creationDefaults(metadata), Job_x0020_Number: '00127N', Job_x0020_Name: 'A/B #100% & Café', Quartz: 'Quartz', Tax: 'No Tax', In_x002d_Wall: 'No', BaseContractAmount: '0' };
const permissions = { High: '0', Low: '15' };
function fixture(options = {}) {
  let job, shortcut, creates = 0, uploads = 0, jobWrites = 0, awards = 0, createdReads = 0;
  const estimate = { ...estimates[0], ...(options.estimate || {}) };
  const calls = [];
  const rawFields = creationFields.map(name => ({ InternalName: name, Title: metadata.fields[name].label, TypeAsString: name === 'BaseContractAmount' ? 'Currency' : metadata.fields[name].choices ? 'Choice' : 'Text', Required: metadata.fields[name].required, ReadOnlyField: false, DefaultValue: metadata.fields[name].defaultValue, SchemaXml: `<Field MaxLength="${name === 'Job_x0020_Number' ? 7 : 255}"${name === 'BaseContractAmount' ? ' Decimals="2" Min="-100" Max="9999999"' : ''}>${(metadata.fields[name].choices || []).map(value => `<CHOICE>${value}</CHOICE>`).join('')}</Field>`, ...(options.fields?.[name] || {}) }));
  rawFields.push({ InternalName: 'Status', Title: 'Status', Required: false, ReadOnlyField: false, SchemaXml: '<Field><CHOICE>1 Drafting</CHOICE></Field>' });
  const reply = (data, status = 200) => ({ ok: status >= 200 && status < 300, status, json: async () => structuredClone(data), text: async () => typeof data === 'string' ? data : JSON.stringify(data) });
  const transport = { async request(input, method, headers, body) {
    const url = new URL(input), path = decodeURIComponent(url.pathname), args = url.searchParams;
    calls.push({ url, method, headers, body });
    if (path.endsWith('/fields')) return reply({ value: rawFields });
    if (path.endsWith('/fieldlinks')) return reply({ value: (path.includes(config.estimatesListId) ? options.estimateFieldLinks : options.fieldLinks) || [] });
    if (path.includes("getbyinternalnameortitle('Status')")) return reply({ Choices: ['Completed', 'Awarded'], ReadOnlyField: false });
    if (path.endsWith(`/lists(guid'${config.jobsListId}')`)) return reply({ EffectiveBasePermissions: options.libraryPermissions || permissions });
    if (path.includes(`guid'${config.estimatesListId}'`)) {
      if (path.endsWith('/items')) return reply({ value: options.searchItems || [estimate], '@odata.nextLink': options.next });
      if (method === 'POST') {
        awards++;
        assert.equal(headers['IF-MATCH'], '"1"'); assert.deepEqual(JSON.parse(body), { Status: 'Awarded' });
        if (options.failAwardBefore && awards === 1) throw new Error('Award interrupted before update');
        estimate.Status = 'Awarded'; estimate['odata.etag'] = '"2"';
        if (options.failAwardAfter && awards === 1) throw new Error('Award response interrupted');
        return reply({}, 204);
      }
      return reply(estimate);
    }
    if (path.endsWith('/items')) return reply({ value: options.duplicate ? [{ Id: 5 }] : job?.Job_x0020_Number === draft.Job_x0020_Number ? [{ Id: job.Id }] : [] });
    if (path.includes('GetFolderByServerRelativePath')) {
      const folder = (args.get('@p') || '').slice(1, -1).replaceAll("''", "'");
      if (args.get('$select') === 'Exists,ServerRelativeUrl') {
        const expected = { Exists: false, ServerRelativeUrl: folder };
        if (options.collisionStatus === 204) return { ok: true, status: 204, json: async () => { throw new Error('Empty response'); } };
        return reply(options.collisionEnvelope ? { d: options.collision || expected } : options.collision || expected, options.collisionStatus || 200);
      }
      if (folder.startsWith(config.estimatesRoot)) return reply(estimate);
      if (path.includes('/Files/AddUsingPath')) {
        uploads++; assert.equal(path.includes('overwrite=false'), true);
        shortcut = body;
        if (options.awardDuringSetup) { estimate.Status = 'Awarded'; estimate['odata.etag'] = '"2"'; }
        if (options.failShortcutAfter && uploads === 1) throw new Error('Shortcut response interrupted');
        return reply({ Name: 'Estimate.url' });
      }
      if (job && options.firstReadUnavailable && createdReads++ === 0) return reply({}, 503);
      return job ? reply(job) : reply({}, 404);
    }
    if (path.includes('GetFileByServerRelativePath')) return shortcut ? reply(path.endsWith('/ListItemAllFields') ? { Id: 80 } : { Name: 'Estimate.url' }) : reply({}, 404);
    if (path.endsWith('/items(80)/File/$value')) return reply(options.shortcutTarget || shortcut);
    if (path.endsWith('/items(80)')) return reply({ Id: 80, FileRef: job.FileRef + '/Estimate.url', FileLeafRef: 'Estimate.url', FSObjType: 0, File: { Length: shortcut.length } });
    if (path.endsWith('/items(70)')) {
      if (method === 'POST') {
        jobWrites++; assert.equal(headers['IF-MATCH'], '"1"');
        if (options.failMetadataBefore && jobWrites === 1) throw new Error('Metadata request interrupted');
        Object.assign(job, JSON.parse(body), { 'odata.etag': '"2"' });
        if (options.failMetadataAfter && jobWrites === 1) throw new Error('Metadata response interrupted');
        return reply({}, 204);
      }
      return reply(job);
    }
    throw new Error('Unexpected fixture request: ' + input);
  } };
  const adapter = { prepare: async () => {}, create: async (site, root, name, ct, beforeWrite) => {
    beforeWrite(); creates++;
    assert.equal(site, config.siteUrl); assert.equal(root, config.jobsRoot); assert.equal(ct, config.jobContentTypeId);
    job = { Id: 70, FileRef: root + '/' + name, FileDirRef: root, FileLeafRef: name, ContentTypeId: options.wrongType ? '0x0120' : ct, FSObjType: 1, State: 'IL', EffectiveBasePermissions: permissions, 'odata.etag': '"1"' };
    if (options.createInterrupted) throw new Error('Creation response interrupted');
    return options.receipt === undefined ? job.FileRef : options.receipt;
  } };
  return { service: new JobCreationService({ ...config, ...options.config }, transport, () => !!options.blocked, adapter), calls, estimate, get job() { return job; }, get counts() { return { creates, uploads, jobWrites, awards }; }, setShortcut(value) { shortcut = value; }, rawFields };
}

test('creation rules preserve leading zeroes, metadata names, blanks and estimate address mapping', () => {
  assert.equal(estimateSuffix('est-0012N'), '0012N'); assert.equal(estimateSuffix('EST-EST-001'), 'EST-001');
  assert.equal(folderName(draft), '00127N - A-B #100% & Café');
  assert.equal(creationValues(draft).Job_x0020_Name, draft.Job_x0020_Name);
  assert.equal(creationValues(draft).BaseContractAmount, 0);
  assert.equal(creationValues(draft).Status, '1 Drafting');
  assert.equal(creationValues(draft).Street_x0020_Address, null);
  assert.deepEqual(estimateAddress({ Street: '10 Main', Suite_x0028_s_x0029_: '200', City: '', State: 'IL', ZipCode: '00123' }), { Street_x0020_Address: '10 Main', Suite_x0028_s_x0029_: '200', City: '', State: 'IL', Zip: '00123' });
  validateCreation(draft, metadata, config.jobsRoot);
});
test('creation rules enforce required fields, classifications, nonnegative currency and complete paths', () => {
  for (const patch of [{ BaseContractAmount: '' }, { BaseContractAmount: '-1' }, { BaseContractAmount: 'NaN' }, { BaseContractAmount: '1e2' }, { Quartz: '' }, { Tax: 'other' }, { Job_x0020_Number: '12345678' }, { Job_x0020_Name: 'a'.repeat(255) }]) assert.throws(() => validateCreation({ ...draft, ...patch }, metadata, config.jobsRoot));
  const precision = structuredClone(metadata); precision.fields.BaseContractAmount.decimals = 2;
  assert.throws(() => validateCreation({ ...draft, BaseContractAmount: '1.234' }, precision, config.jobsRoot), /decimal/);
  validateCreation({ ...draft, BaseContractAmount: '1.20' }, precision, config.jobsRoot);
  assert.throws(() => validateCreation({ ...draft, BaseContractAmount: '9007199254740993' }, metadata, config.jobsRoot), /rounding/);
  validateCreation({ ...draft, BaseContractAmount: '0000100.0000' }, metadata, config.jobsRoot);
});
test('metadata caches reads and uses live choices, defaults, lengths, precision and required constraints', async () => {
  const f = fixture(); const m = await f.service.creationMetadata(); await f.service.creationMetadata();
  assert.equal(f.calls.filter(call => call.url.pathname.endsWith('/fields')).length, 1);
  assert.equal(m.fields.Job_x0020_Number.maxLength, 7); assert.equal(m.fields.State.defaultValue, 'IL'); assert.equal(m.fields.BaseContractAmount.decimals, 2);
  assert.deepEqual(m.fields.Quartz.choices, ['No', 'Quartz']);
  const legacy = fixture({ config: { estimatesListId: undefined } }); assert.equal((await legacy.service.creationMetadata()).estimateAvailable, false);
  const readonly = fixture({ fields: { Quartz: { ReadOnlyField: true } } }); await assert.rejects(readonly.service.creationMetadata(), /read-only/);
  const typeReadonly = fixture({ fieldLinks: [{ Name: 'Job_x0020_Name', ReadOnly: true }] }); await assert.rejects(typeReadonly.service.creationMetadata(), /read-only/);
  const typeRequired = fixture({ fieldLinks: [{ Name: 'Zip', Required: true }] }); assert.equal((await typeRequired.service.creationMetadata()).fields.Zip.required, true);
});
test('manual creation uses native adapter and verifies Document Set identity and metadata', async () => {
  const f = fixture(); const result = await f.service.createJob(draft);
  assert.equal(result.state, 'complete'); assert.deepEqual(result.progress.completed, ['documentSet', 'metadata']);
  assert.deepEqual(f.counts, { creates: 1, uploads: 0, jobWrites: 1, awards: 0 });
  const writes = f.calls.filter(call => call.method === 'POST');
  assert.deepEqual(JSON.parse(writes[0].body), creationValues(draft)); assert.ok(!('Drafter' in JSON.parse(writes[0].body)));
  assert.ok(f.calls.every(call => !/delete|recycle|\/folders$/i.test(call.url.pathname)));
  const wrong = fixture({ wrongType: true }); assert.equal((await wrong.service.createJob(draft)).state, 'unknown'); assert.equal(wrong.counts.jobWrites, 0);
});

test('destination checks explicit folder existence, including HTTP 200 Exists false and 404', async () => {
  for (const options of [{}, { collisionEnvelope: true }, { collisionStatus: 404 }]) {
    const f = fixture(options); assert.equal((await f.service.createJob(draft)).state, 'complete');
    const check = f.calls.find(call => call.url.searchParams.get('$select') === 'Exists,ServerRelativeUrl');
    assert.ok(!check.url.pathname.endsWith('/ListItemAllFields'));
    assert.equal(check.url.searchParams.get('@p'), "'" + (config.jobsRoot + '/' + folderName(draft)).replaceAll("'", "''") + "'");
    assert.equal(f.counts.creates, 1);
  }
});
test('destination collision requires Exists true at the exact requested folder path', async () => {
  const path = config.jobsRoot + '/' + folderName(draft);
  for (const options of [{ collision: { Exists: true, ServerRelativeUrl: path } }, { collisionEnvelope: true, collision: { Exists: true, ServerRelativeUrl: path.toUpperCase() } }]) {
    const f = fixture(options); await assert.rejects(f.service.createJob(draft), /already exists/); assert.equal(f.counts.creates, 0);
    assert.equal(f.calls.some(call => call.method === 'POST'), false);
  }
});
test('ambiguous destination responses and denied access fail closed without a false collision', async () => {
  const path = config.jobsRoot + '/' + folderName(draft);
  for (const options of [{ collision: {} }, { collision: { d: null } }, { collision: { Exists: 'false' } }, { collision: { Exists: true } }, { collision: { Exists: true, ServerRelativeUrl: config.jobsRoot } }, { collision: { Exists: false, ServerRelativeUrl: path + '/other' } }, { collisionStatus: 204 }, { collisionStatus: 403 }, { collisionStatus: 500 }]) {
    const f = fixture(options); await assert.rejects(f.service.createJob(draft), /could not be verified/); assert.equal(f.counts.creates, 0);
    assert.equal(f.calls.some(call => call.method === 'POST'), false);
  }
});
test('estimate creation verifies shortcut before a Status-only ETag-protected Awarded write', async () => {
  const f = fixture(); const result = await f.service.createJob({ ...draft, ...estimateAddress(f.estimate), Street_x0020_Address: 'Corrected for job' }, f.estimate);
  assert.equal(result.state, 'complete'); assert.deepEqual(result.progress.completed, ['documentSet', 'metadata', 'shortcut', 'awarded']);
  assert.deepEqual(f.counts, { creates: 1, uploads: 1, jobWrites: 1, awards: 1 });
  const writes = f.calls.filter(call => call.method === 'POST');
  assert.match(writes[1].body, /\[InternetShortcut\]/); assert.ok(writes[1].body.includes(documentUrl(estimates[0].FileRef, config.siteUrl)));
  assert.deepEqual(JSON.parse(writes[2].body), { Status: 'Awarded' }); assert.equal(f.estimate.Street, '100 Main Street');
});
test('search uses top-level prefix and 20-result paging; rejects unrelated continuations and Awarded sets', async () => {
  const base = `${config.siteUrl}/_api/web/lists(guid'${config.estimatesListId}')/items`;
  const next = base + '?$skiptoken=Paged%3DTRUE%26p_ID%3D1'; const f = fixture({ next });
  const page = await f.service.estimates('EST-00'); assert.equal(page.next, next);
  const first = f.calls[0].url; assert.equal(first.searchParams.get('$top'), '20'); assert.match(first.searchParams.get('$filter'), /startswith\(ProjectNumber,'EST-00'\)/); assert.match(first.searchParams.get('$filter'), /Status ne 'Awarded'/); assert.ok(first.searchParams.get('$filter').includes(config.estimatesRoot));
  await f.service.estimates('00', page.next); assert.equal(f.calls[1].url.href, next);
  await assert.rejects(f.service.estimates('00', base.replace(config.estimatesListId, config.jobsListId)), /continuation/);
  const awarded = fixture({ estimate: { Status: 'Awarded' } }); await assert.rejects(awarded.service.estimates('00'), /already Awarded/);
});
test('preflight denies duplicates, stale estimates, Awarded estimates, permissions, device and constraints without creating', async () => {
  for (const options of [{ duplicate: true }, { blocked: true }, { libraryPermissions: { High: '0', Low: '1' } }, { fields: { Quartz: { ReadOnlyField: true } } }]) {
    const f = fixture(options); await assert.rejects(f.service.createJob(draft)); assert.equal(f.counts.creates, 0);
  }
  const f = fixture(); await assert.rejects(f.service.createJob(draft, { ...f.estimate, 'odata.etag': '"old"' }), /changed/); assert.equal(f.counts.creates, 0);
  const denied = fixture({ estimate: { EffectiveBasePermissions: { High: '0', Low: '1' } } }); await assert.rejects(denied.service.createJob(draft, denied.estimate), /permission/);
  const readonly = fixture({ estimateFieldLinks: [{ Name: 'Status', ReadOnly: true }] }); await assert.rejects(readonly.service.createJob(draft, readonly.estimate), /cannot be set/); assert.equal(readonly.counts.creates, 0);
});
test('uncertain native creation is never recoverable by replaying creation', async () => {
  const f = fixture({ createInterrupted: true }); const result = await f.service.createJob(draft);
  assert.equal(result.state, 'unknown'); assert.equal(f.counts.creates, 1);
  await assert.rejects(f.service.recoverJobCreation(result.progress), /cannot be repeated safely/); assert.equal(f.counts.creates, 1);
});

test('native receipt formatting never prevents independent Document Set and metadata verification', async () => {
  const folder = config.jobsRoot + '/' + folderName(draft);
  for (const receipt of [documentUrl(folder, config.siteUrl), documentUrl(folder, config.siteUrl).toUpperCase(), 'Active Projects/' + folderName(draft), config.siteUrl + '/_layouts/15/DocSetHome.aspx?id=' + encodeURIComponent(folder), '', 'https://untrusted.invalid/ignored']) {
    const f = fixture({ receipt }); const result = await f.service.createJob(draft);
    assert.equal(result.state, 'complete'); assert.equal(result.progress.creationAcknowledged, true);
    assert.equal(f.counts.creates, 1); assert.equal(f.counts.jobWrites, 1);
    assert.ok(f.calls.every(call => call.url.origin === new URL(config.siteUrl).origin));
  }
});
test('read-only confirmation finds an acknowledged Document Set and explicit recovery completes metadata once', async () => {
  const f = fixture({ firstReadUnavailable: true }); const unknown = await f.service.createJob(draft);
  assert.equal(unknown.state, 'unknown'); assert.equal(unknown.progress.creationAcknowledged, true); assert.equal(f.counts.jobWrites, 0);
  const before = f.calls.length; const found = await f.service.confirmJobCreation(unknown.progress);
  assert.equal(found.state, 'partial'); assert.equal(found.progress.job.Id, 70); assert.equal(found.progress.baselineEtag, '"1"');
  assert.deepEqual(found.progress.completed, ['documentSet']); assert.ok(f.calls.slice(before).every(call => call.method === 'GET'));
  assert.equal(f.counts.jobWrites, 0);
  const complete = await f.service.recoverJobCreation(found.progress);
  assert.equal(complete.state, 'complete'); assert.equal(f.counts.creates, 1); assert.equal(f.counts.jobWrites, 1);
});
test('confirmation refuses automatic adoption after interrupted native creation or changed initial metadata', async () => {
  const interrupted = fixture({ createInterrupted: true }); const unknown = await interrupted.service.createJob(draft);
  const found = await interrupted.service.confirmJobCreation(unknown.progress);
  assert.equal(found.state, 'unknown'); assert.equal(found.progress.job.Id, 70); assert.match(found.message, /not acknowledged/);
  await assert.rejects(interrupted.service.recoverJobCreation(found.progress), /cannot be repeated safely/); assert.equal(interrupted.counts.jobWrites, 0);
  const changed = fixture({ firstReadUnavailable: true }); const other = await changed.service.createJob(draft);
  changed.job.Job_x0020_Name = 'Someone else edited this'; changed.job['odata.etag'] = '"2"';
  const review = await changed.service.confirmJobCreation(other.progress); assert.equal(review.state, 'unknown'); assert.match(review.message, /differs from the original defaults/); assert.equal(changed.counts.jobWrites, 0);
});
test('confirmation validates exact folder identity and retains original ETags for recovery', async () => {
  const f = fixture({ firstReadUnavailable: true }); const unknown = await f.service.createJob(draft);
  const invalid = await f.service.confirmJobCreation({ ...unknown.progress, folder: config.jobsRoot + '/Other' }); assert.equal(invalid.state, 'unknown');
  const confirmed = await f.service.confirmJobCreation(unknown.progress);
  f.job['odata.etag'] = '"concurrent"';
  const rechecked = await f.service.confirmJobCreation(confirmed.progress); assert.equal(rechecked.progress.baselineEtag, '"1"');
  const result = await f.service.recoverJobCreation(rechecked.progress); assert.equal(result.state, 'partial'); assert.match(result.message, /changed/); assert.equal(f.counts.jobWrites, 0);
});
test('partial metadata recovery reads current state and avoids repeating a completed write', async () => {
  const f = fixture({ failMetadataAfter: true }); const result = await f.service.createJob(draft);
  assert.equal(result.state, 'partial'); assert.equal(result.progress.job.Id, 70);
  const recovered = await f.service.recoverJobCreation(result.progress); assert.equal(recovered.state, 'complete'); assert.equal(f.counts.jobWrites, 1); assert.equal(f.counts.creates, 1);
});
test('known unapplied metadata step can resume conditionally; concurrent changes are not overwritten', async () => {
  const f = fixture({ failMetadataBefore: true }); const result = await f.service.createJob(draft); assert.equal(result.state, 'partial');
  f.job['odata.etag'] = '"other"';
  const blocked = await f.service.recoverJobCreation(result.progress); assert.equal(blocked.state, 'partial'); assert.match(blocked.message, /changed/); assert.equal(f.counts.jobWrites, 1);
  const safe = fixture({ failMetadataBefore: true }); const partial = await safe.service.createJob(draft);
  assert.equal((await safe.service.recoverJobCreation(partial.progress)).state, 'complete'); assert.equal(safe.counts.creates, 1); assert.equal(safe.counts.jobWrites, 2);
});
test('interrupted shortcut and Awarded steps recover without recreating or overwriting', async () => {
  for (const options of [{ failShortcutAfter: true }, { failAwardAfter: true }, { failAwardBefore: true }]) {
    const f = fixture(options); const result = await f.service.createJob(draft, f.estimate); assert.equal(result.state, 'partial');
    const recovered = await f.service.recoverJobCreation(result.progress); assert.equal(recovered.state, 'complete');
    assert.equal(f.counts.creates, 1); assert.equal(f.counts.uploads, 1); assert.equal(f.counts.awards, options.failAwardBefore ? 2 : 1);
  }
  const concurrent = fixture({ awardDuringSetup: true });
  const review = await concurrent.service.createJob(draft, concurrent.estimate);
  assert.equal(review.state, 'partial'); assert.match(review.message, /another action/); assert.equal(concurrent.counts.awards, 0);
});
test('untrusted existing shortcuts are never overwritten or awarded', async () => {
  const f = fixture(); f.setShortcut('[InternetShortcut]\r\nURL=https://evil.example/estimate\r\n');
  const result = await f.service.createJob(draft, f.estimate);
  assert.equal(result.state, 'partial'); assert.equal(f.counts.uploads, 0); assert.equal(f.counts.awards, 0);
  for (const target of [config.siteUrl + '/Lists/Notes', config.siteUrl + '/Estimates/../Active%20Projects/test', config.siteUrl + '/Estimates/test?x=1', 'not a URI', config.siteUrl + '/Estimates/a/b']) {
    const bad = fixture({ shortcutTarget: '[InternetShortcut]\nURL=' + target }); const result = await bad.service.createJob(draft, bad.estimate);
    assert.equal(result.state, 'partial'); assert.equal(bad.counts.awards, 0);
  }
});

test('native adapter loads the configured library content type and submits exactly one native creation', async () => {
  const { NativeDocumentSetAdapter } = require('../src/webparts/operations/data/DocumentSetAdapter.ts');
  const previous = global.window; const calls = []; const typeId = {};
  global.window = { SP: {
    ClientContext: class {
      constructor(site) { calls.push(['site', site]); }
      get_web() { return { getList: root => { calls.push(['list', root]); return { get_contentTypes: () => ({ getById: id => { calls.push(['type', id]); return { get_id: () => typeId }; } }) }; }, getFolderByServerRelativeUrl: root => { calls.push(['folder', root]); return { root }; } }; }
      load() { calls.push(['load']); }
      executeQueryAsync(success) { calls.push(['query']); success(); }
      dispose() { calls.push(['dispose']); }
    },
    DocumentSet: { DocumentSet: { create: (_context, _folder, name, id) => { calls.push(['native', name]); assert.equal(id, typeId); return { get_value: () => config.jobsRoot + '/' + name }; } } }
  } };
  try {
    const adapter = new NativeDocumentSetAdapter(config.siteUrl); await adapter.prepare(); await adapter.prepare();
    const value = await adapter.create(config.siteUrl, config.jobsRoot, '001 - Job', config.jobContentTypeId, () => calls.push(['guard']));
    assert.equal(value, config.jobsRoot + '/001 - Job'); assert.deepEqual(calls.map(value => value[0]), ['site', 'list', 'type', 'load', 'query', 'folder', 'native', 'guard', 'query', 'dispose']);
    assert.ok(calls.some(value => value[0] === 'type' && value[1] === config.jobContentTypeId));
    await assert.rejects(adapter.create('https://other.example', config.jobsRoot, 'Job', config.jobContentTypeId, () => {}));
  } finally { global.window = previous; }
});
