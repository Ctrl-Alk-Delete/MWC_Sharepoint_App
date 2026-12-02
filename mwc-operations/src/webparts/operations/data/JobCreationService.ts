import type { HttpResponse, Job, OperationsConfig, Page, Permissions, Transport } from './models';
import { creationFields, type CreationConstraint, type CreationMetadata, type CreateJobDraft, type CreateJobResult, type CreationProgress, type DocumentSetAdapter, type Estimate } from './creationModels';
import { assertEditingAllowed, assertJob, can, documentUrl, etag, itemsResource, jobFilter, quote, safeUrl } from './rules';
import { coreCreationFields, creationValues, estimateSuffix, folderName, validateCreation } from './creationRules';
import { NativeDocumentSetAdapter } from './DocumentSetAdapter';

type Json = Record<string, unknown>;
interface RawField { InternalName: string; Title: string; Required: boolean; ReadOnlyField: boolean; DefaultValue?: string; SchemaXml: string; TypeAsString: string; }
const guid = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
const jobSelect = `Id,FileRef,FileDirRef,ContentTypeId,FSObjType,EffectiveBasePermissions,Status,${creationFields.join(',')}`;
const estimateSelect = 'Id,ProjectNumber,FileRef,FileDirRef,FileLeafRef,ContentTypeId,FSObjType,EffectiveBasePermissions,Status,Street,Suite_x0028_s_x0029_,City,State,ZipCode';
const decodeXml = (value: string): string => value.replace(/&(#x[0-9a-f]+|#\d+|amp|quot|apos|lt|gt);/gi, (_match, entity: string) => entity[0] === '#' ? String.fromCodePoint(entity[1].toLowerCase() === 'x' ? parseInt(entity.slice(2), 16) : Number(entity.slice(1))) : ({ amp: '&', quot: '"', apos: "'", lt: '<', gt: '>' }[entity.toLowerCase()] || ''));
const attr = (xml: string, name: string): string | undefined => { const found = Array.from(xml.matchAll(/\b([A-Za-z]+)="([^"]*)"/g)).find(match => match[1] === name); return found ? decodeXml(found[2]) : undefined; };
const values = (data: Json): Json[] => (Array.isArray(data.value) ? data.value : data.results || []) as Json[];

export class JobCreationService {
  private metadataPromise?: Promise<CreationMetadata>;
  private readonly adapter: DocumentSetAdapter;
  public constructor(private readonly config: OperationsConfig, private readonly transport: Transport, private readonly editingBlocked: () => boolean, adapter?: DocumentSetAdapter) {
    this.adapter = adapter || new NativeDocumentSetAdapter(config.siteUrl);
  }
  private list(id: string): string { return `${this.config.siteUrl}/_api/web/lists(guid'${id}')`; }
  private query(url: string, parameters: Record<string, string>): string { const target = new URL(url); Object.entries(parameters).forEach(([key, value]) => target.searchParams.set(key, value)); return target.href; }
  private async response(url: string, method: 'GET' | 'POST' = 'GET', headers: Record<string, string> = {}, body?: string): Promise<HttpResponse> {
    const target = new URL(url), api = new URL(`${this.config.siteUrl}/_api/`);
    if (target.origin !== api.origin || target.username || target.password || !target.pathname.toLowerCase().startsWith(api.pathname.toLowerCase())) throw new Error('Invalid creation service URL.');
    return this.transport.request(target.href, method, { Accept: 'application/json;odata=minimalmetadata', 'OData-Version': '', ...headers }, body);
  }
  private async request(url: string, method: 'GET' | 'POST' = 'GET', headers: Record<string, string> = {}, body?: string): Promise<Json> {
    const response = await this.response(url, method, headers, body);
    if (!response.ok) throw Object.assign(new Error(response.status === 412 ? 'Someone changed this record. Inspect it before continuing.' : response.status === 403 || response.status === 401 ? 'Permission denied or sign-in expired.' : `SharePoint request failed (${response.status}). Inspect the current state before retrying.`), { status: response.status });
    if (response.status === 204) return {};
    const result = await response.json() as Json; return (result.d || result) as Json;
  }
  private folderItem(path: string): string { return this.query(`${this.config.siteUrl}/_api/web/GetFolderByServerRelativePath(decodedurl=@p)/ListItemAllFields`, { '@p': quote(path), '$select': jobSelect }); }
  private async checkDestination(path: string): Promise<void> {
    // A successful navigation to ListItemAllFields is not evidence of existence.
    // Read the folder itself and require an explicit existence value instead.
    const url = this.query(`${this.config.siteUrl}/_api/web/GetFolderByServerRelativePath(decodedurl=@p)`, { '@p': quote(path), '$select': 'Exists,ServerRelativeUrl' });
    const response = await this.response(url);
    if (response.status === 404) return;
    const unavailable = 'The destination folder could not be verified. No job was created. Check your access and retry.';
    if (!response.ok) throw new Error(unavailable);
    let folder: Json;
    try {
      const data = await response.json() as Json;
      folder = (data?.d || data) as Json;
    } catch { throw new Error(unavailable); }
    if (!folder || typeof folder.Exists !== 'boolean') throw new Error(unavailable);
    const returnedPath = folder.ServerRelativeUrl;
    if (returnedPath !== undefined && (typeof returnedPath !== 'string' || returnedPath.toLowerCase() !== path.toLowerCase())) throw new Error(unavailable);
    if (!folder.Exists) return;
    if (typeof returnedPath !== 'string') throw new Error(unavailable);
    throw new Error('The generated folder name already exists. Inspect it before creating a job.');
  }
  public estimateConfigured(): boolean {
    const { estimatesListId, estimatesRoot, estimateContentTypeId, siteUrl } = this.config;
    return !!estimatesListId && guid.test(estimatesListId) && estimatesListId.toLowerCase() !== this.config.jobsListId.toLowerCase() && !!estimateContentTypeId && /^0x0120D520[0-9a-f]+$/i.test(estimateContentTypeId) && !!estimatesRoot && estimatesRoot.startsWith(`${new URL(siteUrl).pathname.replace(/\/$/, '')}/`) && !estimatesRoot.endsWith('/') && estimatesRoot !== this.config.jobsRoot;
  }
  public creationMetadata(refresh = false): Promise<CreationMetadata> {
    if (refresh) this.metadataPromise = undefined;
    if (!this.metadataPromise) this.metadataPromise = Promise.all([
      this.request(this.query(this.list(this.config.jobsListId), { '$select': 'EffectiveBasePermissions' })),
      this.metadataRows(`${this.list(this.config.jobsListId)}/fields`, 'InternalName,Title,Required,ReadOnlyField,DefaultValue,SchemaXml,TypeAsString'),
      this.metadataRows(`${this.list(this.config.jobsListId)}/contenttypes('${this.config.jobContentTypeId}')/fieldlinks`, 'Name,Required,ReadOnly')
    ]).then(([library, result, links]) => {
      const raw = values(result) as unknown as RawField[];
      const required = new Set(values(links).filter(field => field.Required).map(field => String(field.Name)));
      const readOnly = new Set(values(links).filter(field => field.ReadOnly).map(field => String(field.Name)));
      const fields = {} as CreationMetadata['fields'];
      for (const name of creationFields) {
        const field = raw.find(entry => entry.InternalName === name);
        if (!field) throw new Error(`Creation field ${name} is missing. Use SharePoint to review library configuration.`);
        const expectedType = name === 'BaseContractAmount' ? 'Currency' : ['Quartz', 'Tax', 'In_x002d_Wall'].includes(name) ? 'Choice' : 'Text';
        if (field.TypeAsString !== expectedType) throw new Error(`${field.Title} has an unsupported field type.`);
        const choices = expectedType === 'Choice' ? Array.from(field.SchemaXml.matchAll(/<CHOICE>([\s\S]*?)<\/CHOICE>/g)).map(match => decodeXml(match[1])) : undefined;
        const decimals = attr(field.SchemaXml, 'Decimals');
        const constraint: CreationConstraint = { label: field.Title, required: field.Required || required.has(name) || coreCreationFields.includes(name), readOnly: field.ReadOnlyField || readOnly.has(name), choices, defaultValue: field.DefaultValue || '' };
        if (attr(field.SchemaXml, 'MaxLength')) constraint.maxLength = Number(attr(field.SchemaXml, 'MaxLength'));
        if (decimals && /^\d+$/.test(decimals)) constraint.decimals = Number(decimals);
        for (const [attribute, key] of [['Min', 'minimum'], ['Max', 'maximum']] as const) if (attr(field.SchemaXml, attribute) !== undefined) constraint[key] = Number(attr(field.SchemaXml, attribute));
        fields[name] = constraint;
        if (constraint.readOnly) throw new Error(`${field.Title} is read-only. Custom job creation is unavailable.`);
      }
      const status = raw.find(field => field.InternalName === 'Status');
      if (!status || status.ReadOnlyField || readOnly.has('Status') || !status.SchemaXml.includes('<CHOICE>1 Drafting</CHOICE>')) throw new Error('Job Status must allow 1 Drafting.');
      const unsupported = raw.find(field => (field.Required || required.has(field.InternalName)) && ![...creationFields, 'Status', 'FileLeafRef', 'ContentTypeId'].includes(field.InternalName) && !field.DefaultValue && !field.ReadOnlyField && !readOnly.has(field.InternalName));
      if (unsupported) throw new Error(`${unsupported.Title} is required but is outside this creation form. Use native SharePoint creation.`);
      return { permissions: library.EffectiveBasePermissions as Permissions, fields, initialStatus: status.DefaultValue || '', estimateAvailable: this.estimateConfigured(), estimateExplanation: this.estimateConfigured() ? undefined : 'Configure the Estimates library GUID, root and Document Set content type to use an estimate.' };
    }).catch(error => { this.metadataPromise = undefined; throw error; });
    return this.metadataPromise;
  }
  private async metadataRows(resource: string, select: string): Promise<Json> {
    const rows: Json[] = []; const visited = new Set<string>();
    let url: string | undefined = this.query(resource, { '$select': select, '$top': '500' });
    while (url) {
      const target: URL = new URL(url);
      if (target.origin !== new URL(resource).origin || decodeURIComponent(target.pathname).toLowerCase() !== decodeURIComponent(new URL(resource).pathname).toLowerCase() || visited.has(target.href)) throw new Error('Invalid metadata continuation.');
      visited.add(target.href);
      const data = await this.request(target.href); rows.push(...values(data));
      const next = (data['odata.nextLink'] || data['@odata.nextLink'] || data.__next) as string | undefined;
      url = next ? new URL(next, target.href).href : undefined;
    }
    return { value: rows };
  }
  private assertEstimate(item: Estimate, allowAwarded: boolean): void {
    if (!this.estimateConfigured() || !Number.isSafeInteger(item.Id) || item.Id <= 0 || item.FSObjType !== 1 || item.FileDirRef !== this.config.estimatesRoot || !item.FileRef.startsWith(`${this.config.estimatesRoot}/`) || !item.ContentTypeId?.toLowerCase().startsWith(this.config.estimateContentTypeId!.toLowerCase())) throw new Error('This is not a top-level Estimate Document Set.');
    if (!allowAwarded && item.Status === 'Awarded') throw new Error('This estimate is already Awarded. Select another estimate.');
    const name = item.FileRef.slice(this.config.estimatesRoot!.length + 1);
    if (!name || name.includes('/') || name === '.' || name === '..' || item.FileLeafRef !== name) throw new Error('The estimate folder identity is inconsistent.');
  }
  public async estimates(input: string, next?: string): Promise<Page<Estimate>> {
    if (!this.estimateConfigured()) throw new Error('Estimate creation is not configured.');
    const suffix = estimateSuffix(input); if (!suffix) return { items: [] };
    if (suffix.length > 251) throw new Error('Estimate Number search is too long.');
    const base = `${this.list(this.config.estimatesListId!)}/items`;
    const url = next || this.query(base, { '$select': estimateSelect, '$filter': `startswith(ProjectNumber,${quote(`EST-${suffix}`)}) and FileDirRef eq ${quote(this.config.estimatesRoot!)} and startswith(ContentTypeId,${quote(this.config.estimateContentTypeId!)}) and FSObjType eq 1 and (Status ne 'Awarded' or Status eq null)`, '$orderby': 'ProjectNumber asc,Id asc', '$top': '20' });
    if (itemsResource(url, this.config.siteUrl) !== itemsResource(base, this.config.siteUrl)) throw new Error('Invalid estimate continuation resource.');
    const result = await this.request(url); const items = values(result) as unknown as Estimate[];
    items.forEach(item => this.assertEstimate(item, false));
    const continuation = (result['odata.nextLink'] || result['@odata.nextLink'] || result.__next) as string | undefined;
    return { items, next: continuation ? new URL(continuation, url).href : undefined };
  }
  public async estimate(id: number, allowAwarded = false): Promise<Estimate> {
    if (!this.estimateConfigured() || !Number.isSafeInteger(id) || id <= 0) throw new Error('Select a valid estimate.');
    const item = await this.request(this.query(`${this.list(this.config.estimatesListId!)}/items(${id})`, { '$select': estimateSelect })) as unknown as Estimate;
    this.assertEstimate(item, allowAwarded); if (item.Id !== id) throw new Error('Estimate identity changed.'); return item;
  }
  private async estimateReady(original: Estimate): Promise<void> {
    const fresh = await this.estimate(original.Id);
    if (fresh.FileRef !== original.FileRef || etag(fresh) !== etag(original)) throw new Error('The estimate changed. Discard this draft and select it again to review its current details.');
    if (!can(fresh.EffectiveBasePermissions, 4)) throw new Error('You need edit permission on this estimate to mark it Awarded.');
    const [field, links] = await Promise.all([
      this.request(`${this.list(this.config.estimatesListId!)}/fields/getbyinternalnameortitle('Status')?$select=Choices,ReadOnlyField`),
      this.metadataRows(`${this.list(this.config.estimatesListId!)}/contenttypes('${this.config.estimateContentTypeId}')/fieldlinks`, 'Name,ReadOnly')
    ]);
    const choices = Array.isArray(field.Choices) ? field.Choices : (field.Choices as { results?: string[] })?.results;
    if (field.ReadOnlyField || values(links).some(link => link.Name === 'Status' && link.ReadOnly) || !choices?.includes('Awarded')) throw new Error('Estimate Status cannot be set to Awarded.');
  }
  private async duplicates(draft: CreateJobDraft, except?: number): Promise<void> {
    const result = await this.request(this.query(`${this.list(this.config.jobsListId)}/items`, { '$select': 'Id', '$filter': `${jobFilter(this.config, '', true)} and Job_x0020_Number eq ${quote(draft.Job_x0020_Number)}`, '$top': '2' }));
    if (values(result).some(item => item.Id !== except) || result['odata.nextLink'] || result['@odata.nextLink'] || result.__next) throw new Error('This Job Number already exists or is ambiguous. Inspect existing jobs before continuing.');
  }
  public async createJob(draft: CreateJobDraft, estimate?: Estimate): Promise<CreateJobResult> {
    assertEditingAllowed(this.editingBlocked);
    const metadata = await this.creationMetadata(true); validateCreation(draft, metadata, this.config.jobsRoot);
    if (!can(metadata.permissions, 2) || !can(metadata.permissions, 4)) throw new Error('You need Add and Edit permissions in Active Projects.');
    await this.duplicates(draft); if (estimate) await this.estimateReady(estimate);
    const progress: CreationProgress = { draft: { ...draft }, folder: `${this.config.jobsRoot}/${folderName(draft)}`, estimate: estimate ? { ...estimate } : undefined, completed: [] };
    progress.initialValues = { ...Object.fromEntries(creationFields.map(name => [name, metadata.fields[name].defaultValue ? name === 'BaseContractAmount' ? Number(metadata.fields[name].defaultValue) : metadata.fields[name].defaultValue : undefined])), Status: metadata.initialStatus || undefined };
    await this.checkDestination(progress.folder);
    await this.adapter.prepare(); assertEditingAllowed(this.editingBlocked);
    try {
      // The native return string can be a welcome-page URL or use other URL
      // representations. Verify the requested folder through REST, not that string.
      await this.adapter.create(this.config.siteUrl, this.config.jobsRoot, folderName(draft), this.config.jobContentTypeId, () => assertEditingAllowed(this.editingBlocked));
      progress.creationAcknowledged = true;
      const job = await this.request(this.folderItem(progress.folder)) as unknown as Job;
      this.assertCreated(job, progress); progress.job = job; progress.baselineEtag = etag(job); progress.completed.push('documentSet');
    } catch (error) { return { state: 'unknown', progress, message: `Creation outcome is unknown. Inspect the destination before trying again. ${error instanceof Error ? error.message : ''}` }; }
    return this.finish(progress);
  }
  private assertCreated(job: Job, progress: CreationProgress): void {
    assertJob(job, this.config);
    if (!Number.isSafeInteger(job.Id) || job.Id <= 0 || job.FSObjType !== 1 || job.FileRef !== progress.folder || (progress.job && job.Id !== progress.job.Id)) throw new Error('The created Document Set could not be verified.');
  }
  private async readCreated(progress: CreationProgress): Promise<Job> {
    const job = await this.request(this.query(`${this.list(this.config.jobsListId)}/items(${progress.job!.Id})`, { '$select': jobSelect })) as unknown as Job;
    this.assertCreated(job, progress); return job;
  }
  private matches(job: Job, draft: CreateJobDraft): boolean {
    return Object.entries(creationValues(draft)).every(([key, value]) => value === null ? !((job as unknown as Json)[key]) : (job as unknown as Json)[key] === value);
  }
  public async confirmJobCreation(input: CreationProgress): Promise<CreateJobResult> {
    const progress = { ...input, draft: { ...input.draft }, completed: [...input.completed] };
    try {
      if (progress.folder !== `${this.config.jobsRoot}/${folderName(progress.draft)}`) throw new Error('The requested job location is invalid.');
      const job = await this.request(this.folderItem(progress.folder)) as unknown as Job;
      this.assertCreated(job, progress);
      progress.job = job;
      if (!progress.completed.includes('documentSet')) progress.completed.push('documentSet');
      if (!progress.creationAcknowledged) throw new Error(`Document Set item ${job.Id} was found, but the interrupted creation was not acknowledged. Inspect its properties in SharePoint; setup will not adopt or overwrite it automatically.`);
      if (!progress.baselineEtag && !this.matches(job, progress.draft)) {
        const current = job as unknown as Json;
        if (!progress.initialValues || !Object.keys(progress.initialValues).every(key => {
          const expected = progress.initialValues![key];
          return expected === undefined ? current[key] === undefined || current[key] === null || current[key] === '' : current[key] === expected;
        })) throw new Error(`Document Set item ${job.Id} was found, but its metadata differs from the original defaults. Inspect its properties; existing values will not be overwritten automatically.`);
      }
      progress.baselineEtag = progress.baselineEtag || etag(job);
      if (this.matches(job, progress.draft) && !progress.completed.includes('metadata')) progress.completed.push('metadata');
      return { state: 'partial', progress, message: `Document Set item ${job.Id} is confirmed at the requested location. No changes were made by this check. Use Check and resume setup to complete and verify any remaining steps.` };
    } catch (error) { return { state: 'unknown', progress, message: `Confirmation could not establish a safe setup continuation. ${error instanceof Error ? error.message : 'Inspect the job location in SharePoint.'} No changes were made by this check.` }; }
  }
  public async recoverJobCreation(progress: CreationProgress): Promise<CreateJobResult> {
    if (!progress.creationAcknowledged || !progress.job || !progress.baselineEtag || !progress.completed.includes('documentSet') || progress.folder !== `${this.config.jobsRoot}/${folderName(progress.draft)}`) throw new Error('The creation outcome must be inspected in SharePoint; it cannot be repeated safely.');
    return this.finish({ ...progress, draft: { ...progress.draft }, completed: [...progress.completed] });
  }
  private recordAwardAttempt(progress: CreationProgress, attempted: boolean): void { progress.awardAttempted = attempted; }
  private async finish(progress: CreationProgress): Promise<CreateJobResult> {
    try {
      assertEditingAllowed(this.editingBlocked);
      const metadata = await this.creationMetadata(true); validateCreation(progress.draft, metadata, this.config.jobsRoot);
      await this.duplicates(progress.draft, progress.job!.Id);
      let current = await this.readCreated(progress);
      if (!can(current.EffectiveBasePermissions, 4) || !can(current.EffectiveBasePermissions, 2)) throw new Error('You need Add and Edit permissions on the created Document Set.');
      if (!this.matches(current, progress.draft)) {
        if (progress.completed.includes('metadata') || etag(current) !== progress.baselineEtag) throw new Error('The created job changed. Inspect its metadata before continuing; no values were overwritten.');
        assertEditingAllowed(this.editingBlocked);
        await this.request(`${this.list(this.config.jobsListId)}/items(${current.Id})`, 'POST', { 'Content-Type': 'application/json;odata=nometadata', 'IF-MATCH': progress.baselineEtag!, 'X-HTTP-Method': 'MERGE' }, JSON.stringify(creationValues(progress.draft)));
        current = await this.readCreated(progress);
        if (!this.matches(current, progress.draft)) throw new Error('The job metadata does not match the submitted values. Inspect it before continuing.');
      }
      progress.job = current;
      if (!progress.completed.includes('metadata')) progress.completed.push('metadata');
      if (progress.estimate) {
        await this.shortcut(progress);
        if (!progress.completed.includes('shortcut')) progress.completed.push('shortcut');
        const fresh = await this.estimate(progress.estimate.Id, true);
        if (fresh.FileRef !== progress.estimate.FileRef) throw new Error('The estimate moved. Inspect the existing job and link.');
        if (fresh.Status === 'Awarded' && !progress.awardAttempted) throw new Error('The estimate was Awarded by another action. Review it and the existing job before proceeding.');
        if (fresh.Status !== 'Awarded') {
          if (etag(fresh) !== etag(progress.estimate)) throw new Error('The estimate changed. The job exists; review the estimate before marking it Awarded.');
          await this.estimateReady(progress.estimate); assertEditingAllowed(this.editingBlocked);
          this.recordAwardAttempt(progress, true);
          try {
            await this.request(`${this.list(this.config.estimatesListId!)}/items(${fresh.Id})`, 'POST', { 'Content-Type': 'application/json;odata=nometadata', 'IF-MATCH': etag(progress.estimate), 'X-HTTP-Method': 'MERGE' }, JSON.stringify({ Status: 'Awarded' }));
          } catch (error) {
            if ([400, 401, 403, 404, 409, 412, 429].includes((error as { status?: number })?.status || 0)) this.recordAwardAttempt(progress, false);
            throw error;
          }
        }
        const awarded = await this.estimate(fresh.Id, true);
        if (awarded.Status !== 'Awarded' || awarded.FileRef !== progress.estimate.FileRef) throw new Error('Awarded status could not be verified.');
        if (!progress.completed.includes('awarded')) progress.completed.push('awarded');
      }
      return { state: 'complete', progress, message: 'Job created and verified.' };
    } catch (error) { return { state: 'partial', progress, message: `The job exists, but setup is unfinished. ${error instanceof Error ? error.message : 'Inspect it before continuing.'}` }; }
  }
  private shortcutFile(folder: string): string { return this.query(`${this.config.siteUrl}/_api/web/GetFileByServerRelativePath(decodedurl=@p)`, { '@p': quote(`${folder}/Estimate.url`) }); }
  private async shortcut(progress: CreationProgress): Promise<void> {
    const path = `${progress.folder}/Estimate.url`;
    const existing = await this.response(this.shortcutFile(progress.folder));
    if (!existing.ok && existing.status !== 404) throw new Error('The estimate shortcut could not be checked.');
    if (!existing.ok) {
      assertEditingAllowed(this.editingBlocked);
      const url = this.query(`${this.config.siteUrl}/_api/web/GetFolderByServerRelativePath(decodedurl=@p)/Files/AddUsingPath(decodedurl='Estimate.url',overwrite=false)`, { '@p': quote(progress.folder) });
      await this.request(url, 'POST', { 'Content-Type': 'text/plain;charset=utf-8' }, `[InternetShortcut]\r\nURL=${documentUrl(progress.estimate!.FileRef, this.config.siteUrl)}\r\n`);
    }
    const result = await this.request(this.query(`${this.config.siteUrl}/_api/web/GetFileByServerRelativePath(decodedurl=@p)/ListItemAllFields`, { '@p': quote(path), '$select': 'Id' }));
    const resolved = await this.estimateShortcutUrl(progress.job!, Number(result.Id));
    if (resolved !== documentUrl(progress.estimate!.FileRef, this.config.siteUrl)) throw new Error('The existing estimate shortcut has a different target; it was not overwritten.');
  }
  public async estimateShortcutUrl(job: Job, fileId: number): Promise<string> {
    assertJob(job, this.config);
    if (!Number.isSafeInteger(fileId) || fileId <= 0) throw new Error('Invalid shortcut item.');
    const base = `${this.list(this.config.jobsListId)}/items(${fileId})`;
    const file = await this.request(this.query(base, { '$select': 'Id,FileRef,FileLeafRef,FSObjType,File/Length', '$expand': 'File' }));
    if (file.Id !== fileId || file.FSObjType !== 0 || file.FileRef !== `${job.FileRef}/Estimate.url` || file.FileLeafRef !== 'Estimate.url' || !Number.isFinite(Number((file.File as Json)?.Length)) || Number((file.File as Json).Length) > 4096) throw new Error('This is not a supported estimate shortcut.');
    const response = await this.response(`${base}/File/$value`);
    if (!response.ok || !response.text) throw new Error('The estimate shortcut could not be read.');
    const text = await response.text();
    const links = text.split(/\r?\n/).filter(line => /^URL=/i.test(line));
    if (text.length > 4096 || !/^\[InternetShortcut\]/i.test(text.trim()) || links.length !== 1) throw new Error('The estimate shortcut is malformed.');
    const target = new URL(safeUrl(links[0].slice(4), this.config.siteUrl));
    const targetPath = decodeURIComponent(target.pathname);
    if (target.search || target.hash || !this.estimateConfigured() || !targetPath.startsWith(`${this.config.estimatesRoot}/`) || targetPath.slice(this.config.estimatesRoot!.length + 1).includes('/')) throw new Error('The shortcut target is not a supported estimate.');
    const record = await this.request(this.query(`${this.config.siteUrl}/_api/web/GetFolderByServerRelativePath(decodedurl=@p)/ListItemAllFields`, { '@p': quote(decodeURIComponent(target.pathname)), '$select': estimateSelect })) as unknown as Estimate;
    this.assertEstimate(record, true);
    if (documentUrl(record.FileRef, this.config.siteUrl) !== target.href) throw new Error('The shortcut target did not match the verified estimate.');
    return target.href;
  }
}
