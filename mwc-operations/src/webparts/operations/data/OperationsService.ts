import type { DocumentItem, FileActions, Job, JobDraft, JobNote, Metadata, NoteDraft, OperationsConfig, OperationsData, Page, Permissions, Transport } from './models';
import { assertEditingAllowed, assertFolder, assertJob, can, documentUrl, etag, itemsResource, jobFilter, officeAppUrl, quote, safeUrl, renamedFileName } from './rules';
import { pdfLaunchUrl, type PdfLaunchContext } from './pdfLaunch';
import type { StatusField, ChoiceField, RecycleResult } from './models';
import { JobCreationService } from './JobCreationService';
import type { CreateJobDraft, CreationMetadata, CreationProgress, CreateJobResult, DocumentSetAdapter, Estimate } from './creationModels';

const jobFields = 'Id,Job_x0020_Number,Job_x0020_Name,Status,Drafter,Install_x0020_Date,Note,FileRef,FileDirRef,FileLeafRef,ContentTypeId,EffectiveBasePermissions,FieldValuesAsText/Install_x0020_Date,Quartz,Tax,In_x002d_Wall,Street_x0020_Address,City,State,Zip';
const noteFields = 'Id,JobNumber,Note,Resolution,Hide,EffectiveBasePermissions';
const documentFields = 'Id,FileLeafRef,FileRef,FSObjType,Modified,Document_x0020_Type,EffectiveBasePermissions';
type Json = Record<string, unknown>;

export class OperationsService implements OperationsData {
  private readonly config: OperationsConfig;
  private readonly transport: Transport;
  private readonly editingBlocked: () => boolean;
  private metadataPromise: Promise<Metadata> | undefined;
  private viewPromise: Promise<string> | undefined;
  private sitePromise: Promise<string> | undefined;
  private statusPromise: Promise<StatusField> | undefined;
  private drafterPromise: Promise<ChoiceField> | undefined;
  private readonly pdfLaunch?: PdfLaunchContext;
  private readonly creation: JobCreationService;
  public constructor(config: OperationsConfig, transport: Transport, editingBlocked: () => boolean, pdfLaunch?: PdfLaunchContext, adapter?: DocumentSetAdapter) {
    this.config = config; this.transport = transport; this.editingBlocked = editingBlocked;
    this.pdfLaunch = pdfLaunch;
    this.creation = new JobCreationService(config, transport, editingBlocked, adapter);
  }
  public creationMetadata(): Promise<CreationMetadata> { return this.creation.creationMetadata(); }
  public estimates(suffix: string, next?: string): Promise<Page<Estimate>> { return this.creation.estimates(suffix, next); }
  public estimate(id: number): Promise<Estimate> { return this.creation.estimate(id); }
  public createJob(draft: CreateJobDraft, estimate?: Estimate): Promise<CreateJobResult> { return this.creation.createJob(draft, estimate); }
  public confirmJobCreation(progress: CreationProgress): Promise<CreateJobResult> { return this.creation.confirmJobCreation(progress); }
  public recoverJobCreation(progress: CreationProgress): Promise<CreateJobResult> { return this.creation.recoverJobCreation(progress); }
  public estimateShortcutUrl(job: Job, fileId: number): Promise<string> { return this.creation.estimateShortcutUrl(job, fileId); }
  private list(id: string): string { return `${this.config.siteUrl}/_api/web/lists(guid'${id}')`; }
  private query(base: string, parameters: Record<string, string>): string {
    const url = new URL(base);
    Object.keys(parameters).forEach(key => url.searchParams.set(key, parameters[key]));
    return url.href;
  }
  private async request(url: string, method: 'GET' | 'POST' = 'GET', headers: Record<string, string> = {}, body?: string): Promise<Json> {
    const target = new URL(url);
    const api = new URL(`${this.config.siteUrl}/_api/`);
    if (target.origin !== api.origin || target.username || target.password || !target.pathname.toLowerCase().startsWith(api.pathname.toLowerCase())) throw new Error('Invalid data-service URL.');
    const response = await this.transport.request(target.href, method, {
      Accept: 'application/json;odata=minimalmetadata', 'OData-Version': '', ...headers
    }, body);
    if (!response.ok) {
      if (response.status === 412) throw new Error('Someone changed this record. Your draft is kept. Open a fresh copy to compare before saving again.');
      if (response.status === 401 || response.status === 403) throw new Error('You do not have permission for this action, or your sign-in expired.');
      if (response.status === 409) throw new Error('A file with that name already exists, or the file is locked. Choose another name or refresh the folder.');
      if (response.status === 404) throw new Error('The record or configured source could not be found.');
      if (response.status === 429 || response.status === 503) throw new Error('SharePoint is busy. Please wait and retry; your draft is kept.');
      throw new Error(`SharePoint request failed (${response.status}). Your draft is kept; check the current record before retrying a save.`);
    }
    if (response.status === 204) return {};
    const result = await response.json() as Json;
    return (result.d || result) as Json;
  }
  private async page<T>(url: string, resource: string): Promise<Page<T>> {
    const target = new URL(url);
    if (itemsResource(target.href, this.config.siteUrl) !== itemsResource(resource, this.config.siteUrl)) throw new Error('Invalid pagination resource.');
    const result = await this.request(url);
    const items = (result.value || result.results) as T[];
    if (!Array.isArray(items)) throw new Error('SharePoint returned an unexpected collection.');
    const next = (result['odata.nextLink'] || result['@odata.nextLink'] || result.__next) as string | undefined;
    return { items, next: next ? new URL(next, url).href : undefined };
  }
  public jobs(search: string, includeCompleted: boolean, next?: string): Promise<Page<Job>> {
    const base = `${this.list(this.config.jobsListId)}/items`;
    return this.page<Job>(next || this.query(base, {
      $select: jobFields, $expand: 'FieldValuesAsText', $filter: jobFilter(this.config, search, includeCompleted),
      $orderby: 'Status asc,Job_x0020_Number asc,Id asc', $top: '20'
    }), base);
  }
  public async job(id: number): Promise<Job> {
    if (!Number.isSafeInteger(id) || id <= 0) throw new Error('The jobId must be a positive item ID.');
    const job = await this.request(this.query(`${this.list(this.config.jobsListId)}/items(${id})`, { $select: jobFields, $expand: 'FieldValuesAsText' })) as unknown as Job;
    assertJob(job, this.config);
    job.installationDateLocal = job.Install_x0020_Date ? (await this.convertDate('UTCToLocalTime', job.Install_x0020_Date)).slice(0, 10) : '';
    return job;
  }
  private async convertDate(method: 'UTCToLocalTime' | 'LocalTimeToUTC', value: string): Promise<string> {
    const result = await this.request(this.query(`${this.config.siteUrl}/_api/web/RegionalSettings/TimeZone/${method}(@date)`, { '@date': quote(value) }));
    const converted = (result.value || result[method]) as string;
    if (typeof converted !== 'string' || !/^\d{4}-\d{2}-\d{2}T/.test(converted)) throw new Error('SharePoint could not convert the installation date using site regional settings.');
    return converted;
  }
  public documents(job: Job, folder: string, next?: string): Promise<Page<DocumentItem>> {
    const base = `${this.list(this.config.jobsListId)}/items`;
    assertJob(job, this.config); assertFolder(job.FileRef, folder);
    return this.page<DocumentItem>(next || this.query(base, {
      $select: documentFields, $filter: `FileDirRef eq ${quote(folder)}`,
      $orderby: 'FSObjType desc,FileLeafRef asc', $top: '50'
    }), base).then(page => {
      page.items.forEach(file => assertFolder(job.FileRef, file.FileRef));
      return page;
    });
  }
  public async fileActions(job: Job, file: DocumentItem): Promise<FileActions> {
    assertJob(job, this.config); assertFolder(job.FileRef, file.FileRef);
    if (!Number.isSafeInteger(file.Id) || file.Id <= 0 || file.FSObjType !== 0) throw new Error('Select a file to preview.');
    // Verify the item still belongs to this job; never resolve a supplied ID blindly.
    const current = await this.request(this.query(`${this.list(this.config.jobsListId)}/items(${file.Id})`, {
      $select: 'Id,FileRef,FileLeafRef,FSObjType,File/UniqueId', $expand: 'File'
    })) as unknown as DocumentItem & { File?: { UniqueId?: string } };
    assertFolder(job.FileRef, current.FileRef);
    if (current.FSObjType !== 0 || current.FileRef !== file.FileRef) throw new Error('The file moved or changed. Refresh the folder before opening it.');
    const raw = documentUrl(current.FileRef, this.config.siteUrl);
    let previewUrl: string | undefined;
    let previewMessage: string | undefined;
    try {
      // This POST resolves a read-only viewer; it does not edit the file and is allowed on mobile.
      const result: unknown = await this.request(`${this.list(this.config.jobsListId)}/items(${file.Id})/getWOPIFrameUrl(0)`, 'POST');
      const object = result as Json;
      const value = typeof result === 'string' ? result : object.value || object.GetWOPIFrameUrl || object.getWOPIFrameUrl;
      if (typeof value === 'string' && value) {
        const viewer = new URL(safeUrl(value, this.config.siteUrl));
        if (/\/_layouts\/15\/(?:wopiframe|doc|embed)\.aspx$/i.test(viewer.pathname)) previewUrl = viewer.href;
        else previewMessage = 'SharePoint returned a viewer address that this web part does not support.';
      } else previewMessage = 'SharePoint did not return a viewing URL for this file.';
    } catch (error) {
      previewMessage = `The SharePoint viewer lookup failed: ${error instanceof Error ? error.message : 'Unknown error.'}`;
    }
    const image = /\.(png|jpe?g|gif|webp|bmp)$/i.test(current.FileLeafRef);
    const browserViewerUrl = previewUrl;
    // PDFs may have no WOPI association. Use SharePoint's embed viewer with the
    // verified file's GUID, rather than embedding a download or library page.
    if (!previewUrl && /\.pdf$/i.test(current.FileLeafRef)) {
      const uniqueId = current.File?.UniqueId?.replace(/^\{|\}$/g, '');
      if (uniqueId && /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(uniqueId)) {
        const embed = new URL(`${this.config.siteUrl}/_layouts/15/embed.aspx`);
        embed.searchParams.set('UniqueId', uniqueId);
        previewUrl = embed.href;
        previewMessage = undefined;
      } else previewMessage = `${previewMessage || 'No viewer URL was resolved.'} A verified PDF file identifier was also unavailable.`;
    }
    if (!this.viewPromise) this.viewPromise = this.request(`${this.list(this.config.jobsListId)}?$select=DefaultViewUrl`).then(result => {
        if (typeof result.DefaultViewUrl !== 'string' || !result.DefaultViewUrl) throw new Error('The library viewing URL is unavailable.');
        return safeUrl(result.DefaultViewUrl, this.config.siteUrl);
      }).catch(error => { this.viewPromise = undefined; throw error; });
    const defaultView = await this.viewPromise;
    const parent = current.FileRef.slice(0, current.FileRef.lastIndexOf('/'));
    const editView = new URL(defaultView);
    // Use the native library command surface, not the read-only preview frame.
    editView.searchParams.delete('id'); editView.searchParams.delete('parent');
    editView.searchParams.set('RootFolder', parent);
    editView.searchParams.set('FilterField1', 'ID'); editView.searchParams.set('FilterValue1', String(current.Id));
    editView.searchParams.set('FilterType1', 'Counter');
    let browserUrl = browserViewerUrl;
    if (!browserUrl) {
      const libraryView = new URL(defaultView);
      libraryView.searchParams.set('id', current.FileRef); libraryView.searchParams.set('parent', parent);
      browserUrl = libraryView.href;
    }
    let pdfAppUrl: string | undefined, pdfAppMessage: string | undefined;
    if (this.pdfLaunch?.enabled && /\.pdf$/i.test(current.FileLeafRef)) {
      if (!this.pdfLaunch.eligible()) pdfAppMessage = 'PDF app launching is available on Windows above 1,024 pixels. Use Open in new tab.';
      else if (!this.pdfLaunch.email || !this.pdfLaunch.userId || !current.File?.UniqueId) pdfAppMessage = 'PDF app-launch identity or file information is unavailable. Use Open in new tab.';
      else try {
        if (!this.sitePromise) this.sitePromise = this.request(`${this.config.siteUrl}/_api/site?$select=Id`).then(result => String(result.Id || ''))
          .catch(error => { this.sitePromise = undefined; throw error; });
        pdfAppUrl = pdfLaunchUrl({ fileId: current.File.UniqueId, siteId: await this.sitePromise, listId: this.config.jobsListId,
          email: this.pdfLaunch.email, userId: this.pdfLaunch.userId, webUrl: this.config.siteUrl, fileName: current.FileLeafRef });
      } catch { pdfAppMessage = 'PDF app-launch information could not be resolved. Use Open in new tab.'; }
    }
    return { fileUrl: raw, browserUrl, sharePointUrl: editView.href, pdfAppUrl, pdfAppMessage,
      previewUrl: image ? undefined : previewUrl, imageUrl: image ? raw : undefined,
      appUrl: officeAppUrl(current.FileLeafRef, raw), previewMessage: image ? undefined : previewMessage };
  }
  public async sharingDialogUrl(job: Job, file: DocumentItem): Promise<string> {
    assertJob(job, this.config); assertFolder(job.FileRef, file.FileRef);
    if (!Number.isSafeInteger(file.Id) || file.Id <= 0 || file.FSObjType !== 0) throw new Error('Select a file, not a folder.');
    if (!Number.isSafeInteger(job.Id) || job.Id <= 0) throw new Error('The jobId must be a positive item ID.');
    // These independent reads need only identity and containment fields. Avoid
    // the full workspace job read and its installation-date conversion request.
    const [parentResult, fileResult] = await Promise.all([
      this.request(this.query(`${this.list(this.config.jobsListId)}/items(${job.Id})`, {
        $select: 'Id,FileRef,FileDirRef,ContentTypeId'
      })),
      this.request(this.query(`${this.list(this.config.jobsListId)}/items(${file.Id})`, {
        $select: 'Id,FileRef,FileLeafRef,FSObjType'
      }))
    ]);
    const parent = parentResult as unknown as Job;
    const fresh = fileResult as unknown as DocumentItem;
    assertJob(parent, this.config);
    if (parent.Id !== job.Id) throw new Error('The job changed. Reload the workspace.');
    if (parent.FileRef !== job.FileRef) throw new Error('The job folder moved. Reload the workspace.');
    assertFolder(parent.FileRef, fresh.FileRef);
    if (fresh.Id !== file.Id || fresh.FSObjType !== 0 || fresh.FileRef !== file.FileRef || fresh.FileLeafRef !== file.FileLeafRef) throw new Error('The file moved or changed. Refresh the folder before sharing.');
    if (!/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(this.config.jobsListId)) throw new Error('The library identifier is invalid.');
    // Candidate native route: tenant verification is required before rollout.
    const dialog = new URL(safeUrl(`${this.config.siteUrl}/_layouts/15/sharedialog.aspx`, this.config.siteUrl));
    dialog.searchParams.set('listId', `{${this.config.jobsListId}}`);
    dialog.searchParams.set('listItemId', String(fresh.Id)); dialog.searchParams.set('clientId', 'sharePoint');
    return dialog.href;
  }
  private async verifyFileMutation(job: Job, file: DocumentItem, permission: 4 | 8): Promise<string> {
    assertEditingAllowed(this.editingBlocked);
    assertJob(job, this.config); assertFolder(job.FileRef, file.FileRef);
    if (!Number.isSafeInteger(file.Id) || file.Id <= 0 || file.FSObjType !== 0) throw new Error('Select a file, not a folder.');
    if (!Number.isSafeInteger(job.Id) || job.Id <= 0) throw new Error('The jobId must be a positive item ID.');
    const url = `${this.list(this.config.jobsListId)}/items(${file.Id})`;
    const [parentResult, fileResult] = await Promise.all([
      this.request(this.query(`${this.list(this.config.jobsListId)}/items(${job.Id})`, { $select: 'Id,FileRef,FileDirRef,ContentTypeId' })),
      this.request(this.query(url, { $select: 'Id,FileRef,FileLeafRef,FSObjType,EffectiveBasePermissions' }))
    ]);
    const parent = parentResult as unknown as Job;
    const fresh = fileResult as unknown as DocumentItem;
    assertJob(parent, this.config);
    if (parent.Id !== job.Id || parent.FileRef !== job.FileRef) throw new Error('The job folder moved. Reload the workspace.');
    assertFolder(job.FileRef, fresh.FileRef);
    if (fresh.Id !== file.Id || fresh.FSObjType !== 0 || fresh.FileRef !== file.FileRef || fresh.FileLeafRef !== file.FileLeafRef) {
      throw new Error('The file moved or changed. Refresh the folder before trying again.');
    }
    if (!can(fresh.EffectiveBasePermissions, permission)) throw new Error('You do not have permission for this file action.');
    if (etag(fresh) !== etag(file)) throw new Error('Someone changed this file. Refresh the folder before trying again.');
    assertEditingAllowed(this.editingBlocked);
    return url;
  }
  public async renameFile(job: Job, file: DocumentItem, baseName: string): Promise<DocumentItem> {
    const name = renamedFileName(file.FileLeafRef, baseName);
    const url = await this.verifyFileMutation(job, file, 4);
    // FileLeafRef updates never request replacement of another file.
    await this.request(url, 'POST', {
      'Content-Type': 'application/json;odata=nometadata', 'IF-MATCH': etag(file), 'X-HTTP-Method': 'MERGE'
    }, JSON.stringify({ FileLeafRef: name }));
    const saved = await this.request(this.query(url, { $select: documentFields })) as unknown as DocumentItem;
    assertFolder(job.FileRef, saved.FileRef);
    if (saved.Id !== file.Id || saved.FSObjType !== 0) throw new Error('Rename completed, but the file could not be verified. Refresh the folder.');
    return saved;
  }
  public async recycleFile(job: Job, file: DocumentItem): Promise<RecycleResult> {
    const url = await this.verifyFileMutation(job, file, 8);
    assertEditingAllowed(this.editingBlocked);
    // recycle() returns a receipt. Its ETag enforcement is not documented;
    // validation above is a preflight check, not an atomic concurrency guarantee.
    let receipt: unknown;
    try {
      const result = await this.request(`${url}/recycle()`, 'POST', { 'Content-Type': 'application/json;odata=nometadata' });
      receipt = typeof result === 'string' ? result : result.value ?? result.Recycle ?? result.recycle;
    } catch { return { state: 'unknown' }; }
    if (typeof receipt !== 'string' || !/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(receipt) || /^0{8}-0{4}-0{4}-0{4}-0{12}$/.test(receipt)) return { state: 'unknown' };
    try { return await this.verifyRecycledFile(job, file, receipt); }
    catch { return { state: 'pending', recycleBinId: receipt }; }
  }
  public async verifyRecycledFile(job: Job, file: DocumentItem, recycleBinId: string): Promise<RecycleResult> {
    assertJob(job, this.config); assertFolder(job.FileRef, file.FileRef);
    if (file.FSObjType !== 0 || !/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(recycleBinId)) throw new Error('Invalid recycling verification request.');
    const pending: RecycleResult = { state: 'pending', recycleBinId };
    try {
      const entry = await this.request(this.query(`${this.config.siteUrl}/_api/web/RecycleBin('${recycleBinId}')`, { $select: 'Id,LeafName,DirName,ItemState' }));
      const expected = file.FileRef.slice(0, file.FileRef.lastIndexOf('/')).replace(/^\/+|\/+$/g, '');
      const site = new URL(this.config.siteUrl).pathname.replace(/^\/+|\/+$/g, '');
      const directory = typeof entry.DirName === 'string' ? entry.DirName.replace(/^\/+|\/+$/g, '') : undefined;
      const relative = site && expected.toLowerCase().startsWith(`${site.toLowerCase()}/`) ? expected.slice(site.length + 1) : expected;
      if (String(entry.Id).toLowerCase() !== recycleBinId.toLowerCase() || entry.LeafName !== file.FileLeafRef || directory === undefined || ![expected, relative].some(path => path.toLowerCase() === directory.toLowerCase()) || ![1, 2].includes(Number(entry.ItemState))) return pending;
      return { state: 'verified', recycleBinId };
    } catch { return pending; }
  }
  public async saveDocumentType(job: Job, file: DocumentItem, value: string): Promise<DocumentItem> {
    assertEditingAllowed(this.editingBlocked);
    assertJob(job, this.config); assertFolder(job.FileRef, file.FileRef);
    if (!Number.isSafeInteger(file.Id) || file.Id <= 0 || file.FSObjType !== 0) throw new Error('Only files can be classified.');
    if ((await this.job(job.Id)).FileRef !== job.FileRef) throw new Error('The job folder moved. Reload the workspace before classifying files.');
    const url = this.query(`${this.list(this.config.jobsListId)}/items(${file.Id})`, { $select: documentFields });
    const verify = (current: DocumentItem): void => {
      assertFolder(job.FileRef, current.FileRef);
      if (current.FSObjType !== 0 || current.FileRef !== file.FileRef) throw new Error('The file moved or changed. Your draft is kept; reopen the folder to compare.');
    };
    const fresh = await this.request(url) as unknown as DocumentItem;
    verify(fresh);
    if (!can(fresh.EffectiveBasePermissions, 4)) throw new Error('You do not have permission to classify this file.');
    if (etag(fresh) !== etag(file)) throw new Error('Someone changed this file. Your draft is kept; reopen the folder to compare.');
    const field = (await this.metadata()).documentType;
    if (field.readOnly) throw new Error('Document Type is read-only.');
    if (!value && field.required) throw new Error('Choose a Document Type.');
    if (value && value !== file.Document_x0020_Type && !field.fillIn && !field.choices.includes(value)) throw new Error('Choose an existing Document Type.');
    assertEditingAllowed(this.editingBlocked);
    await this.request(`${this.list(this.config.jobsListId)}/items(${file.Id})`, 'POST', {
      'Content-Type': 'application/json;odata=nometadata', 'IF-MATCH': etag(file), 'X-HTTP-Method': 'MERGE'
    }, JSON.stringify({ Document_x0020_Type: value || null }));
    const saved = await this.request(url) as unknown as DocumentItem;
    verify(saved);
    return saved;
  }
  public notes(jobNumber: string, next?: string): Promise<Page<JobNote>> {
    const base = `${this.list(this.config.notesListId)}/items`;
    if (!jobNumber.trim()) return Promise.resolve({ items: [] });
    return this.page<JobNote>(next || this.query(base, {
      $select: noteFields, $filter: `JobNumber eq ${quote(jobNumber)}`, $orderby: 'Id desc', $top: '30'
    }), base);
  }
  public async validateAssociation(job: Job): Promise<void> {
    const number = job.Job_x0020_Number;
    if (!number || !number.trim()) throw new Error('This job has no Job Number. Related editing is unavailable.');
    const base = `${this.list(this.config.jobsListId)}/items`;
    const page = await this.page<Job>(this.query(base, {
      $select: 'Id', $filter: `${jobFilter(this.config, '', true)} and Job_x0020_Number eq ${quote(number)}`, $top: '2'
    }), base);
    if (page.next || page.items.length !== 1 || page.items[0].Id !== job.Id) {
      throw new Error('This Job Number is ambiguous or unavailable. Resolve duplicate parent jobs before editing related records.');
    }
  }
  public metadata(): Promise<Metadata> {
    if (!this.metadataPromise) {
      this.metadataPromise = Promise.all([
        this.statusMetadata(),
        this.drafterMetadata(),
        this.request(`${this.list(this.config.notesListId)}?$select=EffectiveBasePermissions`),
        this.request(`${this.list(this.config.jobsListId)}/fields/getbyinternalnameortitle('Document_x0020_Type')?$select=Choices,Required,ReadOnlyField,FillInChoice`)
      ]).then(([status, drafter, notes, document]) => {
        const choices = (value: unknown): string[] => Array.isArray(value) ? value as string[] : (value as { results: string[] }).results;
        return { statuses: status.choices, drafters: drafter.choices, notesPermissions: notes.EffectiveBasePermissions as Permissions,
          documentType: { choices: choices(document.Choices), required: document.Required === true, readOnly: document.ReadOnlyField === true, fillIn: document.FillInChoice === true } };
      }).catch(error => { this.metadataPromise = undefined; throw error; });
    }
    return this.metadataPromise;
  }
  public statusMetadata(): Promise<StatusField> {
    if (!this.statusPromise) this.statusPromise = this.request(`${this.list(this.config.jobsListId)}/fields/getbyinternalnameortitle('Status')?$select=Choices,Required,ReadOnlyField`).then(field => {
      const choices = Array.isArray(field.Choices) ? field.Choices : (field.Choices as { results?: unknown })?.results;
      if (!Array.isArray(choices) || !choices.every(choice => typeof choice === 'string')) throw new Error('Status choices are unavailable.');
      return { choices: choices as string[], required: field.Required === true, readOnly: field.ReadOnlyField === true };
    }).catch(error => { this.statusPromise = undefined; throw error; });
    return this.statusPromise;
  }
  public async saveJobStatus(job: Job, status: string): Promise<Job> {
    assertEditingAllowed(this.editingBlocked);
    const fresh = await this.job(job.Id);
    if (!can(fresh.EffectiveBasePermissions, 4)) throw new Error('You do not have permission to edit this job.');
    if (etag(fresh) !== etag(job)) throw new Error('Someone changed this job. Your draft is kept. Refresh jobs after copying your draft to compare.');
    const field = await this.statusMetadata();
    if (field.readOnly) throw new Error('Status is read-only.');
    if ((!status && field.required) || (status && status !== fresh.Status && !field.choices.includes(status))) throw new Error('Choose an existing Status.');
    assertEditingAllowed(this.editingBlocked);
    await this.request(`${this.list(this.config.jobsListId)}/items(${job.Id})`, 'POST', {
      'Content-Type': 'application/json;odata=nometadata', 'IF-MATCH': etag(job), 'X-HTTP-Method': 'MERGE'
    }, JSON.stringify({ Status: status || null }));
    return this.job(job.Id);
  }
  public drafterMetadata(): Promise<ChoiceField> {
    if (!this.drafterPromise) this.drafterPromise = this.request(`${this.list(this.config.jobsListId)}/fields/getbyinternalnameortitle('Drafter')?$select=Choices,Required,ReadOnlyField`).then(field => {
      const choices = Array.isArray(field.Choices) ? field.Choices : (field.Choices as { results?: unknown })?.results;
      if (!Array.isArray(choices) || !choices.every(choice => typeof choice === 'string')) throw new Error('Drafter choices are unavailable.');
      return { choices: choices as string[], required: field.Required === true, readOnly: field.ReadOnlyField === true };
    }).catch(error => { this.drafterPromise = undefined; throw error; });
    return this.drafterPromise;
  }
  public async saveJobDrafter(job: Job, drafter: string): Promise<Job> {
    assertEditingAllowed(this.editingBlocked);
    const fresh = await this.job(job.Id);
    if (fresh.Id !== job.Id || fresh.FileRef !== job.FileRef) throw new Error('The job moved or changed. Refresh jobs before editing Drafter.');
    if (!can(fresh.EffectiveBasePermissions, 4)) throw new Error('You do not have permission to edit this job.');
    if (etag(fresh) !== etag(job)) throw new Error('Someone changed this job. Your draft is kept. Refresh jobs after copying your draft to compare.');
    const field = await this.drafterMetadata();
    if (field.readOnly) throw new Error('Drafter is read-only.');
    if ((!drafter && field.required) || (drafter && drafter !== fresh.Drafter && !field.choices.includes(drafter))) throw new Error('Choose an existing Drafter.');
    assertEditingAllowed(this.editingBlocked);
    await this.request(`${this.list(this.config.jobsListId)}/items(${job.Id})`, 'POST', {
      'Content-Type': 'application/json;odata=nometadata', 'IF-MATCH': etag(job), 'X-HTTP-Method': 'MERGE'
    }, JSON.stringify({ Drafter: drafter || null }));
    return this.job(job.Id);
  }
  public async saveJob(job: Job, draft: JobDraft): Promise<void> {
    assertEditingAllowed(this.editingBlocked);
    const fresh = await this.job(job.Id);
    if (!can(fresh.EffectiveBasePermissions, 4)) throw new Error('You do not have permission to edit this job.');
    if (etag(fresh) !== etag(job)) throw new Error('Someone changed this job. Your draft is kept. Open a fresh copy to compare.');
    const metadata = await this.metadata();
    if (draft.Status && !metadata.statuses.includes(draft.Status)) throw new Error('Choose an existing Job Status.');
    if (draft.Drafter && !metadata.drafters.includes(draft.Drafter)) throw new Error('Choose an existing Drafter.');
    if (draft.Job_x0020_Name.length > 255) throw new Error('Job Name must be 255 characters or fewer.');
    let installationDate: string | null = job.Install_x0020_Date || null;
    if (draft.Install_x0020_Date !== fresh.installationDateLocal) {
      if (draft.Install_x0020_Date && (!/^\d{4}-\d{2}-\d{2}$/.test(draft.Install_x0020_Date) ||
          new Date(`${draft.Install_x0020_Date}T00:00:00Z`).toISOString().slice(0, 10) !== draft.Install_x0020_Date)) throw new Error('Enter a valid installation date.');
      installationDate = draft.Install_x0020_Date ? await this.convertDate('LocalTimeToUTC', `${draft.Install_x0020_Date}T00:00:00`) : null;
    }
    assertEditingAllowed(this.editingBlocked);
    await this.request(`${this.list(this.config.jobsListId)}/items(${job.Id})`, 'POST', {
      'Content-Type': 'application/json;odata=nometadata', 'IF-MATCH': etag(job), 'X-HTTP-Method': 'MERGE'
    }, JSON.stringify({ Job_x0020_Name: draft.Job_x0020_Name, Status: draft.Status || null,
      Drafter: draft.Drafter || null, Install_x0020_Date: installationDate, Note: draft.Note }));
  }
  public async saveNote(job: Job, draft: NoteDraft, existing?: JobNote): Promise<void> {
    assertEditingAllowed(this.editingBlocked);
    if (!draft.Note.trim()) throw new Error('Enter a note before saving.');
    const freshJob = await this.job(job.Id);
    if (freshJob.Job_x0020_Number !== job.Job_x0020_Number) throw new Error('The Job Number changed. Reload this workspace before saving.');
    await this.validateAssociation(freshJob);
    let url = `${this.list(this.config.notesListId)}/items`;
    const headers: Record<string, string> = { 'Content-Type': 'application/json;odata=nometadata' };
    if (existing) {
      url += `(${existing.Id})`;
      const fresh = await this.request(this.query(url, { $select: noteFields })) as unknown as JobNote;
      if (fresh.JobNumber !== freshJob.Job_x0020_Number) throw new Error('This note is no longer associated with this job.');
      if (!can(fresh.EffectiveBasePermissions, 4)) throw new Error('You do not have permission to edit this note.');
      if (etag(fresh) !== etag(existing)) throw new Error('Someone changed this note. Your draft is kept. Open a fresh copy to compare.');
      headers['IF-MATCH'] = etag(existing); headers['X-HTTP-Method'] = 'MERGE';
    } else {
      if (!can((await this.metadata()).notesPermissions, 2)) throw new Error('You do not have permission to add notes.');
    }
    assertEditingAllowed(this.editingBlocked);
    await this.request(url, 'POST', headers, JSON.stringify({
      Note: draft.Note, Resolution: draft.Resolution, Hide: draft.Hide,
      ...(!existing ? { JobNumber: freshJob.Job_x0020_Number } : {})
    }));
  }
}
