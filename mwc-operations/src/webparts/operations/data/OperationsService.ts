import type { DocumentItem, FileActions, Job, JobDraft, JobNote, Metadata, NoteDraft, OperationsConfig, OperationsData, Page, Permissions, Transport } from './models';
import { assertDesktop, assertFolder, assertJob, can, documentUrl, etag, itemsResource, jobFilter, officeAppUrl, quote, safeUrl } from './rules';

const jobFields = 'Id,Job_x0020_Number,Job_x0020_Name,Status,Drafter,Install_x0020_Date,Note,FileRef,FileDirRef,FileLeafRef,ContentTypeId,EffectiveBasePermissions,FieldValuesAsText/Install_x0020_Date,Quartz,Tax,In_x002d_Wall,Street_x0020_Address,City,State,Zip';
const noteFields = 'Id,JobNumber,Note,Resolution,Hide,EffectiveBasePermissions';
type Json = Record<string, unknown>;

export class OperationsService implements OperationsData {
  private readonly config: OperationsConfig;
  private readonly transport: Transport;
  private readonly mobile: () => boolean;
  private metadataPromise: Promise<Metadata> | undefined;
  private viewPromise: Promise<string> | undefined;
  public constructor(config: OperationsConfig, transport: Transport, mobile: () => boolean) {
    this.config = config; this.transport = transport; this.mobile = mobile;
  }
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
      $orderby: 'Status asc,Job_x0020_Number asc,Id asc', $top: '100'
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
      $select: 'Id,FileLeafRef,FileRef,FSObjType,Modified', $filter: `FileDirRef eq ${quote(folder)}`,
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
    const current = await this.request(`${this.list(this.config.jobsListId)}/items(${file.Id})?$select=Id,FileRef,FileLeafRef,FSObjType`) as unknown as DocumentItem;
    assertFolder(job.FileRef, current.FileRef);
    if (current.FSObjType !== 0 || current.FileRef !== file.FileRef) throw new Error('The file moved or changed. Refresh the folder before opening it.');
    const raw = documentUrl(current.FileRef, this.config.siteUrl);
    const download = new URL(`${this.config.siteUrl}/_layouts/15/download.aspx`);
    download.searchParams.set('SourceUrl', raw);
    let previewUrl: string | undefined;
    try {
      // This POST resolves a read-only viewer; it does not edit the file and is allowed on mobile.
      const result: unknown = await this.request(`${this.list(this.config.jobsListId)}/items(${file.Id})/getWOPIFrameUrl(0)`, 'POST');
      const object = result as Json;
      const value = typeof result === 'string' ? result : object.value || object.GetWOPIFrameUrl || object.getWOPIFrameUrl;
      if (typeof value === 'string' && value) {
        const viewer = new URL(safeUrl(value, this.config.siteUrl));
        if (/\/_layouts\/15\/(?:wopiframe|doc)\.aspx$/i.test(viewer.pathname)) previewUrl = viewer.href;
      }
    } catch {
      // No associated WOPI renderer or blocked viewer: retain an explicit SharePoint fallback.
    }
    const image = /\.(png|jpe?g|gif|webp|bmp)$/i.test(current.FileLeafRef);
    let browserUrl = previewUrl;
    if (!browserUrl) {
      if (!this.viewPromise) this.viewPromise = this.request(`${this.list(this.config.jobsListId)}?$select=DefaultViewUrl`).then(result => {
        if (typeof result.DefaultViewUrl !== 'string' || !result.DefaultViewUrl) throw new Error('The library viewing URL is unavailable.');
        return safeUrl(result.DefaultViewUrl, this.config.siteUrl);
      }).catch(error => { this.viewPromise = undefined; throw error; });
      const libraryView = new URL(await this.viewPromise);
      libraryView.searchParams.set('id', current.FileRef); libraryView.searchParams.set('parent', current.FileRef.slice(0, current.FileRef.lastIndexOf('/')));
      browserUrl = libraryView.href;
    }
    return { browserUrl, downloadUrl: download.href,
      previewUrl: image ? undefined : previewUrl, imageUrl: image ? raw : undefined,
      appUrl: officeAppUrl(current.FileLeafRef, raw) };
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
        this.request(`${this.list(this.config.jobsListId)}/fields/getbyinternalnameortitle('Status')?$select=Choices`),
        this.request(`${this.list(this.config.jobsListId)}/fields/getbyinternalnameortitle('Drafter')?$select=Choices`),
        this.request(`${this.list(this.config.notesListId)}?$select=EffectiveBasePermissions`)
      ]).then(([status, drafter, notes]) => {
        const choices = (value: unknown): string[] => Array.isArray(value) ? value as string[] : (value as { results: string[] }).results;
        return { statuses: choices(status.Choices), drafters: choices(drafter.Choices), notesPermissions: notes.EffectiveBasePermissions as Permissions };
      }).catch(error => { this.metadataPromise = undefined; throw error; });
    }
    return this.metadataPromise;
  }
  public async saveJob(job: Job, draft: JobDraft): Promise<void> {
    assertDesktop(this.mobile);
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
    assertDesktop(this.mobile);
    await this.request(`${this.list(this.config.jobsListId)}/items(${job.Id})`, 'POST', {
      'Content-Type': 'application/json;odata=nometadata', 'IF-MATCH': etag(job), 'X-HTTP-Method': 'MERGE'
    }, JSON.stringify({ Job_x0020_Name: draft.Job_x0020_Name, Status: draft.Status || null,
      Drafter: draft.Drafter || null, Install_x0020_Date: installationDate, Note: draft.Note }));
  }
  public async saveNote(job: Job, draft: NoteDraft, existing?: JobNote): Promise<void> {
    assertDesktop(this.mobile);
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
    assertDesktop(this.mobile);
    await this.request(url, 'POST', headers, JSON.stringify({
      Note: draft.Note, Resolution: draft.Resolution, Hide: draft.Hide,
      ...(!existing ? { JobNumber: freshJob.Job_x0020_Number } : {})
    }));
  }
}
