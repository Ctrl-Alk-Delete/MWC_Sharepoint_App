import type { JobCreationData } from './creationModels';
export interface Permissions { High: string; Low: string; }
export interface Job {
  Id: number; Job_x0020_Number?: string; Job_x0020_Name?: string; Status?: string;
  Drafter?: string; Install_x0020_Date?: string; Note?: string; FileRef: string;
  FileDirRef: string; ContentTypeId: string; EffectiveBasePermissions?: Permissions;
  '@odata.etag'?: string; 'odata.etag'?: string;
  FieldValuesAsText?: { Install_x0020_Date?: string }; installationDateLocal?: string;
  FileLeafRef?: string; Quartz?: string; Tax?: string; In_x002d_Wall?: string;
  Street_x0020_Address?: string; City?: string; State?: string; Zip?: string;
  Suite_x0028_s_x0029_?: string; BaseContractAmount?: number; FSObjType?: number;
}
export interface JobNote {
  Id: number; JobNumber: string; Note?: string; Resolution?: string; Hide: boolean;
  EffectiveBasePermissions?: Permissions; '@odata.etag'?: string; 'odata.etag'?: string;
}
export interface DocumentItem { Id: number; FileLeafRef: string; FileRef: string; FSObjType: number; Modified?: string;
  Document_x0020_Type?: string; EffectiveBasePermissions?: Permissions; '@odata.etag'?: string; 'odata.etag'?: string; }
export interface FileActions { fileUrl: string; browserUrl: string; sharePointUrl: string; previewUrl?: string; imageUrl?: string; appUrl?: string; previewMessage?: string; pdfAppUrl?: string; pdfAppMessage?: string; }
export interface Page<T> { items: T[]; next?: string; }
export interface ChoiceField { choices: string[]; required: boolean; readOnly: boolean; }
export type StatusField = ChoiceField;
export interface NoteDraft { Note: string; Resolution: string; Hide: boolean; }
export interface JobDraft { Job_x0020_Name: string; Status: string; Drafter: string; Install_x0020_Date: string; Note: string; }
export interface WorkflowLink { key: string; label: string; url: string; jobField?: string; }
export interface OperationsConfig {
  siteUrl: string; jobsListId: string; notesListId: string; jobsRoot: string;
  jobContentTypeId: string; homePageUrl: string; workspacePageUrl: string;
  estimatesListId?: string; estimatesRoot?: string; estimateContentTypeId?: string;
  workflowLinks: WorkflowLink[]; referenceLinks: WorkflowLink[];
}
export interface Metadata { statuses: string[]; drafters: string[]; notesPermissions: Permissions;
  documentType: { choices: string[]; required: boolean; readOnly: boolean; fillIn: boolean }; }
export interface HttpResponse { ok: boolean; status: number; json(): Promise<unknown>; text?(): Promise<string>; }
export interface Transport { request(url: string, method: 'GET' | 'POST', headers?: Record<string, string>, body?: string): Promise<HttpResponse>; }
export type RecycleResult = { state: 'verified' | 'pending'; recycleBinId: string } | { state: 'unknown' };
export interface OperationsData extends JobCreationData {
  statusMetadata(): Promise<StatusField>;
  saveJobStatus(job: Job, status: string): Promise<Job>;
  drafterMetadata(): Promise<ChoiceField>;
  saveJobDrafter(job: Job, drafter: string): Promise<Job>;
  jobs(search: string, includeCompleted: boolean, next?: string): Promise<Page<Job>>;
  job(id: number): Promise<Job>;
  documents(job: Job, folder: string, next?: string): Promise<Page<DocumentItem>>;
  fileActions(job: Job, file: DocumentItem): Promise<FileActions>;
  sharingDialogUrl(job: Job, file: DocumentItem): Promise<string>;
  renameFile(job: Job, file: DocumentItem, baseName: string): Promise<DocumentItem>;
  recycleFile(job: Job, file: DocumentItem): Promise<RecycleResult>;
  verifyRecycledFile(job: Job, file: DocumentItem, recycleBinId: string): Promise<RecycleResult>;
  saveDocumentType(job: Job, file: DocumentItem, value: string): Promise<DocumentItem>;
  notes(jobNumber: string, next?: string): Promise<Page<JobNote>>;
  validateAssociation(job: Job): Promise<void>;
  metadata(): Promise<Metadata>;
  saveJob(job: Job, draft: JobDraft): Promise<void>;
  saveNote(job: Job, draft: NoteDraft, existing?: JobNote): Promise<void>;
}
