import type { Job, Page, Permissions } from './models';

export const creationFields = ['Job_x0020_Number', 'Job_x0020_Name', 'Quartz', 'Tax', 'In_x002d_Wall', 'BaseContractAmount', 'Street_x0020_Address', 'Suite_x0028_s_x0029_', 'City', 'State', 'Zip'] as const;
export type CreationField = typeof creationFields[number];
export type CreateJobDraft = Record<CreationField, string>;
export interface CreationConstraint {
  label: string; required: boolean; readOnly: boolean; choices?: string[]; defaultValue: string;
  maxLength?: number; decimals?: number; minimum?: number; maximum?: number;
}
export interface CreationMetadata {
  permissions: Permissions; fields: Record<CreationField, CreationConstraint>;
  initialStatus?: string;
  estimateAvailable: boolean; estimateExplanation?: string;
}
export interface Estimate {
  Id: number; ProjectNumber: string; FileRef: string; FileDirRef: string; FileLeafRef: string; ContentTypeId: string; FSObjType: number;
  Status?: string; Street?: string; Suite_x0028_s_x0029_?: string; City?: string; State?: string; ZipCode?: string;
  EffectiveBasePermissions?: Permissions; 'odata.etag'?: string; '@odata.etag'?: string;
}
export interface CreationProgress {
  draft: CreateJobDraft; folder: string; estimate?: Estimate; job?: Job; baselineEtag?: string; awardAttempted?: boolean;
  creationAcknowledged?: boolean; initialValues?: Record<string, unknown>;
  completed: Array<'documentSet' | 'metadata' | 'shortcut' | 'awarded'>;
}
export interface CreateJobResult {
  state: 'complete' | 'partial' | 'unknown'; progress: CreationProgress; message: string;
}
export interface DocumentSetAdapter {
  prepare(): Promise<void>;
  create(siteUrl: string, root: string, name: string, contentTypeId: string, beforeWrite: () => void): Promise<string>;
}
export interface JobCreationData {
  creationMetadata(): Promise<CreationMetadata>;
  estimates(suffix: string, next?: string): Promise<Page<Estimate>>;
  estimate(id: number): Promise<Estimate>;
  createJob(draft: CreateJobDraft, estimate?: Estimate): Promise<CreateJobResult>;
  confirmJobCreation(progress: CreationProgress): Promise<CreateJobResult>;
  recoverJobCreation(progress: CreationProgress): Promise<CreateJobResult>;
  estimateShortcutUrl(job: Job, fileId: number): Promise<string>;
}
