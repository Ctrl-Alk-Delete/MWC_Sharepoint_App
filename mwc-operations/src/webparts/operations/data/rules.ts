import type { Job, OperationsConfig, Permissions } from './models';

export const READ_ONLY_WIDTH = 1024;
export const quote = (value: string): string => `'${value.replace(/'/g, "''")}'`;
export const can = (permissions: Permissions | undefined, flag: 2 | 4): boolean =>
  !!permissions && (Number(permissions.Low) & flag) === flag;
export const etag = (item: { '@odata.etag'?: string; 'odata.etag'?: string }): string => {
  const tag = item['@odata.etag'] || item['odata.etag'];
  if (!tag || tag === '*') throw new Error('The record version is missing. Reload before editing.');
  return tag;
};
export const isMobile = (): boolean => window.matchMedia(`(max-width: ${READ_ONLY_WIDTH}px)`).matches;
export function safeUrl(input: string, siteUrl: string): string {
  const site = new URL(siteUrl);
  const url = new URL(input, `${siteUrl}/`);
  if (url.protocol !== 'https:' || url.origin !== site.origin || url.username || url.password) {
    throw new Error('Page and workflow URLs must use HTTPS on the configured SharePoint tenant.');
  }
  return url.href;
}
export function workspaceUrl(config: OperationsConfig, id: number): string {
  const url = new URL(safeUrl(config.workspacePageUrl, config.siteUrl));
  url.searchParams.set('jobId', String(id));
  return url.href;
}
export function documentUrl(serverRelativePath: string, siteUrl: string): string {
  // FileRef is a decoded path: #, %, and ? are filename characters, not URI syntax.
  return safeUrl(serverRelativePath.split('/').map(segment => encodeURIComponent(segment)).join('/'), siteUrl);
}
export function workflowUrl(url: string, siteUrl: string, jobNumber?: string, field?: string): string {
  const result = new URL(safeUrl(url, siteUrl));
  if (field && jobNumber) {
    // Reserve filter slot 1 for the job; all configured links use unfiltered views.
    result.searchParams.set('FilterField1', field);
    result.searchParams.set('FilterValue1', jobNumber);
    result.searchParams.set('FilterType1', 'Text');
  }
  return result.href;
}
export function jobFilter(config: OperationsConfig, search: string, completed: boolean): string {
  const terms = [
    `startswith(ContentTypeId,${quote(config.jobContentTypeId)})`,
    `FileDirRef eq ${quote(config.jobsRoot)}`
  ];
  if (!completed) terms.push("(Status ne '5 Complete' or Status eq null)");
  if (search.trim()) terms.push(`(Job_x0020_Number eq ${quote(search.trim())} or startswith(Job_x0020_Name,${quote(search.trim())}))`);
  return terms.join(' and ');
}
export function assertJob(job: Job, config: OperationsConfig): void {
  if (!job.ContentTypeId.toLowerCase().startsWith(config.jobContentTypeId.toLowerCase()) || job.FileDirRef !== config.jobsRoot) {
    throw new Error('This link does not identify a top-level Job Folder Document Set.');
  }
}
export function assertDesktop(check: () => boolean): void {
  if (check()) throw new Error('Editing is available only above 1,024 pixels. Your draft has been kept.');
}
export function validateConfig(config: OperationsConfig): void {
  const guid = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
  if (!guid.test(config.jobsListId) || !guid.test(config.notesListId)) throw new Error('Configure valid Jobs and Notes list GUIDs.');
  const site = new URL(config.siteUrl);
  if (site.protocol !== 'https:' || site.username || site.password || site.search || site.hash || config.siteUrl.endsWith('/')) {
    throw new Error('The data site must be an absolute HTTPS web URL without credentials, query, fragment, or trailing slash.');
  }
  if (!/^0x0120D520[0-9a-f]+$/i.test(config.jobContentTypeId)) throw new Error('Configure a Job Folder Document Set content type ID.');
  if (!config.jobsRoot.startsWith(`${site.pathname.replace(/\/$/, '')}/`) || config.jobsRoot.endsWith('/')) {
    throw new Error('Configure the library root as a server-relative path without a trailing slash.');
  }
  safeUrl(config.homePageUrl, config.siteUrl); safeUrl(config.workspacePageUrl, config.siteUrl);
  [...config.workflowLinks, ...config.referenceLinks].forEach(link => {
    if (!link.label || !link.key) throw new Error('Each navigation link needs a key and label.');
    safeUrl(link.url, config.siteUrl);
  });
}
