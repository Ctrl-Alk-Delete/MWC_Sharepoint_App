import type { Job, OperationsConfig, Permissions } from './models';

export const NARROW_LAYOUT_WIDTH = 1024;
export const quote = (value: string): string => `'${value.replace(/'/g, "''")}'`;
export const can = (permissions: Permissions | undefined, flag: 2 | 4 | 8): boolean =>
  !!permissions && (Number(permissions.Low) & flag) === flag;
export const etag = (item: { '@odata.etag'?: string; 'odata.etag'?: string }): string => {
  const tag = item['@odata.etag'] || item['odata.etag'];
  if (!tag || tag === '*') throw new Error('The record version is missing. Reload before editing.');
  return tag;
};
export const isNarrowLayout = (): boolean => window.matchMedia(`(max-width: ${NARROW_LAYOUT_WIDTH}px)`).matches;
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
export const jobName = (job: Job): string => job.Job_x0020_Name?.trim() || job.FileLeafRef || job.FileRef.split('/').pop() || `Unnamed job ${job.Id}`;
export function directionsUrl(job: Job): string | undefined {
  if (!job.Street_x0020_Address?.trim() || (!job.City?.trim() && !job.Zip?.trim())) return undefined;
  const url = new URL('https://www.google.com/maps/dir/');
  url.searchParams.set('api', '1');
  url.searchParams.set('destination', [job.Street_x0020_Address, job.City, job.State, job.Zip].filter(Boolean).join(', '));
  return url.href;
}
export function assertFolder(root: string, path: string): void {
  if (!path.startsWith('/') || path.includes('\\') || Array.from(path).some(character => character.charCodeAt(0) < 32) || path.split('/').some(segment => segment === '.' || segment === '..') ||
      !(path.toLowerCase() === root.toLowerCase() || path.toLowerCase().startsWith(`${root.toLowerCase()}/`))) {
    throw new Error('Navigation must stay inside this job’s Document Set.');
  }
}
export function itemsResource(input: string, siteUrl: string): string {
  const url = new URL(input);
  const site = new URL(siteUrl);
  if (url.origin !== site.origin || url.username || url.password || url.hash) throw new Error('Invalid pagination resource.');
  let path: string;
  try { path = decodeURIComponent(url.pathname).replace(/\/$/, '').toLowerCase(); }
  catch { throw new Error('Invalid pagination encoding.'); }
  const prefix = `${site.pathname.replace(/\/$/, '').toLowerCase()}/_api/web/lists`;
  if (!path.startsWith(prefix)) throw new Error('Invalid pagination resource.');
  const selector = path.slice(prefix.length);
  const match = /^(?:\((?:guid)?'\{?([0-9a-f-]{36})\}?'\)|\/getbyid\('\{?([0-9a-f-]{36})\}?'\))\/items$/.exec(selector);
  if (!match) throw new Error('Invalid pagination resource.');
  return match[1] || match[2];
}
export function officeAppUrl(name: string, url: string): string | undefined {
  const extension = name.split('.').pop()?.toLowerCase();
  const scheme = /^(docx?|docm|dotx?)$/.test(extension || '') ? 'ms-word'
    : /^(xlsx?|xlsm|xlsb)$/.test(extension || '') ? 'ms-excel'
    : /^(pptx?|pptm|ppsx?)$/.test(extension || '') ? 'ms-powerpoint' : undefined;
  return scheme ? `${scheme}:ofv|u|${url}` : undefined;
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
  if (search.trim()) {
    const value = quote(search.trim());
    terms.push(`(Job_x0020_Number eq ${value} or startswith(Job_x0020_Name,${value}) or ((Job_x0020_Name eq null or Job_x0020_Name eq '') and startswith(FileLeafRef,${value})))`);
  }
  return terms.join(' and ');
}
export function assertJob(job: Job, config: OperationsConfig): void {
  if (!job.ContentTypeId.toLowerCase().startsWith(config.jobContentTypeId.toLowerCase()) || job.FileDirRef !== config.jobsRoot) {
    throw new Error('This link does not identify a top-level Job Folder Document Set.');
  }
}
export function assertEditingAllowed(blocked: () => boolean): void {
  if (blocked()) throw new Error('Custom editing is unavailable on this device or disabled for this web part. Your draft has been kept.');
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

// A leading dot alone is part of the base name, not an extension.
export function splitFileName(name: string): { base: string; extension: string } {
  const dot = name.lastIndexOf('.');
  return dot > 0 ? { base: name.slice(0, dot), extension: name.slice(dot) } : { base: name, extension: '' };
}
export function renamedFileName(original: string, base: string): string {
  const extension = splitFileName(original).extension;
  const name = base + extension;
  if (!base.trim() || base !== base.trim() || /["*:<>?\\/|]/.test(name) || Array.from(name).some(character => character.charCodeAt(0) < 32) || /[. ]$/.test(base) ||
    name.length > 255 || name === '.' || name === '..' || /^~\$/.test(name) ||
    /^(?:CON|PRN|AUX|NUL|COM[0-9]|LPT[0-9])(?:\.|$)/i.test(name) || /^\.lock$/i.test(name) || /_vti_/i.test(name) || name.toLowerCase() === 'desktop.ini') {
    throw new Error('Enter a valid filename without surrounding spaces or reserved characters.');
  }
  if (!extension && splitFileName(name).extension) throw new Error('Keep this file extensionless.');
  return name;
}
