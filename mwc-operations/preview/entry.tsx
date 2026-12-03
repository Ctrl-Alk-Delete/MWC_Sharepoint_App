// Local-only synthetic fixtures. This entry is not included in the SPFx bundle.
import * as React from 'react';
import { createRoot } from 'react-dom/client';
import Operations from '../src/webparts/operations/components/Operations';
import { defaultConfig } from '../src/webparts/operations/data/defaultConfig';
import { documentUrl, renamedFileName } from '../src/webparts/operations/data/rules';
import type { DocumentItem, Job, JobNote, OperationsData } from '../src/webparts/operations/data/models';
import { creationMetadata, estimates } from './creationFixtures';
import { creationValues, folderName } from '../src/webparts/operations/data/creationRules';

const permissions = { High: '0', Low: '15' };
const names = ['Northside Library — Reception & Casework', 'Oak Park Medical Center', 'West Loop Office Renovation', 'Cedar Grove Community Center'];
const jobs: Job[] = names.map((name, index) => ({
  Id: index + 1, Job_x0020_Number: index === 0 ? undefined : `00${127 + index}`, Job_x0020_Name: name,
  Status: ['1 Drafting', '2 Out For Review', '4 Production', '5 Complete'][index],
  FileRef: `${defaultConfig.jobsRoot}/${127 + index}`, FileDirRef: defaultConfig.jobsRoot,
  ContentTypeId: defaultConfig.jobContentTypeId, EffectiveBasePermissions: permissions,
  FileLeafRef: `${127 + index} Job folder`, Quartz: index === 1 ? 'No' : 'Quartz', Tax: 'Tax', In_x002d_Wall: index === 2 ? '' : 'In-Wall Brackets', Street_x0020_Address: index === 0 ? undefined : '100 Main Street', City: index === 0 ? undefined : 'Chicago', State: index === 0 ? undefined : 'IL', Zip: index === 0 ? undefined : '60601',
  Drafter: index === 0 ? undefined : 'Ryan M', Install_x0020_Date: '2026-12-08T06:00:00Z', installationDateLocal: '2026-12-08',
  FieldValuesAsText: { Install_x0020_Date: 'Dec 8, 2026' }, Note: index === 0 ? undefined : 'Coordinate field measurements before releasing casework.',
  'odata.etag': '"1"'
}));
const notes: JobNote[] = [{ Id: 1, JobNumber: '00127', Note: 'Confirm access with the superintendent before the site visit.', Resolution: '', Hide: false, EffectiveBasePermissions: permissions }];
const folders = new Map<string, DocumentItem[]>();
const shortcutTargets = new Map<number, string>();
const service: OperationsData = {
  creationMetadata: async () => creationMetadata,
  estimates: async suffix => ({ items: estimates.filter(item => item.Status !== 'Awarded' && item.ProjectNumber.startsWith(`EST-${suffix}`)) }),
  estimate: async id => ({ ...estimates.find(item => item.Id === id)! }),
  createJob: async (draft, estimate) => {
    const job: Job = { Id: 100 + jobs.length, ...creationValues(draft), FileRef: `${defaultConfig.jobsRoot}/${folderName(draft)}`, FileDirRef: defaultConfig.jobsRoot, FileLeafRef: folderName(draft), ContentTypeId: defaultConfig.jobContentTypeId, FSObjType: 1, EffectiveBasePermissions: permissions, 'odata.etag': '"1"' } as Job;
    jobs.push(job); folders.set(job.FileRef, estimate ? [{ Id: 1000 + job.Id, FileLeafRef: 'Estimate.url', FileRef: `${job.FileRef}/Estimate.url`, FSObjType: 0, EffectiveBasePermissions: permissions }] : []);
    if (estimate) { estimates.find(item => item.Id === estimate.Id)!.Status = 'Awarded'; shortcutTargets.set(1000 + job.Id, documentUrl(estimate.FileRef, defaultConfig.siteUrl)); }
    return { state: 'complete', progress: { draft, folder: job.FileRef, job, estimate, completed: estimate ? ['documentSet', 'metadata', 'shortcut', 'awarded'] : ['documentSet', 'metadata'] }, message: 'Synthetic job created.' };
  },
  recoverJobCreation: async () => { throw new Error('No partial job in this preview.'); },
  confirmJobCreation: async progress => ({ state: 'unknown', progress, message: 'No interrupted creation in this synthetic preview.' }),
  estimateShortcutUrl: async (_job, id) => { const target = shortcutTargets.get(id); if (!target) throw new Error('Preview shortcut target is unavailable.'); return target; },
  drafterMetadata: async () => ({ choices: ['Ryan M', 'Anthony D', 'Nick K', 'Not Assigned', 'Ryan W'], required: false, readOnly: false }),
  saveJobDrafter: async (job, drafter) => { const current = jobs.find(item => item.Id === job.Id)!; current.Drafter = drafter; return { ...current }; },
  sharingDialogUrl: async () => { throw new Error('Native SharePoint sharing cannot be verified in this local preview. Install the candidate on the SharePoint test site.'); },
  statusMetadata: async () => ({ choices: ['0 Recurring', '1 Drafting', '2 Out For Review', '2.1 Revise & Resubmit', '3 Need To Measure', '4 Production', '5 Complete'], required: false, readOnly: false }),
  saveJobStatus: async (job, status) => { const current = jobs.find(item => item.Id === job.Id)!; current.Status = status; return { ...current }; },
  jobs: async (search, completed) => ({ items: jobs.filter(job => (completed || job.Status !== '5 Complete') && (!search || job.Job_x0020_Number === search || job.Job_x0020_Name!.toLowerCase().startsWith(search.toLowerCase()))) }),
  job: async id => { const job = jobs.find(job => job.Id === id); if (!job) throw new Error('Preview job not found.'); return { ...job }; },
  documents: async (_job, folder) => { if (!folders.has(folder)) folders.set(folder, folder.endsWith('/Drawings') ? [] : [
    { Id: 30, FileLeafRef: 'Drawings', FileRef: `${folder}/Drawings`, FSObjType: 1 },
    { Id: 31, FileLeafRef: 'Approved shop drawings.pdf', FileRef: `${folder}/Approved shop drawings.pdf`, FSObjType: 0, EffectiveBasePermissions: permissions, 'odata.etag': '"1"', Modified: '2026-11-16T15:00:00Z' },
    { Id: 32, FileLeafRef: 'Field measurements.xlsx', FileRef: `${folder}/Field measurements.xlsx`, FSObjType: 0, EffectiveBasePermissions: permissions, 'odata.etag': '"1"', Modified: '2026-11-17T15:00:00Z' }
  ]); return { items: folders.get(folder)!.slice().sort((a, b) => b.FSObjType - a.FSObjType || a.FileLeafRef.localeCompare(b.FileLeafRef)) }; },
  renameFile: async (_job, file, base) => { const items = folders.get(file.FileRef.slice(0, file.FileRef.lastIndexOf('/')))!; const name = renamedFileName(file.FileLeafRef, base); if (items.some(item => item.Id !== file.Id && item.FileLeafRef.toLowerCase() === name.toLowerCase())) throw new Error('A file with that name already exists.'); const current = items.find(item => item.Id === file.Id)!; Object.assign(current, { FileLeafRef: name, FileRef: file.FileRef.slice(0, file.FileRef.lastIndexOf('/') + 1) + name, Modified: new Date().toISOString() }); return { ...current }; },
  verifyRecycledFile: async () => ({ state: 'verified', recycleBinId: '12345678-1234-1234-1234-123456789abc' }),
  recycleFile: async (_job, file) => { const folder = file.FileRef.slice(0, file.FileRef.lastIndexOf('/')); folders.set(folder, folders.get(folder)!.filter(item => item.Id !== file.Id)); return { state: 'verified', recycleBinId: '12345678-1234-1234-1234-123456789abc' }; },
  fileActions: async (_job, file) => ({ fileUrl: '/sample-preview.pdf', browserUrl: '#preview', sharePointUrl: '#preview', previewUrl: file.FileLeafRef.endsWith('.pdf') ? '/sample-preview.pdf' : undefined, appUrl: file.FileLeafRef.endsWith('.xlsx') ? 'ms-excel:ofv|u|https://example.com/preview.xlsx' : undefined }),
  notes: async number => ({ items: notes.filter(note => note.JobNumber === number) }),
  metadata: async () => ({ statuses: ['0 Recurring', '1 Drafting', '2 Out For Review', '2.1 Revise & Resubmit', '3 Need To Measure', '4 Production', '5 Complete'], drafters: ['Ryan M', 'Anthony D', 'Nick K', 'Not Assigned', 'Ryan W'], notesPermissions: permissions, documentType: { choices: ['Architectural Drawings', 'Approved Shop Drawings', 'Photos'], required: false, readOnly: false, fillIn: false } }),
  saveDocumentType: async (_job, file, value) => ({ ...file, Document_x0020_Type: value, Modified: new Date().toISOString(), 'odata.etag': '"2"' }),
  validateAssociation: async () => {},
  saveJob: async (job, draft) => { Object.assign(jobs.find(item => item.Id === job.Id)!, draft, { installationDateLocal: draft.Install_x0020_Date, Install_x0020_Date: draft.Install_x0020_Date ? `${draft.Install_x0020_Date}T06:00:00Z` : undefined }); },
  saveNote: async (job, draft, existing) => { if (existing) Object.assign(notes.find(item => item.Id === existing.Id)!, draft); else notes.push({ Id: notes.length + 1, JobNumber: job.Job_x0020_Number!, ...draft, EffectiveBasePermissions: permissions }); }
};
function Preview(): React.ReactElement {
  const [mode, setMode] = React.useState<'home' | 'workspace'>(new URLSearchParams(location.search).has('standalone') ? 'workspace' : 'home');
  const [key, setKey] = React.useState(0);
  React.useEffect(() => {
    const navigate = (event: MouseEvent): void => {
      if (event.defaultPrevented || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey || event.button !== 0) return;
      const link = (event.target as HTMLElement).closest('a');
      if (!link) return;
      const url = new URL(link.href);
      if (url.pathname.endsWith('Job-Workspace.aspx') || url.pathname.endsWith('Operations-Home.aspx')) {
        event.preventDefault();
        if (link.target === '_blank') { window.open('?' + new URLSearchParams({ standalone: '1', jobId: url.searchParams.get('jobId') || '' }).toString(), '_blank', 'noopener'); return; }
        history.pushState({}, '', url.search || '?home=1');
        setMode(url.searchParams.has('standalone') ? 'workspace' : 'home'); setKey(value => value + 1);
      } else { event.preventDefault(); window.alert('Preview only: this action opens SharePoint in the deployed web part.'); }
    };
    const back = (): void => { const next = new URLSearchParams(location.search).has('standalone') ? 'workspace' : 'home'; setMode(previous => { if (previous !== next) setKey(value => value + 1); return next; }); };
    document.addEventListener('click', navigate); window.addEventListener('popstate', back);
    return () => { document.removeEventListener('click', navigate); window.removeEventListener('popstate', back); };
  }, []);
  return <><div style={{ padding: '10px 24px', background: '#f4e7ca', font: '13px Segoe UI' }}>LOCAL PREVIEW · Synthetic sample data · No SharePoint requests or persistent changes</div>
    <Operations key={key} config={defaultConfig} service={service} mode={mode} editingEnabled userDisplayName="Alex — Preview" /></>;
}
createRoot(document.getElementById('app')!).render(<Preview />);
