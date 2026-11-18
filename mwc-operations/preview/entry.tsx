// Local-only synthetic fixtures. This entry is not included in the SPFx bundle.
import * as React from 'react';
import { createRoot } from 'react-dom/client';
import Operations from '../src/webparts/operations/components/Operations';
import { defaultConfig } from '../src/webparts/operations/data/defaultConfig';
import type { Job, JobNote, OperationsData } from '../src/webparts/operations/data/models';

const permissions = { High: '0', Low: '7' };
const names = ['Northside Library — Reception & Casework', 'Oak Park Medical Center', 'West Loop Office Renovation', 'Cedar Grove Community Center'];
const jobs: Job[] = names.map((name, index) => ({
  Id: index + 1, Job_x0020_Number: `00${127 + index}`, Job_x0020_Name: name,
  Status: ['1 Drafting', '2 Out For Review', '4 Production', '5 Complete'][index],
  FileRef: `${defaultConfig.jobsRoot}/${127 + index}`, FileDirRef: defaultConfig.jobsRoot,
  ContentTypeId: defaultConfig.jobContentTypeId, EffectiveBasePermissions: permissions,
  FileLeafRef: `${127 + index} Job folder`, Quartz: index === 1 ? 'No' : 'Quartz', Tax: 'Tax', In_x002d_Wall: index === 2 ? '' : 'In-Wall Brackets', Street_x0020_Address: '100 Main Street', City: 'Chicago', State: 'IL', Zip: '60601',
  Drafter: 'Ryan M', Install_x0020_Date: '2026-12-08T06:00:00Z', installationDateLocal: '2026-12-08',
  FieldValuesAsText: { Install_x0020_Date: 'Dec 8, 2026' }, Note: 'Coordinate field measurements before releasing casework.',
  'odata.etag': '"1"'
}));
const notes: JobNote[] = [{ Id: 1, JobNumber: '00127', Note: 'Confirm access with the superintendent before the site visit.', Resolution: '', Hide: false, EffectiveBasePermissions: permissions }];
const service: OperationsData = {
  jobs: async (search, completed) => ({ items: jobs.filter(job => (completed || job.Status !== '5 Complete') && (!search || job.Job_x0020_Number === search || job.Job_x0020_Name!.toLowerCase().startsWith(search.toLowerCase()))) }),
  job: async id => { const job = jobs.find(job => job.Id === id); if (!job) throw new Error('Preview job not found.'); return { ...job }; },
  documents: async (_job, folder) => ({ items: folder.endsWith('/Drawings') ? [] : [
    { Id: 30, FileLeafRef: 'Drawings', FileRef: `${folder}/Drawings`, FSObjType: 1 },
    { Id: 31, FileLeafRef: 'Approved shop drawings.pdf', FileRef: `${folder}/Approved shop drawings.pdf`, FSObjType: 0, Modified: '2026-11-16T15:00:00Z' },
    { Id: 32, FileLeafRef: 'Field measurements.xlsx', FileRef: `${folder}/Field measurements.xlsx`, FSObjType: 0, Modified: '2026-11-17T15:00:00Z' }
  ] }),
  fileActions: async (_job, file) => ({ browserUrl: '#preview', downloadUrl: '#preview', previewUrl: file.FileLeafRef.endsWith('.pdf') ? '/sample-preview.pdf' : undefined, appUrl: file.FileLeafRef.endsWith('.xlsx') ? 'ms-excel:ofv|u|https://example.com/preview.xlsx' : undefined }),
  notes: async number => ({ items: notes.filter(note => note.JobNumber === number) }),
  metadata: async () => ({ statuses: ['0 Recurring', '1 Drafting', '2 Out For Review', '2.1 Revise & Resubmit', '3 Need To Measure', '4 Production', '5 Complete'], drafters: ['Ryan M', 'Anthony D', 'Nick K', 'Not Assigned', 'Ryan W'], notesPermissions: permissions }),
  validateAssociation: async () => {},
  saveJob: async (job, draft) => { Object.assign(jobs.find(item => item.Id === job.Id)!, draft, { installationDateLocal: draft.Install_x0020_Date, Install_x0020_Date: draft.Install_x0020_Date ? `${draft.Install_x0020_Date}T06:00:00Z` : undefined }); },
  saveNote: async (job, draft, existing) => { if (existing) Object.assign(notes.find(item => item.Id === existing.Id)!, draft); else notes.push({ Id: notes.length + 1, JobNumber: job.Job_x0020_Number!, ...draft, EffectiveBasePermissions: permissions }); }
};
function Preview(): React.ReactElement {
  const [mode, setMode] = React.useState<'home' | 'workspace'>(new URLSearchParams(location.search).has('jobId') ? 'workspace' : 'home');
  const [key, setKey] = React.useState(0);
  React.useEffect(() => {
    const navigate = (event: MouseEvent): void => {
      const link = (event.target as HTMLElement).closest('a');
      if (!link) return;
      const url = new URL(link.href);
      if (url.pathname.endsWith('Job-Workspace.aspx') || url.pathname.endsWith('Operations-Home.aspx')) {
        event.preventDefault(); history.pushState({}, '', url.search || '?home=1');
        setMode(url.searchParams.has('jobId') ? 'workspace' : 'home'); setKey(value => value + 1);
      } else { event.preventDefault(); window.alert('Preview only: this action opens SharePoint in the deployed web part.'); }
    };
    const back = (): void => { setMode(new URLSearchParams(location.search).has('jobId') ? 'workspace' : 'home'); setKey(value => value + 1); };
    document.addEventListener('click', navigate); window.addEventListener('popstate', back);
    return () => { document.removeEventListener('click', navigate); window.removeEventListener('popstate', back); };
  }, []);
  return <><div style={{ padding: '10px 24px', background: '#f4e7ca', font: '13px Segoe UI' }}>LOCAL PREVIEW · Synthetic sample data · No SharePoint requests or persistent changes</div>
    <Operations key={key} config={defaultConfig} service={service} mode={mode} editingEnabled userDisplayName="Alex — Preview" /></>;
}
createRoot(document.getElementById('app')!).render(<Preview />);
