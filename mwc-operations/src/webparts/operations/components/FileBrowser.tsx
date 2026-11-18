import * as React from 'react';
import type { Job, OperationsConfig, OperationsData } from '../data/models';
import { documentUrl } from '../data/rules';
import { dateLabel, PageFooter, usePage } from './common';
export default function FileBrowser({ job, config, service }: { job: Job; config: OperationsConfig; service: OperationsData }): React.ReactElement {
  const [folder, setFolder] = React.useState(job.FileRef);
  const loader = React.useCallback((next?: string) => service.documents(folder, next), [service, folder]);
  const page = usePage(loader);
  const relative = folder.slice(job.FileRef.length);
  return <section className="panel" aria-labelledby="filesHeading"><div className="sectionHeading"><div><span className="eyebrow">JOB FILES</span><h2 id="filesHeading">Documents</h2></div><a href={documentUrl(job.FileRef, config.siteUrl)} target="_blank" rel="noreferrer">Open Document Set in SharePoint ↗</a></div>
    <div className="folderBar"><strong>{relative || 'All top-level job files'}</strong>{relative && <button type="button" onClick={() => setFolder(folder.slice(0, folder.lastIndexOf('/')))}>Up one folder</button>}</div>
    <div className="tableScroll" tabIndex={0} aria-label="Job documents"><table><caption className="srOnly">Files and folders in this job</caption><thead><tr><th scope="col">Name</th><th scope="col">Type</th><th scope="col">Modified</th></tr></thead><tbody>{page.items.map(file => <tr key={file.Id}><td>{file.FSObjType === 1 ? <button type="button" className="textButton" onClick={() => { if (file.FileRef.startsWith(`${job.FileRef}/`)) setFolder(file.FileRef); }}>{file.FileLeafRef} →</button> : <a href={documentUrl(file.FileRef, config.siteUrl)} target="_blank" rel="noreferrer">{file.FileLeafRef} ↗</a>}</td><td>{file.FSObjType === 1 ? 'Folder' : 'File'}</td><td>{file.Modified ? dateLabel(file.Modified) : '—'}</td></tr>)}</tbody></table></div>
    {!page.loading && !page.error && !page.items.length && <p className="empty">No files or folders here.</p>}<PageFooter {...page} />
  </section>;
}
