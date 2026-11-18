import * as React from 'react';
import type { DocumentItem, FileActions, Job, OperationsConfig, OperationsData } from '../data/models';
import { documentUrl } from '../data/rules';
import { dateLabel, ErrorMessage, message, PageFooter, usePage } from './common';
import Modal from './Modal';

function FilePreview({ job, file, service }: { job: Job; file: DocumentItem; service: OperationsData }): React.ReactElement {
  const [actions, setActions] = React.useState<FileActions>();
  const [error, setError] = React.useState('');
  const [viewerFailed, setViewerFailed] = React.useState(false);
  React.useEffect(() => {
    let active = true;
    service.fileActions(job, file).then(result => { if (active) setActions(result); }).catch(error => { if (active) setError(message(error)); });
    return () => { active = false; };
  }, [job, file, service]);
  return <><ErrorMessage error={error} />
    {!actions && !error && <p role="status">Preparing file preview…</p>}
    {actions && <>
      <div className="fileActions"><a href={actions.browserUrl} target="_blank" rel="noreferrer">Open in new tab ↗</a><a href={actions.downloadUrl}>Download</a>{actions.appUrl && <a href={actions.appUrl}>Open in app</a>}</div>
      {actions.appUrl && <p className="muted">Open in app requires a compatible Office app. If it does not open, use Open in new tab.</p>}
      {!viewerFailed && actions.imageUrl ? <img className="imagePreview" src={actions.imageUrl} alt={file.FileLeafRef} onError={() => setViewerFailed(true)} />
        : !viewerFailed && actions.previewUrl ? <iframe className="fileFrame" title={`Read-only preview of ${file.FileLeafRef}`} src={actions.previewUrl} onError={() => setViewerFailed(true)} />
        : <p className="notice">An embedded preview is unavailable for this file. Use Open in new tab for the SharePoint viewing experience, or choose Download.</p>}
      {(actions.previewUrl || actions.imageUrl) && !viewerFailed && <button className="textButton" type="button" onClick={() => setViewerFailed(true)}>Preview not displaying? Show alternatives</button>}
    </>}
  </>;
}
export default function FileBrowser({ job, config, service }: { job: Job; config: OperationsConfig; service: OperationsData }): React.ReactElement {
  const [folder, setFolder] = React.useState(job.FileRef);
  const [selected, setSelected] = React.useState<DocumentItem>();
  const loader = React.useCallback((next?: string) => service.documents(job, folder, next), [service, job, folder]);
  const page = usePage(loader);
  const segments = folder.slice(job.FileRef.length).split('/').filter(Boolean);
  const crumbs = [{ label: 'Job Documents', path: job.FileRef }, ...segments.map((label, index) => ({ label, path: `${job.FileRef}/${segments.slice(0, index + 1).join('/')}` }))];
  return <section className="panel" aria-labelledby="filesHeading"><div className="sectionHeading"><div><span className="eyebrow">JOB FILES</span><h2 id="filesHeading">Documents</h2></div><a href={documentUrl(job.FileRef, config.siteUrl)} target="_blank" rel="noreferrer">Open Document Set in SharePoint ↗</a></div>
    <nav className="breadcrumbs" aria-label="Job documents path"><ol>{crumbs.map((crumb, index) => <li key={crumb.path}>
      {index > 0 && <span className="separator" aria-hidden="true">&gt;</span>}{index === crumbs.length - 1 ? <span aria-current="page">{crumb.label}</span> : <button type="button" className="textButton" onClick={() => setFolder(crumb.path)}>{crumb.label}</button>}
    </li>)}</ol></nav>
    <div className="tableScroll" tabIndex={0} aria-label="Job documents"><table><caption className="srOnly">Files and folders in this job</caption><thead><tr><th scope="col">Name</th><th scope="col">Type</th><th scope="col">Modified</th><th scope="col">Actions</th></tr></thead><tbody>{page.items.map(file => <tr key={file.Id}>
      <td>{file.FSObjType === 1 ? <button type="button" className="textButton" onClick={() => { if (file.FileRef.startsWith(`${job.FileRef}/`)) setFolder(file.FileRef); }}>{file.FileLeafRef} →</button> : <button type="button" className="textButton" onClick={() => setSelected(file)}>{file.FileLeafRef}</button>}</td>
      <td>{file.FSObjType === 1 ? 'Folder' : 'File'}</td><td>{file.Modified ? dateLabel(file.Modified) : '—'}</td>
      <td>{file.FSObjType === 0 && <button type="button" aria-label={`File actions for ${file.FileLeafRef}`} onClick={() => setSelected(file)}>Actions</button>}</td>
    </tr>)}</tbody></table></div>
    {!page.loading && !page.error && !page.items.length && <p className="empty">No files or folders here.</p>}<PageFooter {...page} />
    <Modal open={!!selected} title={`Preview: ${selected?.FileLeafRef || 'File'}`} onClose={() => setSelected(undefined)}>{selected && <FilePreview key={selected.Id} job={job} file={selected} service={service} />}</Modal>
  </section>;
}
