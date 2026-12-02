import { isMobilePdfPlatform } from '../data/pdfLaunch';
import ChoiceBadge from './ChoiceBadge';
import FileCommands, { type FileMenuTarget } from './FileCommands';
import * as React from 'react';
import type { DocumentItem, FileActions, Job, Metadata, OperationsConfig, OperationsData } from '../data/models';
import { can, documentUrl, safeUrl } from '../data/rules';
import { dateLabel, ErrorMessage, message, PageFooter, usePage, useNarrowLayout } from './common';
import { SessionContext, useDraftProtection, WorkspaceSurface } from './WorkspaceSession';

function EstimateShortcut({ job, file, service }: { job: Job; file: DocumentItem; service: OperationsData }): React.ReactElement {
  const [url, setUrl] = React.useState('');
  const [error, setError] = React.useState('');
  const [retry, setRetry] = React.useState(0);
  React.useEffect(() => {
    let active = true; setUrl(''); setError('');
    service.estimateShortcutUrl(job, file.Id).then(value => { if (active) setUrl(value); }).catch(error => { if (active) setError(message(error)); });
    return () => { active = false; };
  }, [service, job, file.Id, file.Modified, retry]);
  return url ? <a href={url} target="_blank" rel="noreferrer" data-interception="off">{file.FileLeafRef} ↗</a> : <><span>{file.FileLeafRef}</span>{error ? <><ErrorMessage error={error} /><button type="button" onClick={() => setRetry(value => value + 1)}>Retry estimate link</button></> : <span className="subtle" role="status">Verifying estimate link…</span>}</>;
}

export function FileTypeIcon({ file }: { file: DocumentItem }): React.ReactElement {
  const extension = file.FileLeafRef.split('.').pop()?.toLowerCase() || '';
  const type = file.FSObjType === 1 ? 'Folder' : extension === 'pdf' ? 'PDF' : /^(doc|docx|docm|dotx|rtf)$/.test(extension) ? 'Word'
    : /^(xls|xlsx|xlsm|xlsb|csv)$/.test(extension) ? 'Excel' : /^(ppt|pptx|pptm|ppsx)$/.test(extension) ? 'PowerPoint'
      : /^(png|jpe?g|gif|webp|bmp|tiff?|svg|heic)$/.test(extension) ? 'Image' : /^(dwg|dxf|dgn|rvt|rfa|ifc|step|stp)$/.test(extension) ? 'CAD' : 'File';
  return <span className={`fileTypeIcon fileType${type}`} role="img" aria-label={type} title={type}><svg viewBox="0 0 32 36" aria-hidden="true" focusable="false">
    {type === 'Folder' ? <path d="M2 8h11l3 4h14v20H2z" /> : <><path d="M5 2h14l8 8v24H5z" /><path className="fileFold" d="M19 2v9h8" /></>}
  </svg>{type !== 'Folder' && <span aria-hidden="true">{{ Word: 'W', Excel: 'X', PowerPoint: 'P', Image: 'IMG', PDF: 'PDF', CAD: 'CAD', File: 'FILE' }[type]}</span>}</span>;
}

function FilePreview({ job, file, service }: { job: Job; file: DocumentItem; service: OperationsData }): React.ReactElement {
  const narrow = useNarrowLayout();
  const mobilePdf = /\.pdf$/i.test(file.FileLeafRef) && isMobilePdfPlatform(navigator);
  const pdfNarrow = /\.pdf$/i.test(file.FileLeafRef) && narrow;
  const pdfEligible = !narrow && /^Win/i.test(navigator.platform);
  const [actions, setActions] = React.useState<FileActions>();
  const [error, setError] = React.useState('');
  const [viewerFailed, setViewerFailed] = React.useState(false);
  React.useEffect(() => {
    let active = true;
    service.fileActions(job, file).then(result => { if (active) setActions(result); }).catch(error => { if (active) setError(message(error)); });
    return () => { active = false; };
  }, [job, file, service, pdfNarrow]);
  return <><ErrorMessage error={error} />
    {!actions && !error && <p role="status">Preparing file preview…</p>}
    {actions && <>
      <div className="fileActions"><a data-interception="off" href={actions.browserUrl} target="_blank" rel="noreferrer">Open in new tab ↗</a>{mobilePdf && actions.fileUrl && <a data-interception="off" href={actions.fileUrl} target="_blank" rel="noopener noreferrer">Open file</a>}{actions.appUrl && <a data-interception="off" href={actions.appUrl}>Open in app</a>}{actions.pdfAppUrl && pdfEligible && <a data-interception="off" href={actions.pdfAppUrl}>Open in app</a>}</div>
      {actions.pdfAppMessage && !narrow && <p className="muted">{actions.pdfAppMessage}</p>}
      {actions.appUrl && <p className="muted">Open in app requires a compatible Office app. If it does not open, use Open in new tab.</p>}
      {!viewerFailed && actions.imageUrl ? <img className="imagePreview" src={actions.imageUrl} alt={file.FileLeafRef} onError={() => setViewerFailed(true)} />
        : !viewerFailed && actions.previewUrl ? <iframe className="fileFrame" title={`Read-only preview of ${file.FileLeafRef}`} src={actions.previewUrl} onError={() => setViewerFailed(true)} />
        : <div className="notice"><p>An embedded preview is unavailable for this file. Use Open in new tab to view it.</p><p>{viewerFailed ? 'The preview could not be displayed here. A working new-tab viewer may still be restricted from embedding by the browser or SharePoint.' : actions.previewMessage || 'SharePoint did not provide a supported embedded viewer.'}</p></div>}
      {(actions.previewUrl || actions.imageUrl) && !viewerFailed && <button className="textButton" type="button" onClick={() => setViewerFailed(true)}>Preview not displaying? Show alternatives</button>}
    </>}
  </>;
}
export default function FileBrowser({ job, config, service, readonly, metadata }: { job: Job; config: OperationsConfig; service: OperationsData; readonly: boolean; metadata?: Metadata }): React.ReactElement {
  const [menu, setMenu] = React.useState<FileMenuTarget>();
  const dismissMenu = React.useCallback((): void => setMenu(undefined), []);
  const [announcement, setAnnouncement] = React.useState('');
  const [recycled, setRecycled] = React.useState(false);
  const recycleBinUrl = safeUrl(`${config.siteUrl}/_layouts/15/RecycleBin.aspx`, config.siteUrl);
  const filesHeading = React.useRef<HTMLHeadingElement>(null);
  const actionsButtons = React.useRef<Record<number, HTMLButtonElement | null>>({});
  const restoreFile = React.useRef<number>();
  const [folder, setFolder] = React.useState(job.FileRef);
  const [selected, setSelected] = React.useState<DocumentItem>();
  const [editing, setEditing] = React.useState<DocumentItem>();
  const [draft, setDraft] = React.useState('');
  const [saving, setSaving] = React.useState(false);
  const [saveError, setSaveError] = React.useState('');
  const [pending, setPending] = React.useState<() => void>();
  const session = React.useContext(SessionContext);
  const editor = React.useRef<HTMLSelectElement>(null);
  const editButtons = React.useRef<Record<number, HTMLButtonElement | null>>({});
  const returnFocus = React.useRef<number>();
  const dirty = !!editing && draft !== (editing.Document_x0020_Type || '');
  useDraftProtection(dirty, saving);
  React.useEffect(() => { if (editing) editor.current?.focus(); }, [editing]);
  React.useLayoutEffect(() => {
    if (!editing && returnFocus.current !== undefined) {
      editButtons.current[returnFocus.current]?.focus({ preventScroll: true }); returnFocus.current = undefined;
    }
  }, [editing]);
  const jobRef = React.useRef(job);
  jobRef.current = job;
  const loader = React.useCallback((next?: string) => service.documents(jobRef.current, folder, next), [service, folder]);
  const page = usePage(loader);
  const navigate = (action: () => void): void => {
    if (saving) return;
    if (dirty) setPending(() => action);
    else { setEditing(undefined); setSaveError(''); action(); }
  };
  const save = async (): Promise<void> => {
    if (!editing || readonly || saving) return;
    setSaving(true); setSaveError('');
    try {
      const updated = await service.saveDocumentType(job, editing, draft);
      page.update(updated); returnFocus.current = editing.Id; setEditing(undefined); setPending(undefined); session?.saved();
    } catch (error) { setSaveError(message(error)); }
    finally { setSaving(false); }
  };
  React.useLayoutEffect(() => {
    if (restoreFile.current !== undefined && !page.loading) {
      (actionsButtons.current[restoreFile.current] || filesHeading.current)?.focus({ preventScroll: true });
      restoreFile.current = undefined;
    }
  }, [page.items, page.loading]);
  const openMenu = (file: DocumentItem, opener: HTMLElement, x?: number, y?: number): void => {
    if (file.FSObjType !== 0) return;
    navigate(() => { const box = opener.getBoundingClientRect(); setMenu({ file, opener, x: x ?? box.left, y: y ?? box.bottom }); });
  };
  const segments = folder.slice(job.FileRef.length).split('/').filter(Boolean);
  const crumbs = [{ label: 'Job Documents', path: job.FileRef }, ...segments.map((label, index) => ({ label, path: `${job.FileRef}/${segments.slice(0, index + 1).join('/')}` }))];
  return <section className="panel" aria-labelledby="filesHeading"><div className="sectionHeading"><div><span className="eyebrow">JOB FILES</span><h2 id="filesHeading" ref={filesHeading} tabIndex={-1}>Documents</h2></div><a href={documentUrl(job.FileRef, config.siteUrl)} target="_blank" rel="noreferrer">Open Document Set in SharePoint ↗</a></div>
    <nav className="breadcrumbs" aria-label="Job documents path"><ol>{crumbs.map((crumb, index) => <li key={crumb.path}>
      {index > 0 && <span className="separator" aria-hidden="true">&gt;</span>}{index === crumbs.length - 1 ? <span aria-current="page">{crumb.label}</span> : <button type="button" className="textButton" disabled={saving} onClick={() => navigate(() => setFolder(crumb.path))}>{crumb.label}</button>}
    </li>)}</ol></nav>
    {announcement && <div className="fileSuccess" role="status"><span>{announcement}</span>{recycled && <a href={recycleBinUrl} target="_blank" rel="noreferrer" data-interception="off">Open Recycle Bin</a>}<button type="button" aria-label="Dismiss file notification" onClick={() => setAnnouncement('')}>Dismiss</button></div>}
    {pending && <div className="notice" role="group" aria-label="Unsaved Document Type"><p>Save your Document Type using Save below, or discard it before continuing.</p><button type="button" onClick={() => { setPending(undefined); editor.current?.focus(); }}>Keep editing</button><button type="button" onClick={() => { setEditing(undefined); setSaveError(''); setPending(undefined); pending(); }}>Discard changes</button></div>}
    <div className="tableScroll" tabIndex={0} aria-label="Job documents"><table><caption className="srOnly">Files and folders in this job</caption><thead><tr><th scope="col">Type</th><th scope="col">Name</th><th scope="col">Document Type</th><th scope="col">Modified</th><th scope="col">Actions</th></tr></thead><tbody>{page.items.map(file => <tr key={file.Id} onContextMenu={event => {
      if (file.FSObjType === 0) { event.preventDefault(); openMenu(file, actionsButtons.current[file.Id] || event.currentTarget, event.clientX, event.clientY); }
    }} onKeyDown={event => {
      if (file.FSObjType === 0 && (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10'))) {
        event.preventDefault(); event.stopPropagation(); openMenu(file, actionsButtons.current[file.Id] || event.currentTarget);
      }
    }}>
      <td><FileTypeIcon file={file} /></td>
      <td>{file.FSObjType === 1 ? <button type="button" className="textButton" disabled={saving} onClick={() => navigate(() => { if (file.FileRef.startsWith(`${job.FileRef}/`)) setFolder(file.FileRef); })}>{file.FileLeafRef} →</button> : file.FileLeafRef === 'Estimate.url' ? <EstimateShortcut job={job} file={file} service={service} /> : <button type="button" className="textButton" disabled={saving} onClick={() => navigate(() => setSelected(file))}>{file.FileLeafRef}</button>}</td>
      <td>{file.FSObjType !== 0 ? '—' : editing?.Id === file.Id ? <div className="classificationEditor">
        <label className="srOnly" htmlFor={`documentType-${file.Id}`}>Document Type for {file.FileLeafRef}</label>
        <select ref={editor} id={`documentType-${file.Id}`} value={draft} disabled={readonly || saving} onChange={event => setDraft(event.target.value)}>
          <option value="" disabled={metadata?.documentType.required}>Not set</option>
          {draft && !metadata?.documentType.choices.includes(draft) && <option value={draft}>{draft} (existing value)</option>}
          {metadata?.documentType.choices.map(choice => <option key={choice} value={choice}>{choice}</option>)}
        </select>
        <div className="actions"><button type="button" disabled={readonly || saving || !dirty} onClick={() => save().catch(() => undefined)}>{saving ? 'Saving Document Type…' : 'Save'}</button><button type="button" disabled={saving} onClick={() => { returnFocus.current = editing.Id; setEditing(undefined); setSaveError(''); setPending(undefined); }}>Cancel</button></div>
        {readonly && <p className="muted">Your draft is kept. Custom editing requires a supported desktop device and enabled desktop editing.</p>}<ErrorMessage error={saveError} />
      </div> : !readonly && metadata && !metadata.documentType.readOnly && can(file.EffectiveBasePermissions, 4) ? <button ref={element => { editButtons.current[file.Id] = element; }} className="textButton" type="button" disabled={saving} aria-label={`Edit Document Type for ${file.FileLeafRef}`} onClick={() => navigate(() => { setEditing(file); setDraft(file.Document_x0020_Type || ''); })}><ChoiceBadge kind="document" value={file.Document_x0020_Type} /></button> : <ChoiceBadge kind="document" value={file.Document_x0020_Type} />}</td>
      <td>{file.Modified ? dateLabel(file.Modified) : '—'}</td>
      <td>{file.FSObjType === 0 && <button ref={element => { actionsButtons.current[file.Id] = element; }} type="button" disabled={saving} aria-haspopup="menu" aria-expanded={menu?.file.Id === file.Id} aria-label={`File actions for ${file.FileLeafRef}`} onClick={event => openMenu(file, event.currentTarget)}>Actions</button>}</td>
    </tr>)}</tbody></table></div>
    {!page.loading && !page.error && !page.items.length && <p className="empty">No files or folders here.</p>}<PageFooter {...page} />
    <FileCommands target={menu} dismiss={dismissMenu} job={job} service={service} readonly={readonly} recycleBinUrl={recycleBinUrl} completed={(text, id, updated, wasRecycled) => {
      restoreFile.current = id;
      setAnnouncement(text); setRecycled(!!wasRecycled); if (updated) page.update(updated); else page.reload(); session?.saved();
    }} />
    <WorkspaceSurface open={!!selected} title={`Preview: ${selected?.FileLeafRef || 'File'}`} onClose={() => setSelected(undefined)}>{selected && <FilePreview key={selected.Id} job={job} file={selected} service={service} />}</WorkspaceSurface>
  </section>;
}
