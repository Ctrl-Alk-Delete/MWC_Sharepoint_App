import * as React from 'react';
import type { IOperationsProps } from './IOperationsProps';
import type { Job, Metadata } from '../data/models';
import { safeUrl, workflowUrl, workspaceUrl } from '../data/rules';
import { ErrorMessage, message } from './common';
import FileBrowser from './FileBrowser';
import NotesPanel from './NotesPanel';
import JobHeader from './JobHeader';
import { SessionContext, useWorkspaceGuard, type DraftProtection, type WorkspaceController } from './WorkspaceSession';

interface Surface { owner: string; title: string; back: () => void; opener: HTMLElement; scroll: number; }
export interface WorkspaceProps extends IOperationsProps {
  jobId: number; readonly: boolean; embedded?: boolean;
  controllerRef?: React.MutableRefObject<WorkspaceController | undefined>;
  onClose?: () => void; onSaved?: () => void; onProtectionChange?: (state: DraftProtection) => void;
}
export default function Workspace(props: WorkspaceProps): React.ReactElement {
  const { service, config, readonly, jobId: id, embedded = false, controllerRef, onClose, onSaved, onProtectionChange } = props;
  const [job, setJob] = React.useState<Job>();
  const [error, setError] = React.useState('');
  const [metadata, setMetadata] = React.useState<Metadata>();
  const [metadataError, setMetadataError] = React.useState('');
  const [associationError, setAssociationError] = React.useState('');
  const [associationReady, setAssociationReady] = React.useState(false);
  const [revision, setRevision] = React.useState(0);
  const [surface, setSurface] = React.useState<Surface>();
  const [target, setTarget] = React.useState<HTMLDivElement | null>(null);
  const root = React.useRef<HTMLDivElement>(null);
  const surfaceHeading = React.useRef<HTMLHeadingElement>(null);
  const confirmationHeading = React.useRef<HTMLHeadingElement>(null);
  const guard = useWorkspaceGuard();
  const activate = React.useCallback((owner: string, title: string, back: () => void): void => {
    setSurface({ owner, title, back, opener: document.activeElement as HTMLElement, scroll: root.current?.closest('dialog')?.scrollTop || 0 });
  }, []);
  const deactivate = React.useCallback((owner: string): void => setSurface(value => value?.owner === owner ? undefined : value), []);
  const saved = React.useCallback((): void => onSaved?.(), [onSaved]);
  const session = React.useMemo(() => ({ embedded, target: target || undefined, activate, deactivate, report: guard.report, saved }), [embedded, target, activate, deactivate, guard.report, saved]);
  React.useLayoutEffect(() => {
    if (controllerRef) controllerRef.current = { leave: guard.leave, escape: () => {
      if (guard.pending) guard.keep();
      else if (surface && !guard.protection.busy) surface.back();
      else if (onClose) guard.leave(onClose);
    } };
  });
  React.useLayoutEffect(() => onProtectionChange?.(guard.protection), [onProtectionChange, guard.protection.dirty, guard.protection.busy]);
  React.useEffect(() => () => {
    if (controllerRef) controllerRef.current = undefined;
    onProtectionChange?.({ dirty: false, busy: false });
  }, [controllerRef, onProtectionChange]);
  React.useEffect(() => {
    if (!surface) return;
    const dialog = root.current?.closest('dialog');
    if (dialog) dialog.scrollTop = 0;
    surfaceHeading.current?.focus();
    return () => {
      if (surface.opener?.isConnected) surface.opener.focus({ preventScroll: true });
      else root.current?.querySelector<HTMLElement>('.jobHeader h1')?.focus({ preventScroll: true });
      if (dialog) dialog.scrollTop = surface.scroll;
    };
  }, [surface]);
  React.useEffect(() => {
    if (!guard.pending) return;
    const opener = guard.returnFocus.current;
    confirmationHeading.current?.focus();
    return () => { if (opener?.isConnected) opener.focus({ preventScroll: true }); };
  }, [guard.pending, guard.returnFocus]);
  React.useEffect(() => {
    let active = true;
    setJob(undefined); setError(''); setMetadata(undefined); setMetadataError('');
    service.job(id).then(value => { if (active) setJob(value); }).catch(error => { if (active) setError(message(error)); });
    service.metadata().then(value => { if (active) setMetadata(value); }).catch(error => { if (active) setMetadataError(`Editing setup unavailable: ${message(error)}`); });
    return () => { active = false; };
  }, [service, id, revision]);
  React.useEffect(() => {
    let active = true;
    setAssociationReady(false); setAssociationError('');
    if (job) service.validateAssociation(job).then(() => { if (active) setAssociationReady(true); })
      .catch(error => { if (active) setAssociationError(message(error)); });
    return () => { active = false; };
  }, [job, service]);
  const protectLink = (event: React.MouseEvent): void => {
    if (event.defaultPrevented || event.button !== 0 || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey || (!guard.protection.dirty && !guard.protection.busy)) return;
    const link = (event.target as Element).closest('a');
    if (!link || (link.target && link.target !== '_self') || link.hasAttribute('download') || !/^https?:/.test(link.href)) return;
    event.preventDefault(); guard.leave(() => window.location.assign(link.href));
  };
  return <SessionContext.Provider value={session}><div ref={root} className="workspaceContent" onClickCapture={protectLink}>
    {embedded ? <div className="workspaceToolbar"><span>Job information, files, and notes</span>{Number.isSafeInteger(id) && id > 0 && <a data-interception="off" href={workspaceUrl(config, id)} target="_blank" rel="noreferrer">Open full page workspace ↗</a>}</div>
      : <a className="backLink" href={safeUrl(config.homePageUrl, config.siteUrl)}>← Back to Operations Home</a>}
    {guard.busyNotice && guard.protection.busy && <p role="status" className="notice">A save is in progress. Please wait before leaving this workspace.</p>}
    {guard.pending && <section className="discardConfirmation" aria-labelledby="discardHeading"><h2 id="discardHeading" ref={confirmationHeading} tabIndex={-1}>Unsaved changes</h2><p>You have unsaved job, note, Document Type, or filename changes. Keep editing, or discard them and continue?</p><div className="actions"><button type="button" className="primary" onClick={guard.keep}>Keep editing</button><button type="button" onClick={guard.discard}>Discard changes</button></div></section>}
    <section hidden={!surface || !!guard.pending} className="workspaceSurface"><div className="sectionHeading"><button type="button" disabled={guard.protection.busy} onClick={() => surface?.back()}>← Back to job</button><h2 ref={surfaceHeading} tabIndex={-1}>{surface?.title}</h2></div><div ref={setTarget} /></section>
    <div hidden={!!surface || !!guard.pending}>
      {error && <><ErrorMessage error={error} /><button type="button" onClick={() => setRevision(value => value + 1)}>Retry loading job</button></>}
      {!job && !error && <p role="status">Loading job workspace…</p>}
      {job && <><JobHeader {...props} job={job} metadata={metadata} metadataError={metadataError} refreshed={setJob} />
        <FileBrowser key={job.Id} job={job} service={service} config={config} readonly={readonly} metadata={metadata} />
        <NotesPanel job={job} service={service} config={config} readonly={readonly} metadata={metadata} associationError={associationError} associationReady={associationReady} />
        <section className="panel"><h2>Related Workflows</h2><p>Open existing SharePoint views for this job.</p><nav className="referenceLinks" aria-label="Job-related workflows">{config.workflowLinks.filter(link => link.jobField).map(link => job.Job_x0020_Number ? <a key={link.key} href={workflowUrl(link.url, config.siteUrl, job.Job_x0020_Number, link.jobField)}>{link.label} ↗</a> : <span key={link.key}>{link.label} — Job Number required</span>)}</nav></section>
      </>}
    </div>
  </div></SessionContext.Provider>;
}
