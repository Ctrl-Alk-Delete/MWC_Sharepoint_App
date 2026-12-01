import * as React from 'react';
import type { DocumentItem, Job, OperationsData, RecycleResult } from '../data/models';
import { can, renamedFileName, splitFileName } from '../data/rules';
import { ErrorMessage, message } from './common';
import { useDraftProtection, WorkspaceSurface } from './WorkspaceSession';
import FileShare from './FileShare';

export interface FileMenuTarget { file: DocumentItem; x: number; y: number; opener: HTMLElement; }
function CommandIcon({ action }: { action: 'rename' | 'delete' | 'share' }): React.ReactElement {
  return <svg className="fileCommandIcon" viewBox="0 0 24 24" aria-hidden="true" focusable="false">
    <path d={action === 'rename' ? 'm5 15 10-10 4 4L9 19H5v-4m8-8 4 4' : action === 'share' ? 'M12 16V3m-5 5 5-5 5 5M5 13v8h14v-8' : 'M4 6h16M9 6V3h6v3M6 6l1 15h10l1-15M10 10v7m4-7v7'} />
  </svg>;
}
export default function FileCommands({ target, dismiss, job, service, readonly, completed, recycleBinUrl }: {
  target?: FileMenuTarget; dismiss: () => void; job: Job; service: OperationsData; readonly: boolean; completed: (text: string, id: number, updated?: DocumentItem, recycled?: boolean) => void; recycleBinUrl: string;
}): React.ReactElement {
  const [operation, setOperation] = React.useState<{ file: DocumentItem; kind: 'rename' | 'delete' | 'share'; opener: HTMLElement }>();
  const [draft, setDraft] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const [recycling, setRecycling] = React.useState<RecycleResult>();
  const submitting = React.useRef(false);
  const recycleSubmitted = React.useRef(false);
  const releaseSubmission = (): void => { submitting.current = false; setBusy(false); };
  const resetRecycleSubmission = (): void => { recycleSubmitted.current = false; };
  const [confirmDiscard, setConfirmDiscard] = React.useState(false);
  const menu = React.useRef<HTMLDivElement>(null);
  const input = React.useRef<HTMLInputElement>(null);
  const restoreOpener = React.useRef<HTMLElement>();
  React.useEffect(() => {
    if (operation || !restoreOpener.current) return;
    const opener = restoreOpener.current;
    const timer = window.setTimeout(() => { if (opener.isConnected) opener.focus({ preventScroll: true }); }, 0);
    return () => window.clearTimeout(timer);
  }, [operation]);
  const dirty = operation?.kind === 'rename' && draft !== splitFileName(operation.file.FileLeafRef).base;
  useDraftProtection(!!dirty, busy);
  const closeMenu = React.useCallback((): void => { dismiss(); target?.opener.focus({ preventScroll: true }); }, [dismiss, target]);
  React.useLayoutEffect(() => {
    if (!target || !menu.current) return;
    const box = menu.current.getBoundingClientRect();
    menu.current.style.left = `${Math.max(8, Math.min(target.x, window.innerWidth - box.width - 8))}px`;
    menu.current.style.top = `${Math.max(8, Math.min(target.y, window.innerHeight - box.height - 8))}px`;
    menu.current.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus();
    if (!menu.current.querySelector('button:not(:disabled)')) menu.current.focus();
  }, [target]);
  React.useEffect(() => {
    if (!target) return;
    const outside = (event: Event): void => { if (!menu.current?.contains(event.target as Node)) closeMenu(); };
    const hide = (): void => closeMenu();
    document.addEventListener('pointerdown', outside);
    window.addEventListener('resize', hide); window.addEventListener('scroll', hide, true);
    return () => { document.removeEventListener('pointerdown', outside); window.removeEventListener('resize', hide); window.removeEventListener('scroll', hide, true); };
  }, [target, closeMenu]);
  React.useEffect(() => { if (operation?.kind === 'rename') input.current?.focus(); }, [operation, confirmDiscard]);
  const finish = (): void => {
    if (busy || submitting.current) return;
    const opener = operation?.opener; restoreOpener.current = opener; setOperation(undefined); setError(''); setConfirmDiscard(false);
    if (opener?.isConnected) opener.focus({ preventScroll: true });
  };
  const close = (): void => { if (!busy && !submitting.current) { if (dirty) setConfirmDiscard(true); else finish(); } };
  const run = async (): Promise<void> => {
    if (!operation || operation.kind === 'share' || readonly || busy || submitting.current || (operation.kind === 'delete' && recycleSubmitted.current)) return;
    setError('');
    if (operation.kind === 'rename') {
      try { renamedFileName(operation.file.FileLeafRef, draft); } catch (error) { setError(message(error)); return; }
    }
    submitting.current = true; setBusy(true);
    try {
      let updated: DocumentItem | undefined;
      if (operation.kind === 'rename') updated = await service.renameFile(job, operation.file, draft);
      else {
        recycleSubmitted.current = true;
        const result = await service.recycleFile(job, operation.file);
        setRecycling(result);
        if (result.state !== 'verified') return;
      }
      setOperation(undefined); setConfirmDiscard(false);
      completed(operation.kind === 'rename' ? `File renamed to ${updated?.FileLeafRef || operation.file.FileLeafRef}.` : `${operation.file.FileLeafRef} moved to the SharePoint Recycle Bin.`, operation.file.Id, updated, operation.kind === 'delete');
    } catch (error) { resetRecycleSubmission(); setError(message(error)); }
    finally { releaseSubmission(); }
  };
  const check = async (): Promise<void> => {
    if (!operation || recycling?.state !== 'pending' || submitting.current) return;
    submitting.current = true; setBusy(true); setError('');
    try {
      const result = await service.verifyRecycledFile(job, operation.file, recycling.recycleBinId);
      setRecycling(result);
      if (result.state === 'verified') {
        setOperation(undefined);
        completed(`${operation.file.FileLeafRef} moved to the SharePoint Recycle Bin.`, operation.file.Id, undefined, true);
      }
    } catch (error) { setError(message(error)); }
    finally { releaseSubmission(); }
  };
  const start = (kind: 'rename' | 'delete' | 'share'): void => {
    if (!target || (readonly && kind !== 'share')) return;
    setRecycling(undefined); resetRecycleSubmission();
    setOperation({ file: target.file, kind, opener: target.opener }); setDraft(splitFileName(target.file.FileLeafRef).base);
    setError(''); setConfirmDiscard(false); dismiss();
  };
  return <>
    {target && <div ref={menu} role="menu" aria-label={`Actions for ${target.file.FileLeafRef}`} tabIndex={-1} className="fileContextMenu" onKeyDown={event => {
      if (event.key === 'Escape' || event.key === 'Tab') { event.preventDefault(); event.stopPropagation(); closeMenu(); }
      if (['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) {
        event.preventDefault(); const items = Array.from(menu.current?.querySelectorAll<HTMLButtonElement>('button:not(:disabled)') || []);
        const current = items.indexOf(document.activeElement as HTMLButtonElement);
        const index = event.key === 'Home' ? 0 : event.key === 'End' ? items.length - 1 : (current + (event.key === 'ArrowUp' ? -1 : 1) + items.length) % items.length;
        items[index]?.focus();
      }
    }}>
      <button type="button" role="menuitem" disabled={readonly || !can(target.file.EffectiveBasePermissions, 4)} onClick={() => start('rename')}><CommandIcon action="rename" /><span>Rename</span></button>
      <button type="button" role="menuitem" disabled={readonly || !can(target.file.EffectiveBasePermissions, 8)} onClick={() => start('delete')}><CommandIcon action="delete" /><span>Delete</span></button>
      <button type="button" role="menuitem" onClick={() => start('share')}><CommandIcon action="share" /><span>Share</span></button>
    </div>}
    <WorkspaceSurface open={!!operation} popupClassName={operation?.kind === 'share' ? 'fileActionDialog fileShareDialog' : 'fileActionDialog'} title={operation?.kind === 'share' ? 'Share file' : operation?.kind === 'rename' ? 'Rename file' : 'Delete file'} onClose={close} busy={busy}>
      {operation?.kind === 'share' && <FileShare job={job} file={operation.file} service={service} onClose={finish} />}
      {operation && operation.kind !== 'share' && <form className="editForm" onSubmit={event => { event.preventDefault(); run().catch(() => undefined); }}>
        {recycling && recycling.state !== 'verified' ? <div className="notice" role="status"><p>{recycling.state === 'pending' ? 'Recycling returned a receipt, but recovery has not been verified.' : 'The outcome is unknown; check SharePoint before trying again.'}</p><ErrorMessage error={error} /><div className="actions">{recycling.state === 'pending' && <button type="button" disabled={busy} onClick={() => check().catch(() => undefined)}>{busy ? 'Checking…' : 'Check again'}</button>}<a href={recycleBinUrl} target="_blank" rel="noreferrer" data-interception="off">Open Recycle Bin</a><button type="button" disabled={busy} onClick={close}>Back to job</button></div></div> : confirmDiscard ? <div className="notice"><p>Discard the filename change?</p><button type="button" onClick={() => { setConfirmDiscard(false); input.current?.focus(); }}>Keep editing</button><button type="button" onClick={finish}>Discard changes</button></div> : <>
          <p className="preserve">{operation.file.FileLeafRef}</p>
          {operation.kind === 'rename' ? <fieldset disabled={readonly || busy}><label>Filename<input ref={input} value={draft} maxLength={255} onChange={event => setDraft(event.target.value)} /></label><p>Extension: {splitFileName(operation.file.FileLeafRef).extension || 'None'} (kept unchanged)</p></fieldset> : <p>Move this file to the SharePoint recycle bin? It can be recovered there.</p>}
          <ErrorMessage error={error} />
          {readonly && <p>Your draft is kept. Custom editing requires a supported desktop device and enabled desktop editing.</p>}
          <div className="actions">{!readonly && <button type="submit" className="primary" disabled={busy || (operation.kind === 'rename' && !dirty)}>{busy ? 'Saving…' : operation.kind === 'rename' ? 'Save filename' : 'Move to Recycle Bin'}</button>}<button type="button" disabled={busy} onClick={close}>Cancel</button></div>
        </>}
      </form>}
    </WorkspaceSurface>
  </>;
}
