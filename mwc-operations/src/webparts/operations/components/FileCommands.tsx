import * as React from 'react';
import type { DocumentItem, Job, OperationsData } from '../data/models';
import { can, renamedFileName, splitFileName } from '../data/rules';
import { ErrorMessage, message } from './common';
import { useDraftProtection, WorkspaceSurface } from './WorkspaceSession';

export interface FileMenuTarget { file: DocumentItem; x: number; y: number; opener: HTMLElement; }
export default function FileCommands({ target, dismiss, job, service, readonly, completed }: {
  target?: FileMenuTarget; dismiss: () => void; job: Job; service: OperationsData; readonly: boolean; completed: (text: string, id: number) => void;
}): React.ReactElement {
  const [operation, setOperation] = React.useState<{ file: DocumentItem; kind: 'rename' | 'delete'; opener: HTMLElement }>();
  const [draft, setDraft] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const [confirmDiscard, setConfirmDiscard] = React.useState(false);
  const menu = React.useRef<HTMLDivElement>(null);
  const input = React.useRef<HTMLInputElement>(null);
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
    if (busy) return;
    const opener = operation?.opener; setOperation(undefined); setError(''); setConfirmDiscard(false);
    if (opener?.isConnected) opener.focus({ preventScroll: true });
  };
  const close = (): void => { if (!busy) { if (dirty) setConfirmDiscard(true); else finish(); } };
  const run = async (): Promise<void> => {
    if (!operation || readonly || busy) return;
    setError('');
    if (operation.kind === 'rename') {
      try { renamedFileName(operation.file.FileLeafRef, draft); } catch (error) { setError(message(error)); return; }
    }
    setBusy(true);
    try {
      if (operation.kind === 'rename') await service.renameFile(job, operation.file, draft);
      else await service.recycleFile(job, operation.file);
      setOperation(undefined); setConfirmDiscard(false);
      completed(operation.kind === 'rename' ? 'File renamed.' : 'File moved to the SharePoint recycle bin.', operation.file.Id);
    } catch (error) { setError(`${message(error)} Check the current folder before retrying if the request was interrupted.`); }
    finally { setBusy(false); }
  };
  const start = (kind: 'rename' | 'delete'): void => {
    if (!target || readonly) return;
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
      <button type="button" role="menuitem" disabled={readonly || !can(target.file.EffectiveBasePermissions, 4)} onClick={() => start('rename')}>Rename</button>
      <button type="button" role="menuitem" disabled={readonly || !can(target.file.EffectiveBasePermissions, 8)} onClick={() => start('delete')}>Delete</button>
    </div>}
    <WorkspaceSurface open={!!operation} title={operation?.kind === 'rename' ? 'Rename file' : 'Delete file'} onClose={close} busy={busy}>
      {operation && <form className="editForm" onSubmit={event => { event.preventDefault(); run().catch(() => undefined); }}>
        {confirmDiscard ? <div className="notice"><p>Discard the filename change?</p><button type="button" onClick={() => { setConfirmDiscard(false); input.current?.focus(); }}>Keep editing</button><button type="button" onClick={finish}>Discard changes</button></div> : <>
          <p className="preserve">{operation.file.FileLeafRef}</p>
          {operation.kind === 'rename' ? <fieldset disabled={readonly || busy}><label>Filename<input ref={input} value={draft} maxLength={255} onChange={event => setDraft(event.target.value)} /></label><p>Extension: {splitFileName(operation.file.FileLeafRef).extension || 'None'} (kept unchanged)</p></fieldset> : <p>Move this file to the SharePoint recycle bin? It can be recovered there.</p>}
          <ErrorMessage error={error} />
          {readonly && <p>Your draft is kept. Return to desktop width to continue.</p>}
          <div className="actions">{!readonly && <button type="submit" className="primary" disabled={busy || (operation.kind === 'rename' && !dirty)}>{busy ? 'Saving…' : operation.kind === 'rename' ? 'Save filename' : 'Move to recycle bin'}</button>}<button type="button" disabled={busy} onClick={close}>Cancel</button></div>
        </>}
      </form>}
    </WorkspaceSurface>
  </>;
}
