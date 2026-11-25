import * as React from 'react';
import { createPortal } from 'react-dom';
import Modal from './Modal';

export interface DraftProtection { dirty: boolean; busy: boolean; }
export interface WorkspaceController {
  leave: (action: () => void) => void;
  escape: () => void;
}
export interface WorkspaceSession {
  embedded: boolean;
  target?: HTMLDivElement;
  activate: (owner: string, title: string, back: () => void) => void;
  deactivate: (owner: string) => void;
  report: (owner: string, protection?: DraftProtection) => void;
  saved: () => void;
}
export const SessionContext = React.createContext<WorkspaceSession | undefined>(undefined);

export function useDraftProtection(dirty: boolean, busy: boolean): void {
  const session = React.useContext(SessionContext);
  const report = session?.report;
  const owner = React.useId();
  React.useLayoutEffect(() => { report?.(owner, { dirty, busy }); }, [report, owner, dirty, busy]);
  React.useEffect(() => () => report?.(owner), [report, owner]);
}

// Embedded editors/previews use the active surface; file commands can opt into
// a sized native dialog above the retained workspace via popupClassName.
export function WorkspaceSurface({ open, title, onClose, children, side, inline, busy = false, popupClassName }: {
  open: boolean; title: string; onClose: () => void; children: React.ReactNode; side?: boolean; inline?: boolean; busy?: boolean; popupClassName?: string;
}): React.ReactElement {
  const session = React.useContext(SessionContext);
  const embedded = session?.embedded;
  const activate = session?.activate;
  const deactivate = session?.deactivate;
  const owner = React.useId();
  const back = React.useRef(onClose);
  back.current = onClose;
  React.useLayoutEffect(() => {
    if (!embedded || !open || popupClassName) return;
    activate?.(owner, title, () => back.current());
    return () => deactivate?.(owner);
  }, [embedded, open, activate, deactivate, owner, title, popupClassName]);
  if (popupClassName) return <Modal title={title} open={open} className={popupClassName} closeDisabled={busy} onClose={onClose}>{children}</Modal>;
  if (embedded) return <>{open && session.target && createPortal(children, session.target)}</>;
  if (inline) return <>{open && children}</>;
  return <Modal title={title} open={open} side={side} closeDisabled={busy} onClose={onClose}>{children}</Modal>;
}

export function useWorkspaceGuard(): {
  report: WorkspaceSession['report']; protection: DraftProtection;
  leave: WorkspaceController['leave']; pending?: () => void;
  keep: () => void; discard: () => void; busyNotice: boolean;
  returnFocus: React.MutableRefObject<HTMLElement | undefined>;
} {
  const [entries, setEntries] = React.useState<Record<string, DraftProtection>>({});
  const [pending, setPending] = React.useState<() => void>();
  const [busyNotice, setBusyNotice] = React.useState(false);
  const registry = React.useRef<Record<string, DraftProtection>>({});
  const bypassUnload = React.useRef(false);
  const returnFocus = React.useRef<HTMLElement>();
  const report = React.useCallback((owner: string, value?: DraftProtection): void => {
    const current = registry.current;
    if (value && current[owner]?.dirty === value.dirty && current[owner]?.busy === value.busy) return;
    const next = { ...current };
    if (value?.dirty || value?.busy) bypassUnload.current = false;
    if (value) next[owner] = value; else delete next[owner];
    registry.current = next; setEntries(next);
  }, []);
  const protection = {
    dirty: Object.keys(entries).some(key => entries[key].dirty),
    busy: Object.keys(entries).some(key => entries[key].busy)
  };
  const leave = React.useCallback((action: () => void): void => {
    if (Object.keys(registry.current).some(key => registry.current[key].busy)) { setBusyNotice(true); return; }
    if (Object.keys(registry.current).some(key => registry.current[key].dirty)) {
      returnFocus.current = document.activeElement as HTMLElement;
      setPending(() => action);
    }
    else action();
  }, []);
  React.useEffect(() => {
    if (!protection.dirty && !protection.busy) return;
    const unload = (event: BeforeUnloadEvent): void => {
      if (!bypassUnload.current) { event.preventDefault(); event.returnValue = ''; }
    };
    window.addEventListener('beforeunload', unload);
    return () => window.removeEventListener('beforeunload', unload);
  }, [protection.dirty, protection.busy]);
  return { report, protection, leave, pending, busyNotice, returnFocus,
    keep: () => { setPending(undefined); setBusyNotice(false); },
    discard: () => {
      if (Object.keys(registry.current).some(key => registry.current[key].busy)) return;
      bypassUnload.current = true; setPending(undefined); pending?.();
    }
  };
}
