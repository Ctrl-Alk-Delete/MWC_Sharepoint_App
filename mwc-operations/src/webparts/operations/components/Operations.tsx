import * as React from 'react';
import styles from './Operations.module.scss';
import type { IOperationsProps } from './IOperationsProps';
import Home from './Home';
import Workspace from './Workspace';
import Modal from './Modal';
import { useReadOnly } from './common';
import { useJobNavigation } from './useJobNavigation';
import type { DraftProtection, WorkspaceController } from './WorkspaceSession';

export default function Operations(props: IOperationsProps): React.ReactElement {
  const mobile = useReadOnly();
  const readonly = mobile || !props.editingEnabled;
  const controller = React.useRef<WorkspaceController>();
  const protection = React.useRef<DraftProtection>({ dirty: false, busy: false });
  const [busy, setBusy] = React.useState(false);
  const [stale, setStale] = React.useState(false);
  const changed = React.useCallback((value: DraftProtection): void => { protection.current = value; setBusy(value.busy); }, []);
  const saved = React.useCallback((): void => setStale(true), []);
  const navigation = useJobNavigation(props.mode === 'home', controller, protection);
  const close = (): void => {
    if (controller.current) controller.current.leave(navigation.close); else navigation.close();
  };
  return <main className={styles.operations}>
    <div className="topline"><strong>MWC / Operations</strong><span>{props.userDisplayName}</span></div>
    {readonly && <aside className="notice" role="status">{mobile ? 'Read-only layout · Editing is available above 1,024 pixels.' : 'Desktop editing is disabled for this web part.'} Existing SharePoint links retain their own editing behavior.</aside>}
    {props.mode === 'workspace' ? <Workspace {...props} jobId={Number(navigation.selected)} readonly={readonly} /> : <>
      <Home {...props} controllerRef={controller} onProtectionChange={changed} workspaceOpen={navigation.selected !== undefined} onOpenJob={navigation.open} resultsStale={stale} onResultsRefresh={() => setStale(false)} />
      <Modal title="Job Workspace" open={navigation.selected !== undefined} className="workspaceOverlay" closeLabel="Close workspace" lockPage closeDisabled={busy} onClose={close} onEscape={() => controller.current?.escape()}>
        {navigation.selected !== undefined && <Workspace key={navigation.selected} {...props} jobId={Number(navigation.selected)} readonly={readonly} embedded controllerRef={controller} onClose={navigation.close} onProtectionChange={changed} onSaved={saved} />}
      </Modal>
    </>}
  </main>;
}
