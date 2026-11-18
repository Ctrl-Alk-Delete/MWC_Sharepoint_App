import * as React from 'react';
import styles from './Operations.module.scss';
import type { IOperationsProps } from './IOperationsProps';
import Home from './Home';
import Workspace from './Workspace';
import { useReadOnly } from './common';
export default function Operations(props: IOperationsProps): React.ReactElement {
  const mobile = useReadOnly();
  const readonly = mobile || !props.editingEnabled;
  return <main className={styles.operations}>
    <div className="topline"><strong>MWC / Operations</strong><span>{props.userDisplayName}</span></div>
    {readonly && <aside className="notice" role="status">{mobile ? 'Read-only layout · Editing is available above 1,024 pixels.' : 'Desktop editing is disabled for this web part.'} Existing SharePoint links retain their own editing behavior.</aside>}
    {props.mode === 'workspace' ? <Workspace {...props} readonly={readonly} /> : <Home {...props} />}
  </main>;
}
