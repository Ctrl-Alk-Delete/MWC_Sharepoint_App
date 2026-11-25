import * as React from 'react';
import type { Job, JobNote, Metadata, NoteDraft, OperationsConfig, OperationsData } from '../data/models';
import { can } from '../data/rules';
import { ErrorMessage, message, PageFooter, usePage } from './common';
import { SessionContext, useDraftProtection, WorkspaceSurface } from './WorkspaceSession';
export default function NotesPanel({ job, service, config, readonly, metadata, associationError, associationReady }: {
  job: Job; service: OperationsData; config: OperationsConfig; readonly: boolean; metadata?: Metadata; associationError: string; associationReady: boolean;
}): React.ReactElement {
  const loader = React.useCallback((next?: string) => service.notes(job.Job_x0020_Number || '', next), [service, job.Job_x0020_Number]);
  const page = usePage(loader);
  const [showHidden, setShowHidden] = React.useState(false);
  const [editing, setEditing] = React.useState<JobNote | 'new'>();
  const [draft, setDraft] = React.useState<NoteDraft>({ Note: '', Resolution: '', Hide: false });
  const [baseline, setBaseline] = React.useState<NoteDraft>(draft);
  const [visible, setVisible] = React.useState(false);
  const [error, setError] = React.useState('');
  const [saved, setSaved] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const session = React.useContext(SessionContext);
  useDraftProtection(!!editing && JSON.stringify(draft) !== JSON.stringify(baseline), busy);
  const lock = React.useRef(false);
  const unlock = (): void => { lock.current = false; };
  const open = (note?: JobNote): void => {
    const value = { Note: note?.Note || '', Resolution: note?.Resolution || '', Hide: note?.Hide || false };
    setEditing(note || 'new'); setDraft(value); setBaseline(value); setVisible(true); setError(''); setSaved('');
  };
  const save = async (event: React.FormEvent): Promise<void> => {
    event.preventDefault(); if (!editing || readonly || lock.current || !associationReady) return;
    lock.current = true; setBusy(true); setError('');
    try { await service.saveNote(job, draft, editing === 'new' ? undefined : editing); setEditing(undefined); setVisible(false); setSaved('Note saved.'); page.reload(); session?.saved(); }
    catch (error) { setError(message(error)); } finally { setBusy(false); unlock(); }
  };
  const hiddenCount = page.items.filter(note => note.Hide).length;
  const comparisonUrl = new URL(`${config.siteUrl}/_layouts/15/listform.aspx`);
  comparisonUrl.searchParams.set('PageType', '4'); comparisonUrl.searchParams.set('ListId', config.notesListId);
  if (editing && editing !== 'new') comparisonUrl.searchParams.set('ID', String(editing.Id));
  return <section className="panel" aria-labelledby="notesHeading"><div className="sectionHeading"><div><span className="eyebrow">COMMUNICATION</span><h2 id="notesHeading">Job Notes</h2></div>{!readonly && associationReady && can(metadata?.notesPermissions, 2) && !editing && <button className="primary" type="button" onClick={() => open()}>Add note</button>}</div>
    <ErrorMessage error={associationError} />{!associationReady && !associationError && <p role="status">Checking Job Number associations…</p>}
    <label className="check"><input type="checkbox" checked={showHidden} onChange={event => setShowHidden(event.target.checked)} /> Include hidden notes</label>
    {editing && !visible && <div className="notice">A note draft is kept in this workspace. <button type="button" onClick={() => setVisible(true)}>Resume note draft</button></div>}
    <WorkspaceSurface open={!!editing && visible} title={editing === 'new' ? 'New note' : 'Edit note'} inline onClose={() => { if (!busy) setVisible(false); }}>
    {editing && <form onSubmit={save} className="editForm"><h3>{editing === 'new' ? 'New note' : 'Edit note'}</h3><fieldset disabled={readonly || busy}>
      <label>Note<textarea required rows={4} value={draft.Note} onChange={event => setDraft({ ...draft, Note: event.target.value })} /></label><label>Resolution<textarea rows={3} value={draft.Resolution} onChange={event => setDraft({ ...draft, Resolution: event.target.value })} /></label><label className="check"><input type="checkbox" checked={draft.Hide} onChange={event => setDraft({ ...draft, Hide: event.target.checked })} /> Hide note from the default view</label>
    </fieldset><ErrorMessage error={error} />{error && editing !== 'new' && <p><a href={comparisonUrl.href} target="_blank" rel="noreferrer">Open the current note in SharePoint to compare ↗</a></p>}{readonly ? <p>Your draft is kept. Return to a desktop-width window to save.</p> : <div className="actions"><button className="primary" type="submit" disabled={busy || !associationReady}>{busy ? 'Saving…' : 'Save note'}</button><button type="button" disabled={busy} onClick={() => setEditing(undefined)}>Discard draft</button></div>}</form>}
    </WorkspaceSurface>
    <p role="status">{saved}</p>{page.items.filter(note => showHidden || !note.Hide).map(note => <article key={note.Id} className="note"><div className="sectionHeading"><strong>Note #{note.Id}{note.Hide ? ' · Hidden' : ''}</strong>{!readonly && !editing && associationReady && can(note.EffectiveBasePermissions, 4) && <button type="button" onClick={() => open(note)}>Edit note #{note.Id}</button>}</div><p className="preserve">{note.Note || 'No note text'}</p>{note.Resolution && <><strong>Resolution</strong><p className="preserve">{note.Resolution}</p></>}</article>)}
    {!page.loading && !page.error && !page.items.some(note => showHidden || !note.Hide) && <p className="empty">{hiddenCount ? 'Only hidden notes are loaded. Enable “Include hidden notes” to view them.' : 'No notes loaded for this job.'}</p>}<PageFooter {...page} />
  </section>;
}
