import ChoiceBadge from './ChoiceBadge';
import * as React from 'react';
import type { IOperationsProps } from './IOperationsProps';
import type { Job, JobDraft, Metadata } from '../data/models';
import { can, jobName } from '../data/rules';
import { dateLabel, ErrorMessage, message } from './common';
import { Directions, ExpandableNote } from './JobPresentation';
import { SessionContext, useDraftProtection, WorkspaceSurface } from './WorkspaceSession';

export default function JobHeader({ job, readonly, metadata, metadataError, service, config, refreshed }: IOperationsProps & {
  job: Job; readonly: boolean; metadata?: Metadata; metadataError: string; refreshed: (job: Job) => void;
}): React.ReactElement {
  const fromJob = (source: Job = job): JobDraft => ({ Job_x0020_Name: source.Job_x0020_Name || '', Status: source.Status || '', Drafter: source.Drafter || '', Install_x0020_Date: source.installationDateLocal || '', Note: source.Note || '' });
  const [draft, setDraft] = React.useState<JobDraft>(fromJob);
  const [editing, setEditing] = React.useState(false);
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const [saved, setSaved] = React.useState('');
  const session = React.useContext(SessionContext);
  useDraftProtection(JSON.stringify(draft) !== JSON.stringify(fromJob()), busy);
  const lock = React.useRef(false);
  const unlock = (): void => { lock.current = false; };
  const save = async (event: React.FormEvent): Promise<void> => {
    event.preventDefault(); if (readonly || lock.current) return;
    lock.current = true; setBusy(true); setError(''); setSaved('');
    try {
      await service.saveJob(job, draft);
      const latest = await service.job(job.Id);
      refreshed(latest); setDraft(fromJob(latest)); setEditing(false); setSaved('Job saved.'); session?.saved();
    } catch (error) { setError(message(error)); }
    finally { setBusy(false); unlock(); }
  };
  const recordUrl = new URL(`${config.siteUrl}/_layouts/15/listform.aspx`);
  recordUrl.searchParams.set('PageType', '4'); recordUrl.searchParams.set('ListId', config.jobsListId); recordUrl.searchParams.set('ID', String(job.Id));
  const cityLine = [job.City, job.State, job.Zip].filter(Boolean).join(', ');
  return <>
    <header className="jobHeader">
      <div className="identityAddress"><div className="jobIdentity"><span className="eyebrow">JOB {job.Job_x0020_Number || 'NUMBER MISSING'}</span><h1 tabIndex={-1}>{jobName(job)}</h1><ChoiceBadge value={job.Status} /></div>
        <div className="jobAddress"><address>{job.Street_x0020_Address || 'Street address not set'}{cityLine && <><br />{cityLine}</>}</address><Directions job={job} text /></div>
      </div>
      <dl className="headerDetails"><div><dt>Drafter</dt><dd>{job.Drafter || 'Not assigned'}</dd></div><div><dt>Installation Date</dt><dd>{job.FieldValuesAsText?.Install_x0020_Date || dateLabel(job.Install_x0020_Date)}</dd></div><div><dt>Quartz</dt><dd>{job.Quartz || 'Not set'}</dd></div><div><dt>Tax</dt><dd>{job.Tax || 'Not set'}</dd></div><div><dt>In-Walls</dt><dd>{job.In_x002d_Wall || 'Not set'}</dd></div></dl>
      <div className="headerNote"><strong>Job-level Note</strong><ExpandableNote text={job.Note} label="job-level note" /></div>
      {!readonly && metadata && can(job.EffectiveBasePermissions, 4) && <button className="headerEdit" type="button" onClick={() => { setEditing(true); setSaved(''); }}>Edit job</button>}
    </header>
    <ErrorMessage error={metadataError} /><p role="status">{saved}</p>
    <WorkspaceSurface title="Edit job" open={editing} side onClose={() => { if (!busy) setEditing(false); }}>
      <form className="editForm" onSubmit={save}><p>Job Number <strong>{job.Job_x0020_Number || 'Missing'}</strong> cannot be changed.</p>
        <fieldset disabled={readonly || busy}><label>Job Name<input maxLength={255} value={draft.Job_x0020_Name} onChange={event => setDraft({ ...draft, Job_x0020_Name: event.target.value })} /></label>
          <label>Job Status<select value={draft.Status} onChange={event => setDraft({ ...draft, Status: event.target.value })}><option value="">Not set</option>{metadata?.statuses.map(status => <option key={status}>{status}</option>)}</select></label>
          <label>Drafter<select value={draft.Drafter} onChange={event => setDraft({ ...draft, Drafter: event.target.value })}><option value="">Not assigned</option>{metadata?.drafters.map(drafter => <option key={drafter}>{drafter}</option>)}</select></label>
          <label>Installation Date<input type="date" value={draft.Install_x0020_Date} onChange={event => setDraft({ ...draft, Install_x0020_Date: event.target.value })} /></label>
          <label>Job-level Note<textarea rows={4} value={draft.Note} onChange={event => setDraft({ ...draft, Note: event.target.value })} /></label>
        </fieldset><ErrorMessage error={error} />
        {error && <p><a href={recordUrl.href} target="_blank" rel="noreferrer">Open the current SharePoint record to compare ↗</a></p>}
        {readonly ? <p>Your draft is kept. Custom editing requires a supported desktop device and enabled desktop editing.</p> : <div className="actions"><button type="submit" className="primary" disabled={busy}>{busy ? 'Saving…' : 'Save job'}</button><button type="button" disabled={busy} onClick={() => { setDraft(fromJob()); setEditing(false); setError(''); }}>Discard draft</button></div>}
        <p className="muted">Closing this panel keeps your draft until you leave this page.</p>
      </form>
    </WorkspaceSurface>
  </>;
}
