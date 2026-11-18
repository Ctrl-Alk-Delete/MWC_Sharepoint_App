import * as React from 'react';
import type { IOperationsProps } from './IOperationsProps';
import type { Job, JobDraft, Metadata } from '../data/models';
import { can, safeUrl, workflowUrl } from '../data/rules';
import { dateLabel, ErrorMessage, message } from './common';
import FileBrowser from './FileBrowser';
import NotesPanel from './NotesPanel';

function Overview({ job, readonly, metadata, metadataError, service, config, refreshed }: IOperationsProps & {
  job: Job; readonly: boolean; metadata?: Metadata; metadataError: string; refreshed: (job: Job) => void;
}): React.ReactElement {
  const [draft, setDraft] = React.useState<JobDraft>({
    Job_x0020_Name: job.Job_x0020_Name || '', Status: job.Status || '', Drafter: job.Drafter || '',
    Install_x0020_Date: job.installationDateLocal || '', Note: job.Note || ''
  });
  const [editing, setEditing] = React.useState(false);
  const [busy, setBusy] = React.useState(false);
  const [error, setError] = React.useState('');
  const [saved, setSaved] = React.useState('');
  const lock = React.useRef(false);
  const unlock = (): void => { lock.current = false; };
  const save = async (event: React.FormEvent): Promise<void> => {
    event.preventDefault(); if (readonly || lock.current) return;
    lock.current = true; setBusy(true); setError(''); setSaved('');
    try {
      await service.saveJob(job, draft);
      setEditing(false); setSaved('Job saved.');
      refreshed(await service.job(job.Id));
    } catch (error) { setError(message(error)); }
    finally { setBusy(false); unlock(); }
  };
  const recordUrl = new URL(`${config.siteUrl}/_layouts/15/listform.aspx`);
  recordUrl.searchParams.set('PageType', '4'); recordUrl.searchParams.set('ListId', config.jobsListId); recordUrl.searchParams.set('ID', String(job.Id));
  return <section className="panel" aria-labelledby="overviewHeading"><div className="sectionHeading"><div><span className="eyebrow">JOB DETAILS</span><h2 id="overviewHeading">Overview</h2></div>
    {!readonly && !editing && metadata && can(job.EffectiveBasePermissions, 4) && <button type="button" onClick={() => { setEditing(true); setSaved(''); }}>Edit job details</button>}</div>
    <ErrorMessage error={metadataError} />
    {!editing ? <dl className="details"><div><dt>Job Number</dt><dd>{job.Job_x0020_Number || 'Missing number'}</dd></div><div><dt>Job Name</dt><dd>{job.Job_x0020_Name || 'Not set'}</dd></div><div><dt>Job Status</dt><dd>{job.Status || 'Not set'}</dd></div><div><dt>Drafter</dt><dd>{job.Drafter || 'Not assigned'}</dd></div><div><dt>Installation Date</dt><dd>{job.FieldValuesAsText?.Install_x0020_Date || dateLabel(job.Install_x0020_Date)}</dd></div><div><dt>Job-level Note</dt><dd className="preserve">{job.Note || 'No note'}</dd></div></dl>
      : <form className="editForm" onSubmit={save}><p>Job Number <strong>{job.Job_x0020_Number || 'Missing'}</strong> cannot be changed.</p>
        <fieldset disabled={readonly || busy}><label>Job Name<input maxLength={255} value={draft.Job_x0020_Name} onChange={event => setDraft({ ...draft, Job_x0020_Name: event.target.value })} /></label>
          <label>Job Status<select value={draft.Status} onChange={event => setDraft({ ...draft, Status: event.target.value })}><option value="">Not set</option>{metadata?.statuses.map(status => <option key={status}>{status}</option>)}</select></label>
          <label>Drafter<select value={draft.Drafter} onChange={event => setDraft({ ...draft, Drafter: event.target.value })}><option value="">Not assigned</option>{metadata?.drafters.map(drafter => <option key={drafter}>{drafter}</option>)}</select></label>
          <label>Installation Date<input type="date" value={draft.Install_x0020_Date} onChange={event => setDraft({ ...draft, Install_x0020_Date: event.target.value })} /></label>
          <label>Job-level Note<textarea rows={4} value={draft.Note} onChange={event => setDraft({ ...draft, Note: event.target.value })} /></label>
        </fieldset><ErrorMessage error={error} />
        {error && <p><a href={recordUrl.href} target="_blank" rel="noreferrer">Open the current SharePoint record to compare ↗</a></p>}
        {readonly ? <p>Your draft is kept. Return to desktop width to save.</p> : <div className="actions"><button type="submit" className="primary" disabled={busy}>{busy ? 'Saving…' : 'Save job'}</button><button type="button" disabled={busy} onClick={() => { setEditing(false); setDraft({ Job_x0020_Name: job.Job_x0020_Name || '', Status: job.Status || '', Drafter: job.Drafter || '', Install_x0020_Date: job.installationDateLocal || '', Note: job.Note || '' }); setError(''); }}>Discard draft</button></div>}
      </form>}
    <p role="status">{saved}</p>
  </section>;
}

export default function Workspace(props: IOperationsProps & { readonly: boolean }): React.ReactElement {
  const { service, config, readonly } = props;
  const [job, setJob] = React.useState<Job>();
  const [error, setError] = React.useState('');
  const [metadata, setMetadata] = React.useState<Metadata>();
  const [metadataError, setMetadataError] = React.useState('');
  const [associationError, setAssociationError] = React.useState('');
  const [associationReady, setAssociationReady] = React.useState(false);
  const [revision, setRevision] = React.useState(0);
  const id = Number(new URLSearchParams(window.location.search).get('jobId'));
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
  return <>
    <a className="backLink" href={safeUrl(config.homePageUrl, config.siteUrl)}>← Operations Home</a>
    {error && <><ErrorMessage error={error} /><button type="button" onClick={() => setRevision(value => value + 1)}>Retry loading job</button></>}
    {!job && !error && <p role="status">Loading job workspace…</p>}
    {job && <><header className="hero compact"><span className="eyebrow">JOB {job.Job_x0020_Number || 'NUMBER MISSING'}</span><h1>{job.Job_x0020_Name || `Job ${job.Id}`}</h1><p>Job Workspace · {job.Status || 'Status not set'}</p></header>
      <FileBrowser key={job.Id} job={job} service={service} config={config} />
      <Overview {...props} job={job} metadata={metadata} metadataError={metadataError} refreshed={setJob} />
      <NotesPanel job={job} service={service} config={config} readonly={readonly} metadata={metadata} associationError={associationError} associationReady={associationReady} />
      <section className="panel"><h2>Related Workflows</h2><p>Open existing SharePoint views for this job.</p><nav className="referenceLinks" aria-label="Job-related workflows">{config.workflowLinks.filter(link => link.jobField).map(link => job.Job_x0020_Number ? <a key={link.key} href={workflowUrl(link.url, config.siteUrl, job.Job_x0020_Number, link.jobField)}>{link.label} ↗</a> : <span key={link.key}>{link.label} — Job Number required</span>)}</nav></section>
    </>}
  </>;
}
