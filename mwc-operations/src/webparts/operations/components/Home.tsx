import * as React from 'react';
import type { IOperationsProps } from './IOperationsProps';
import { ErrorMessage, message, PageFooter, usePage, useNarrowLayout } from './common';
import { can, jobName, safeUrl, workspaceUrl } from '../data/rules';
import { Directions, ExpandableNote } from './JobPresentation';
import ChoiceBadge from './ChoiceBadge';
import type { Job, ChoiceField } from '../data/models';
import { canEditOnDevice, editingRestriction } from '../data/device';
import { useWorkspaceGuard, type WorkspaceController, type DraftProtection } from './WorkspaceSession';
import CreateJob, { CreateJobMenu, type CreationMethod } from './CreateJob';
import type { CreationMetadata } from '../data/creationModels';

const jobColumns = [
  ['Job Number', 'jobNumberColumn'], ['Job Name', 'jobNameColumn'], ['Status', 'jobStatusColumn'],
  ['Drafter', 'jobDrafterColumn'], ['Quartz', 'jobQuartzColumn'], ['Tax', 'jobTaxColumn'],
  ['In-Walls', 'jobInWallsColumn'], ['Note', 'jobNoteColumn'], ['Directions', 'jobDirectionsColumn']
];

export default function Home({ config, service, editingEnabled, onOpenJob, resultsStale, onResultsRefresh, workspaceOpen = false, controllerRef, onProtectionChange }: IOperationsProps & {
  onOpenJob?: (id: number) => void; resultsStale?: boolean; onResultsRefresh?: () => void; workspaceOpen?: boolean;
  controllerRef?: React.MutableRefObject<WorkspaceController | undefined>; onProtectionChange?: (state: DraftProtection) => void;
}): React.ReactElement {
  const [input, setInput] = React.useState('');
  const [search, setSearch] = React.useState('');
  const [completed, setCompleted] = React.useState(false);
  const narrow = useNarrowLayout();
  const readonly = !canEditOnDevice(editingEnabled);
  const [field, setField] = React.useState<ChoiceField>();
  const [drafterField, setDrafterField] = React.useState<ChoiceField>();
  const [drafterError, setDrafterError] = React.useState('');
  const [editingField, setEditingField] = React.useState<'Status' | 'Drafter'>('Status');
  const [fieldError, setFieldError] = React.useState('');
  const [editing, setEditing] = React.useState<Job>();
  const [draft, setDraft] = React.useState('');
  const [saving, setSaving] = React.useState(false);
  const [saveError, setSaveError] = React.useState('');
  const [stale, setStale] = React.useState(false);
  const guard = useWorkspaceGuard();
  const [creationMetadata, setCreationMetadata] = React.useState<CreationMetadata>();
  const [creationError, setCreationError] = React.useState('');
  const [creationMethod, setCreationMethod] = React.useState<CreationMethod>();
  const reportCreation = React.useCallback((value?: DraftProtection): void => guard.report('creation', value), [guard.report]);
  React.useEffect(() => {
    if (readonly) return;
    let active = true;
    service.creationMetadata().then(value => { if (active) setCreationMetadata(value); }).catch(error => { if (active) setCreationError(message(error)); });
    return () => { active = false; };
  }, [service, readonly]);
  const select = React.useRef<HTMLSelectElement>(null);
  const confirm = React.useRef<HTMLHeadingElement>(null);
  const buttons = React.useRef<Record<string, HTMLButtonElement | null>>({});
  const focusAfter = React.useRef<string>();
  const dirty = !!editing && draft !== (editing[editingField] || '');
  React.useEffect(() => {
    if (!editingEnabled) return;
    let active = true;
    service.statusMetadata().then(value => { if (active) setField(value); }).catch(error => { if (active) setFieldError(message(error)); });
    service.drafterMetadata().then(value => { if (active) setDrafterField(value); }).catch(error => { if (active) setDrafterError(message(error)); });
    return () => { active = false; };
  }, [service, editingEnabled]);
  React.useLayoutEffect(() => { guard.report('status', { dirty, busy: saving }); }, [guard.report, dirty, saving]);
  const transition = (action: () => void): void => guard.leave(() => {
    guard.report('status', { dirty: false, busy: false }); setEditing(undefined); setSaveError(''); action();
  });
  React.useLayoutEffect(() => {
    if (!workspaceOpen) {
      if (controllerRef) controllerRef.current = { leave: transition, escape: guard.keep };
      onProtectionChange?.(guard.protection);
    }
  });
  React.useEffect(() => { if (editing) select.current?.focus(); }, [editing, editingField, narrow]);
  React.useLayoutEffect(() => {
    if (!editing && focusAfter.current !== undefined) { buttons.current[focusAfter.current]?.focus({ preventScroll: true }); focusAfter.current = undefined; }
  }, [editing]);
  React.useEffect(() => { if (guard.pending && !creationMethod) confirm.current?.focus(); }, [guard.pending, creationMethod]);
  const loader = React.useCallback((next?: string) => service.jobs(search, completed, next), [service, search, completed]);
  const page = usePage(loader, { limit: 100, paused: workspaceOpen || !!editing || !!creationMethod });
  const refresh = (): void => transition(() => { page.reload(); setStale(false); onResultsRefresh?.(); });
  const save = async (): Promise<void> => {
    if (!editing || readonly || saving) return;
    setSaving(true); setSaveError('');
    try { const updated = await (editingField === 'Status' ? service.saveJobStatus(editing, draft) : service.saveJobDrafter(editing, draft)); page.update(updated); focusAfter.current = `${editingField}-${editing.Id}`; setEditing(undefined); setStale(true); guard.keep(); }
    catch (error) { setSaveError(message(error)); }
    finally { setSaving(false); }
  };
  const activeField = editingField === 'Status' ? field : drafterField;
  const editor = (job: Job): React.ReactElement => <div className={`statusEditor ${editingField === 'Drafter' ? 'drafterEditor' : ''}`}>
    <label className="srOnly" htmlFor={`${editingField.toLowerCase()}-${job.Id}`}>{editingField} for {jobName(job)}</label>
    <select ref={select} id={`${editingField.toLowerCase()}-${job.Id}`} value={draft} disabled={readonly || saving} onChange={event => setDraft(event.target.value)}>
      {(editingField === 'Status' || !activeField?.required || !draft) && <option value="" disabled={activeField?.required}>{editingField === 'Drafter' ? activeField?.required ? 'Choose a Drafter' : 'Clear assignment' : 'Not set'}</option>}
      {draft && !activeField?.choices.includes(draft) && <option value={draft}>{draft} (existing value)</option>}
      {activeField?.choices.map(value => <option key={value} value={value}>{value}</option>)}
    </select><div className="actions"><button type="button" disabled={readonly || saving || !dirty} onClick={() => save().catch(() => undefined)}>{saving ? `Saving ${editingField.toLowerCase()}…` : 'Save'}</button><button type="button" disabled={saving} onClick={() => { focusAfter.current = `${editingField}-${job.Id}`; setEditing(undefined); setSaveError(''); guard.keep(); }}>Cancel</button></div>
    {readonly && <p>Your draft is kept. {editingRestriction(editingEnabled)}</p>}<ErrorMessage error={saveError} />
  </div>;
  const choice = (job: Job, name: 'Status' | 'Drafter'): React.ReactElement => {
    const metadata = name === 'Status' ? field : drafterField;
    const badge = <ChoiceBadge kind={name === 'Drafter' ? 'drafter' : 'status'} value={job[name]} />;
    return editing?.Id === job.Id && editingField === name ? editor(job) : !readonly && metadata && !metadata.readOnly && can(job.EffectiveBasePermissions, 4) ? <button ref={element => { buttons.current[`${name}-${job.Id}`] = element; }} className="badgeButton" type="button" aria-label={`Edit ${name} for ${jobName(job)}`} aria-describedby={`${name.toLowerCase()}Value-${job.Id}`} onClick={() => transition(() => { setEditingField(name); setEditing(job); setDraft(job[name] || ''); })}><span id={`${name.toLowerCase()}Value-${job.Id}`}>{badge}</span></button> : badge;
  };
  const openJob = (event: React.MouseEvent<HTMLAnchorElement>, id: number): void => {
    if (!onOpenJob || event.defaultPrevented || event.button !== 0 || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return;
    event.preventDefault(); transition(() => onOpenJob(id));
  };
  return <div onClickCapture={event => {
    if ((!guard.protection.dirty && !guard.protection.busy) || event.defaultPrevented || event.button !== 0 || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return;
    const link = (event.target as Element).closest('a');
    if (!link || link.classList.contains('jobLink') || (link.target && link.target !== '_self') || !/^https?:/.test(link.href)) return;
    event.preventDefault(); event.stopPropagation(); transition(() => window.location.assign(link.href));
  }}>
    {guard.pending && !creationMethod && <section className="notice" role="group" aria-labelledby="statusDiscard"><h2 tabIndex={-1} ref={confirm} id="statusDiscard">Unsaved {editingField}</h2><p>Keep editing, or discard your {editingField} change and continue?</p><button onClick={() => { guard.keep(); select.current?.focus(); }}>Keep editing</button><button onClick={guard.discard}>Discard changes</button></section>}
    {guard.busyNotice && saving && <p role="status">Saving {editingField}. Please wait before continuing.</p>}
    <header className="homeHeading"><div><span className="eyebrow">MIDWEST WOODCRAFTERS</span><h1>Operations Home</h1></div><p>Find a job or go straight to your workflow.</p></header>
    <div className="navigationStrip">
      <nav aria-label="Workflows"><strong>Workflows</strong>{config.workflowLinks.map(link => <a key={link.key} href={safeUrl(link.url, config.siteUrl)}>{link.label} ↗</a>)}</nav>
      <nav aria-label="Reference links"><strong>Reference</strong>{config.referenceLinks.map(link => <a key={link.key} href={safeUrl(link.url, config.siteUrl)}>{link.label} ↗</a>)}</nav>
    </div>
    <section className="panel" aria-labelledby="jobsHeading">
      <div className="sectionHeading"><h2 id="jobsHeading">Find a Job</h2>{!readonly && creationMetadata && can(creationMetadata.permissions, 2) && can(creationMetadata.permissions, 4) && <CreateJobMenu metadata={creationMetadata} disabled={guard.protection.busy} request={transition} choose={setCreationMethod} />}<label className="check"><input type="checkbox" checked={completed} disabled={saving} onChange={event => { const value = event.target.checked; transition(() => setCompleted(value)); }} /> Include completed jobs</label></div>
      {creationError && !readonly && <p className="muted">Job creation is unavailable: {creationError}</p>}
      {(resultsStale || stale) && <div className="notice" role="status">Results may have changed. Refresh to reapply filtering and sorting. <button type="button" disabled={saving} onClick={refresh}>Refresh jobs</button></div>}
      {fieldError && <p className="muted">Status editing is unavailable: {fieldError}</p>}
      {drafterError && <p className="muted">Drafter editing is unavailable: {drafterError}</p>}
      <form className="search" onSubmit={event => { event.preventDefault(); transition(() => { if (input.trim() === search) page.reload(); else setSearch(input.trim()); setStale(false); }); }}>
        <label htmlFor="jobSearch">Job Name or Job Number</label><div><input id="jobSearch" type="search" value={input} maxLength={255} placeholder="Enter a job number or the beginning of a job name" onChange={event => setInput(event.target.value)} /><button type="submit" className="primary">Search jobs</button>{search && <button type="button" onClick={() => transition(() => { setInput(''); setSearch(''); setStale(false); })}>Clear</button>}</div>
      </form>
      {narrow ? <div className="jobCards">{page.items.map(job => <article className="jobCard" key={job.Id}>
        <div className="sectionHeading"><span>Job {job.Job_x0020_Number || 'Number missing'}</span><Directions job={job} /></div>
        <h3><a className="jobLink" data-interception="off" href={workspaceUrl(config, job.Id)} onClick={event => openJob(event, job.Id)}>{jobName(job)}</a></h3><div className="cardJobChoices"><div><span className="choiceLabel">Status</span>{choice(job, 'Status')}</div><div><span className="choiceLabel">Drafter</span>{choice(job, 'Drafter')}</div></div>
        <dl className="classifications"><div><dt>Quartz</dt><dd>{job.Quartz || 'Not set'}</dd></div><div><dt>Tax</dt><dd>{job.Tax || 'Not set'}</dd></div><div><dt>In-Walls</dt><dd>{job.In_x002d_Wall || 'Not set'}</dd></div></dl>
        <strong>Job-level Note</strong><ExpandableNote text={job.Note} label={`job-level note for ${jobName(job)}`} />
      </article>)}</div> : <div className="tableScroll" tabIndex={0} aria-label="Jobs table">
        <table className="jobsTable"><caption className="srOnly">{completed ? 'All jobs' : 'Jobs excluding completed jobs'}</caption><colgroup>{jobColumns.map(([label, className]) => <col key={label} className={className} />)}</colgroup><thead><tr>{jobColumns.map(([label]) => <th key={label} scope="col">{label}</th>)}</tr></thead>
          <tbody>{page.items.map(job => <tr key={job.Id}>
            <td>{job.Job_x0020_Number || 'Missing number'}</td><td><a className="jobLink" data-interception="off" href={workspaceUrl(config, job.Id)} onClick={event => openJob(event, job.Id)}>{jobName(job)}</a><span className="subtle">View job &amp; files →</span></td>
            <td>{choice(job, 'Status')}</td><td>{choice(job, 'Drafter')}</td><td>{job.Quartz || 'Not set'}</td><td>{job.Tax || 'Not set'}</td><td>{job.In_x002d_Wall || 'Not set'}</td>
            <td><ExpandableNote text={job.Note} label={`job-level note for ${jobName(job)}`} /></td><td><Directions job={job} /></td>
          </tr>)}</tbody>
        </table>
      </div>}
      {page.loading && !page.items.length && <div className="jobPlaceholders" aria-hidden="true">{Array.from({ length: 5 }, (_, index) => <div className="jobPlaceholder" key={index} />)}</div>}
      {page.loading && !!page.items.length && <p role="status">Loading more jobs…</p>}
      {!page.loading && !page.error && !page.items.length && <p className="empty">No matching jobs. Try a full Job Number or the beginning of a Job Name.</p>}
      <PageFooter {...page} reload={refresh} more={async () => { if (!saving && !editing) await page.more(); }} />
    </section>
    {creationMethod && creationMetadata && <CreateJob method={creationMethod} metadata={creationMetadata} config={config} service={service} editingEnabled={editingEnabled} request={guard.leave} pending={!!guard.pending} keep={guard.keep} discard={guard.discard} busyNotice={guard.busyNotice} report={reportCreation} onClose={() => setCreationMethod(undefined)} onComplete={id => { guard.report('creation'); guard.keep(); setCreationMethod(undefined); setStale(true); if (onOpenJob) onOpenJob(id); else window.location.assign(workspaceUrl(config, id)); }} />}
  </div>;
}
