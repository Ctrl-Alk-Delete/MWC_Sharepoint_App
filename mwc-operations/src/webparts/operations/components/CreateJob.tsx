import * as React from 'react';
import Modal from './Modal';
import { ErrorMessage, message } from './common';
import type { OperationsConfig, OperationsData } from '../data/models';
import { creationFields, type CreationMetadata, type CreateJobResult, type Estimate } from '../data/creationModels';
import { creationDefaults, estimateAddress, estimateSuffix, folderName, validateCreation } from '../data/creationRules';
import { documentUrl } from '../data/rules';
import { canEditOnDevice, editingRestriction } from '../data/device';
import type { DraftProtection } from './WorkspaceSession';

export type CreationMethod = 'manual' | 'estimate';

export function CreateJobIcon(): React.ReactElement {
  return <svg className="fileCommandIcon" viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M3 7V4h7l3 3h8v13H3zM8 13h8m-4-4v8" /></svg>;
}

export function CreateJobMenu({ metadata, disabled, request, choose }: { metadata: CreationMetadata; disabled: boolean; request: (action: () => void) => void; choose: (method: CreationMethod) => void }): React.ReactElement {
  const [open, setOpen] = React.useState(false);
  const root = React.useRef<HTMLDivElement>(null);
  const trigger = React.useRef<HTMLButtonElement>(null);
  const menu = React.useRef<HTMLDivElement>(null);
  const id = React.useId();
  React.useEffect(() => {
    if (!open) return;
    menu.current?.querySelector('button')?.focus();
    const outside = (event: MouseEvent): void => { if (!root.current?.contains(event.target as Node)) setOpen(false); };
    document.addEventListener('mousedown', outside);
    return () => document.removeEventListener('mousedown', outside);
  }, [open]);
  return <div className="createMenu" ref={root}><button ref={trigger} type="button" className="primary createJobButton" aria-haspopup="menu" aria-expanded={open} aria-controls={id} disabled={disabled} onClick={() => request(() => setOpen(value => !value))} onKeyDown={event => { if (event.key === 'ArrowDown') { event.preventDefault(); request(() => setOpen(true)); } }}><CreateJobIcon />Create Job</button>
    {open && <div role="menu" aria-label="Create Job" id={id} ref={menu} className="createJobMenu" onKeyDown={event => {
      const items = Array.from(menu.current?.querySelectorAll<HTMLButtonElement>('button:not(:disabled)') || []);
      const index = items.indexOf(document.activeElement as HTMLButtonElement);
      if (event.key === 'Escape' || event.key === 'Tab') { setOpen(false); if (event.key === 'Escape') { event.preventDefault(); trigger.current?.focus(); } }
      else if (['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) { event.preventDefault(); items[event.key === 'Home' ? 0 : event.key === 'End' ? items.length - 1 : (index + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length]?.focus(); }
    }}><button role="menuitem" type="button" onClick={() => { setOpen(false); trigger.current?.focus(); choose('manual'); }}>Enter all details manually</button><button role="menuitem" type="button" disabled={!metadata.estimateAvailable} onClick={() => { setOpen(false); trigger.current?.focus(); choose('estimate'); }}>Use an existing estimate</button>{!metadata.estimateAvailable && <p>{metadata.estimateExplanation}</p>}</div>}
  </div>;
}

function EstimatePicker({ service, selected, choose, disabled }: { service: OperationsData; selected?: Estimate; choose: (value: Estimate) => void; disabled: boolean }): React.ReactElement {
  const [suffix, setSuffix] = React.useState('');
  const [items, setItems] = React.useState<Estimate[]>([]);
  const [next, setNext] = React.useState<string>();
  const [error, setError] = React.useState('');
  const [loading, setLoading] = React.useState(false);
  const [retry, setRetry] = React.useState(0);
  const [search, setSearch] = React.useState('');
  const generation = React.useRef(0);
  const mounted = React.useRef(true);
  React.useEffect(() => { mounted.current = true; return () => { mounted.current = false; generation.current++; }; }, []);
  React.useEffect(() => {
    const version = ++generation.current;
    setItems([]); setNext(undefined); setError(''); setSearch(''); setLoading(!!suffix);
    if (!suffix) return;
    const timer = window.setTimeout(() => {
      setSearch(suffix);
      service.estimates(suffix).then(page => {
        if (generation.current !== version) return;
        setItems(page.items); setNext(page.next);
      }).catch(error => { if (generation.current === version) setError(message(error)); }).finally(() => { if (generation.current === version) setLoading(false); });
    }, 300);
    return () => { window.clearTimeout(timer); generation.current++; };
  }, [service, suffix, retry]);
  const more = async (): Promise<void> => {
    if (!next || loading) return;
    const version = generation.current;
    setLoading(true); setError('');
    try {
      const page = await service.estimates(search, next);
      if (generation.current !== version) return;
      setItems(current => [...current, ...page.items.filter(item => !current.some(existing => existing.Id === item.Id))]); setNext(page.next);
    } catch (error) { if (generation.current === version) setError(message(error)); }
    finally { if (generation.current === version) setLoading(false); }
  };
  const select = async (estimate: Estimate): Promise<void> => {
    if (loading || disabled) return;
    setLoading(true); setError('');
    try { const current = await service.estimate(estimate.Id); if (mounted.current) choose(current); }
    catch (error) { if (mounted.current) setError(message(error)); }
    finally { if (mounted.current) setLoading(false); }
  };
  return <section className="estimatePicker" aria-label="Select an estimate">
    <label htmlFor="estimateSuffix">Estimate Number</label><div className="estimateSearch"><span aria-hidden="true">EST-</span><input id="estimateSuffix" aria-label="Estimate Number suffix, following EST-" type="search" value={suffix} maxLength={255} disabled={disabled} onChange={event => { const value = estimateSuffix(event.target.value); if (value !== suffix) { generation.current++; setSuffix(value); } }} placeholder="Enter the number after EST-" /></div>
    {selected && <p className="notice">Selected: <strong>{selected.ProjectNumber} — {selected.FileLeafRef}</strong></p>}
    {loading && <p role="status">Loading estimates…</p>}
    <ErrorMessage error={error} />
    {error && <button type="button" disabled={loading || disabled} onClick={() => { if (next) more().catch(() => undefined); else setRetry(value => value + 1); }}>Retry estimates</button>}
    {!!items.length && <ul className="estimateResults">{items.map(item => <li key={item.Id}><button type="button" aria-pressed={selected?.Id === item.Id} disabled={disabled || loading} onClick={() => select(item).catch(() => undefined)}><strong>{item.ProjectNumber} — {item.FileLeafRef}</strong><span>{[item.Street, item.Suite_x0028_s_x0029_, item.City, item.State, item.ZipCode].filter(Boolean).join(', ') || 'Address not set'} · {item.Status || 'Status not set'}</span></button></li>)}</ul>}
    {search && !loading && !error && !items.length && <p>No matching unawarded Estimate Document Sets.</p>}
    {next && <button type="button" disabled={disabled || loading} onClick={() => more().catch(() => undefined)}>More estimates</button>}
  </section>;
}

export default function CreateJob({ method: initialMethod, metadata, config, service, editingEnabled, request, pending, keep, discard, busyNotice, report, onClose, onComplete }: {
  method: CreationMethod; metadata: CreationMetadata; config: OperationsConfig; service: OperationsData; editingEnabled: boolean;
  request: (action: () => void) => void; pending: boolean; keep: () => void; discard: () => void; busyNotice: boolean;
  report: (value?: DraftProtection) => void; onClose: () => void; onComplete: (id: number) => void;
}): React.ReactElement {
  const [method, setMethod] = React.useState(initialMethod);
  const [draft, setDraft] = React.useState(() => creationDefaults(metadata));
  const [estimate, setEstimate] = React.useState<Estimate>();
  const [error, setError] = React.useState('');
  const [busy, setBusy] = React.useState(false);
  const [outcome, setOutcome] = React.useState<CreateJobResult>();
  const submitting = React.useRef(false);
  const confirmation = React.useRef<HTMLHeadingElement>(null);
  const returnFocus = React.useRef<HTMLElement>();
  const readonly = !canEditOnDevice(editingEnabled);
  const dirty = !!estimate || !!outcome || JSON.stringify(draft) !== JSON.stringify(creationDefaults(metadata));
  React.useLayoutEffect(() => { report({ dirty, busy }); }, [report, dirty, busy]);
  React.useEffect(() => () => report(), [report]);
  React.useEffect(() => { if (pending) { returnFocus.current = document.activeElement as HTMLElement; confirmation.current?.focus(); } }, [pending]);
  const close = (): void => request(onClose);
  const finish = (result: CreateJobResult): void => {
    if (result.state === 'complete' && result.progress.job) { report(); onComplete(result.progress.job.Id); }
    else setOutcome(result);
  };
  const release = (): void => { submitting.current = false; setBusy(false); };
  const submit = async (action: 'create' | 'resume' | 'confirm'): Promise<void> => {
    if (submitting.current || (readonly && action !== 'confirm') || pending) return;
    if (action === 'create') {
      try { validateCreation(draft, metadata, config.jobsRoot); if (method === 'estimate' && !estimate) throw new Error('Select an estimate first.'); }
      catch (error) { setError(message(error)); return; }
    }
    submitting.current = true; setBusy(true); setError(''); report({ dirty: true, busy: true });
    try { finish(action === 'confirm' && outcome ? await service.confirmJobCreation(outcome.progress) : action === 'resume' && outcome ? await service.recoverJobCreation(outcome.progress) : await service.createJob(draft, estimate)); }
    catch (error) { setError(message(error)); }
    finally { release(); }
  };
  const changeMethod = (value: CreationMethod): void => {
    if (value === method) return;
    request(() => { setMethod(value); setDraft(creationDefaults(metadata)); setEstimate(undefined); setError(''); });
  };
  return <Modal open title="Create Job" className="createJobDialog" onClose={close} closeDisabled={busy} onEscape={() => { if (pending) { keep(); returnFocus.current?.focus(); } else close(); }} lockPage>
    {pending && <section className="notice" role="group" aria-labelledby="creationDiscard"><h3 id="creationDiscard" ref={confirmation} tabIndex={-1}>Unsaved job creation</h3><p>Keep editing or discard this draft and continue? Existing SharePoint items will not be deleted.</p><div className="actions"><button type="button" onClick={() => { keep(); returnFocus.current?.focus(); }}>Keep editing</button><button type="button" onClick={discard}>Discard changes</button></div></section>}
    {busyNotice && busy && <p role="status">Please wait for the current creation step to finish.</p>}
    {readonly && <p className="notice">{editingRestriction(editingEnabled)} Your draft is kept.</p>}
    <ErrorMessage error={error} />
    {outcome ? <section className="creationOutcome" aria-live="polite"><h3>{outcome.state === 'partial' ? 'Job setup unfinished' : 'Creation outcome unknown'}</h3><p>{outcome.message}</p><p>Verified steps: {outcome.progress.completed.join(' → ') || 'None'}</p>{outcome.progress.job && <p>Confirmed Document Set item ID: <strong>{outcome.progress.job.Id}</strong></p>}<p>Do not create the job again until its state is established. No items have been deleted or rolled back.</p><div className="actions"><a href={documentUrl(outcome.progress.folder, config.siteUrl)} target="_blank" rel="noreferrer" data-interception="off">Inspect job location ↗</a>{outcome.progress.estimate && <a href={documentUrl(outcome.progress.estimate.FileRef, config.siteUrl)} target="_blank" rel="noreferrer" data-interception="off">Inspect estimate ↗</a>}</div>{outcome.state === 'unknown' && <><p>Check created job only reads the requested location. It does not create another job or save metadata.</p><button type="button" disabled={busy} onClick={() => submit('confirm').catch(() => undefined)}>{busy ? 'Checking created job…' : 'Check created job'}</button></>}{outcome.state === 'partial' && outcome.progress.job && <button type="button" className="primary" disabled={busy || readonly} onClick={() => submit('resume').catch(() => undefined)}>{busy ? 'Checking and completing setup…' : 'Check and resume setup'}</button>}<button type="button" disabled={busy} onClick={close}>Back to Operations Home</button></section> : <>
      <div className="creationMethods" role="group" aria-label="Creation method"><button type="button" aria-pressed={method === 'manual'} disabled={busy} onClick={() => changeMethod('manual')}>Enter all details manually</button><button type="button" aria-pressed={method === 'estimate'} disabled={busy || !metadata.estimateAvailable} onClick={() => changeMethod('estimate')}>Use an existing estimate</button></div>
      {!metadata.estimateAvailable && <p className="muted">{metadata.estimateExplanation}</p>}
      {method === 'estimate' && <EstimatePicker service={service} selected={estimate} disabled={busy || readonly} choose={value => request(() => { setEstimate(value); setDraft(current => ({ ...current, ...estimateAddress(value) })); setError(''); })} />}
      <form className="createJobForm" onSubmit={event => { event.preventDefault(); submit('create').catch(() => undefined); }}>
        <div className="creationFields">{creationFields.map(name => {
          const field = metadata.fields[name], id = `create-${name}`, amount = name === 'BaseContractAmount';
          return <label key={name} htmlFor={id}>{field.label}{field.required ? ' *' : ''}
            {field.choices ? <select id={id} value={draft[name]} required={field.required} disabled={busy || readonly || field.readOnly} onChange={event => setDraft(current => ({ ...current, [name]: event.target.value }))}><option value="" disabled={field.required}>Choose {field.label}</option>{field.choices.map(choice => <option key={choice} value={choice}>{choice}</option>)}</select> : <input id={id} type={amount ? 'number' : 'text'} inputMode={amount ? 'decimal' : undefined} value={draft[name]} required={field.required} disabled={busy || readonly || field.readOnly} maxLength={field.maxLength} min={amount ? Math.max(0, field.minimum ?? 0) : undefined} max={amount ? field.maximum : undefined} step={amount ? field.decimals === undefined ? 'any' : Math.pow(10, -field.decimals) : undefined} onChange={event => setDraft(current => ({ ...current, [name]: event.target.value }))} />}
          </label>;
        })}</div>
        <p>Status: <strong>1 Drafting</strong></p><p className="folderPreview">Folder name: <strong>{folderName(draft)}</strong></p><p className="muted">* Required. Other job fields retain SharePoint defaults.</p>
        <div className="actions"><button className="primary" type="submit" disabled={busy || readonly || (method === 'estimate' && !estimate)}>{busy ? 'Creating and verifying job…' : 'Create Job'}</button><button type="button" disabled={busy} onClick={close}>Cancel</button></div>
      </form>
    </>}
  </Modal>;
}
