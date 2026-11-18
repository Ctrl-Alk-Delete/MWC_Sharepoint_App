import * as React from 'react';
import type { IOperationsProps } from './IOperationsProps';
import type { Job, Metadata } from '../data/models';
import { safeUrl, workflowUrl } from '../data/rules';
import { ErrorMessage, message } from './common';
import FileBrowser from './FileBrowser';
import NotesPanel from './NotesPanel';
import JobHeader from './JobHeader';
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
    <a className="backLink" href={safeUrl(config.homePageUrl, config.siteUrl)}>← Back to Operations Home</a>
    {error && <><ErrorMessage error={error} /><button type="button" onClick={() => setRevision(value => value + 1)}>Retry loading job</button></>}
    {!job && !error && <p role="status">Loading job workspace…</p>}
    {job && <><JobHeader {...props} job={job} metadata={metadata} metadataError={metadataError} refreshed={setJob} />
      <FileBrowser key={job.Id} job={job} service={service} config={config} />

      <NotesPanel job={job} service={service} config={config} readonly={readonly} metadata={metadata} associationError={associationError} associationReady={associationReady} />
      <section className="panel"><h2>Related Workflows</h2><p>Open existing SharePoint views for this job.</p><nav className="referenceLinks" aria-label="Job-related workflows">{config.workflowLinks.filter(link => link.jobField).map(link => job.Job_x0020_Number ? <a key={link.key} href={workflowUrl(link.url, config.siteUrl, job.Job_x0020_Number, link.jobField)}>{link.label} ↗</a> : <span key={link.key}>{link.label} — Job Number required</span>)}</nav></section>
    </>}
  </>;
}
