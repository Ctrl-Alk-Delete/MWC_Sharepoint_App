import * as React from 'react';
import type { IOperationsProps } from './IOperationsProps';
import { PageFooter, usePage, useReadOnly } from './common';
import { jobName, safeUrl, workspaceUrl } from '../data/rules';
import { Directions, ExpandableNote } from './JobPresentation';

export default function Home({ config, service }: IOperationsProps): React.ReactElement {
  const [input, setInput] = React.useState('');
  const [search, setSearch] = React.useState('');
  const [completed, setCompleted] = React.useState(false);
  const narrow = useReadOnly();
  const loader = React.useCallback((next?: string) => service.jobs(search, completed, next), [service, search, completed]);
  const page = usePage(loader);
  return <>
    <header className="homeHeading"><div><span className="eyebrow">MIDWEST WOODCRAFTERS</span><h1>Operations Home</h1></div><p>Find a job or go straight to your workflow.</p></header>
    <div className="navigationStrip">
      <nav aria-label="Workflows"><strong>Workflows</strong>{config.workflowLinks.map(link => <a key={link.key} href={safeUrl(link.url, config.siteUrl)}>{link.label} ↗</a>)}</nav>
      <nav aria-label="Reference links"><strong>Reference</strong>{config.referenceLinks.map(link => <a key={link.key} href={safeUrl(link.url, config.siteUrl)}>{link.label} ↗</a>)}</nav>
    </div>
    <section className="panel" aria-labelledby="jobsHeading">
      <div className="sectionHeading"><h2 id="jobsHeading">Find a Job</h2><label className="check"><input type="checkbox" checked={completed} onChange={event => setCompleted(event.target.checked)} /> Include completed jobs</label></div>
      <form className="search" onSubmit={event => { event.preventDefault(); if (input.trim() === search) page.reload(); else setSearch(input.trim()); }}>
        <label htmlFor="jobSearch">Job Name or Job Number</label><div><input id="jobSearch" type="search" value={input} maxLength={255} placeholder="Enter a job number or the beginning of a job name" onChange={event => setInput(event.target.value)} /><button type="submit" className="primary">Search jobs</button>{search && <button type="button" onClick={() => { setInput(''); setSearch(''); }}>Clear</button>}</div>
      </form>
      {narrow ? <div className="jobCards">{page.items.map(job => <article className="jobCard" key={job.Id}>
        <div className="sectionHeading"><span>Job {job.Job_x0020_Number || 'Number missing'}</span><Directions job={job} /></div>
        <h3><a className="jobLink" href={workspaceUrl(config, job.Id)}>{jobName(job)}</a></h3><span className="status">{job.Status || 'Not set'}</span>
        <dl className="classifications"><div><dt>Quartz</dt><dd>{job.Quartz || 'Not set'}</dd></div><div><dt>Tax</dt><dd>{job.Tax || 'Not set'}</dd></div><div><dt>In-Walls</dt><dd>{job.In_x002d_Wall || 'Not set'}</dd></div></dl>
        <strong>Job-level Note</strong><ExpandableNote text={job.Note} label={`job-level note for ${jobName(job)}`} />
      </article>)}</div> : <div className="tableScroll" tabIndex={0} aria-label="Jobs table">
        <table className="jobsTable"><caption className="srOnly">{completed ? 'All jobs' : 'Jobs excluding completed jobs'}</caption><thead><tr>{['Job Number', 'Job Name', 'Status', 'Quartz', 'Tax', 'In-Walls', 'Note', 'Directions'].map(label => <th key={label} scope="col">{label}</th>)}</tr></thead>
          <tbody>{page.items.map(job => <tr key={job.Id}>
            <td>{job.Job_x0020_Number || 'Missing number'}</td><td><a className="jobLink" href={workspaceUrl(config, job.Id)}>{jobName(job)}</a><span className="subtle">View job &amp; files →</span></td>
            <td><span className="status">{job.Status || 'Not set'}</span></td><td>{job.Quartz || 'Not set'}</td><td>{job.Tax || 'Not set'}</td><td>{job.In_x002d_Wall || 'Not set'}</td>
            <td><ExpandableNote text={job.Note} label={`job-level note for ${jobName(job)}`} /></td><td><Directions job={job} /></td>
          </tr>)}</tbody>
        </table>
      </div>}
      {!page.loading && !page.error && !page.items.length && <p className="empty">No matching jobs. Try a full Job Number or the beginning of a Job Name.</p>}
      <PageFooter {...page} />
    </section>
  </>;
}
