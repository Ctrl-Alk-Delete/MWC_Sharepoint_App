import * as React from 'react';
import type { IOperationsProps } from './IOperationsProps';
import { dateLabel, PageFooter, usePage } from './common';
import { safeUrl, workspaceUrl } from '../data/rules';
export default function Home({ config, service }: IOperationsProps): React.ReactElement {
  const [input, setInput] = React.useState('');
  const [search, setSearch] = React.useState('');
  const [completed, setCompleted] = React.useState(false);
  const loader = React.useCallback((next?: string) => service.jobs(search, completed, next), [service, search, completed]);
  const page = usePage(loader);
  return <>
    <header className="hero"><span className="eyebrow">MIDWEST WOODCRAFTERS · OPERATIONS</span><h1>Find your job. Keep work moving.</h1><p>Job information, documents, and the tools your team uses every day.</p></header>
    <section className="panel" aria-labelledby="jobsHeading"><div className="sectionHeading"><div><span className="eyebrow">START HERE</span><h2 id="jobsHeading">Find a Job</h2></div><label className="check"><input type="checkbox" checked={completed} onChange={event => setCompleted(event.target.checked)} /> Include completed jobs</label></div>
      <form className="search" onSubmit={event => { event.preventDefault(); if (input.trim() === search) page.reload(); else setSearch(input.trim()); }}>
        <label htmlFor="jobSearch">Job Name or Job Number</label><div><input id="jobSearch" type="search" value={input} maxLength={255} placeholder="Enter a job number or the beginning of a job name" onChange={event => setInput(event.target.value)} /><button type="submit" className="primary">Search jobs</button>{search && <button type="button" onClick={() => { setInput(''); setSearch(''); }}>Clear</button>}</div>
      </form>
      <div className="tableScroll" tabIndex={0} aria-label="Jobs table, scroll horizontally if needed"><table><caption className="srOnly">{completed ? 'All jobs' : 'Jobs excluding completed jobs'}</caption><thead><tr><th scope="col">Job Number</th><th scope="col">Job Name</th><th scope="col">Status</th><th scope="col">Installation Date</th></tr></thead><tbody>{page.items.map(job => <tr key={job.Id}><td>{job.Job_x0020_Number || 'Missing number'}</td><td><a className="jobLink" href={workspaceUrl(config, job.Id)}>{job.Job_x0020_Name || `Unnamed job ${job.Id}`}</a><span className="subtle">View job &amp; files →</span></td><td><span className="status">{job.Status || 'Not set'}</span></td><td>{job.FieldValuesAsText?.Install_x0020_Date || dateLabel(job.Install_x0020_Date)}</td></tr>)}</tbody></table></div>
      {!page.loading && !page.error && !page.items.length && <p className="empty">No matching jobs. Try a full Job Number or the beginning of a Job Name.</p>}<PageFooter {...page} />
    </section>
    <section aria-labelledby="workflowsHeading"><div className="sectionHeading"><div><span className="eyebrow">KEEP WORK MOVING</span><h2 id="workflowsHeading">Workflows</h2></div></div><nav className="cards" aria-label="Workflows">{config.workflowLinks.map((link, index) => <a key={link.key} href={safeUrl(link.url, config.siteUrl)} className="workflowCard"><span className="cardNumber">0{index + 1}</span><strong>{link.label}</strong><span>Open SharePoint view ↗</span></a>)}</nav></section>
    <section className="panel" aria-labelledby="referencesHeading"><h2 id="referencesHeading">Reference Library</h2><nav className="referenceLinks" aria-label="Reference links">{config.referenceLinks.map(link => <a key={link.key} href={safeUrl(link.url, config.siteUrl)}>{link.label} ↗</a>)}</nav></section>
  </>;
}
