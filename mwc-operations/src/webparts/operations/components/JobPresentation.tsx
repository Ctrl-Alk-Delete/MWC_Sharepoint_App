import * as React from 'react';
import type { Job } from '../data/models';
import { directionsUrl, jobName } from '../data/rules';

export function Directions({ job, text = false }: { job: Job; text?: boolean }): React.ReactElement {
  const url = directionsUrl(job);
  return url ? <a className="directions" href={url} target="_blank" rel="noreferrer" aria-label={`Directions to ${jobName(job)} (opens new tab)`}>
    <svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" strokeWidth="1.8" aria-hidden="true"><path d="M20 10c0 6-8 12-8 12S4 16 4 10a8 8 0 1 1 16 0Z" /><circle cx="12" cy="10" r="2.5" /></svg>
    {text && <span>Directions ↗</span>}
  </a> : <span className="muted">Address unavailable</span>;
}

export function ExpandableNote({ text, label }: { text?: string; label: string }): React.ReactElement {
  const [expanded, setExpanded] = React.useState(false);
  const id = React.useId();
  if (!text?.trim()) return <span className="muted">Not set</span>;
  return <div className="noteExcerpt"><p id={id} className={expanded ? 'preserve' : 'clamped preserve'}>{text}</p>
    <button type="button" className="textButton small" aria-expanded={expanded} aria-controls={id} aria-label={`${expanded ? 'Show less' : 'Show more'} ${label}`} onClick={() => setExpanded(value => !value)}>{expanded ? 'Show less' : 'Show more'}</button>
  </div>;
}
