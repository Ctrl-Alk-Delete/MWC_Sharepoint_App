import * as React from 'react';
import type { DocumentItem, Job, OperationsData } from '../data/models';
import { ErrorMessage, message } from './common';

export default function FileShare({ job, file, service, onClose }: {
  job: Job; file: DocumentItem; service: OperationsData; onClose: () => void;
}): React.ReactElement {
  const [url, setUrl] = React.useState<string>();
  const [error, setError] = React.useState('');
  const [loading, setLoading] = React.useState(true);
  const [revision, setRevision] = React.useState(0);
  React.useEffect(() => {
    let active = true;
    setUrl(undefined); setError(''); setLoading(true);
    service.sharingDialogUrl(job, file).then(value => { if (active) setUrl(value); })
      .catch(error => { if (active) { setError(message(error)); setLoading(false); } });
    return () => { active = false; };
  }, [job, file, service, revision]);
  const failed = (): void => { setUrl(undefined); setLoading(false); setError('The SharePoint sharing dialog could not be displayed here. Retry, or return to the job.'); };
  return <div className="fileShare">
    <p className="preserve">{file.FileLeafRef}</p>
    {loading && <p role="status">Loading SharePoint sharing dialog…</p>}
    <ErrorMessage error={error} />
    {url && <iframe key={revision} className="sharingFrame" title={`Share ${file.FileLeafRef} in SharePoint`} src={url} onLoad={() => setLoading(false)} onError={failed} />}
    <div className="actions">{url && <button type="button" onClick={failed}>Dialog not displaying?</button>}
      {error && <button type="button" onClick={() => setRevision(value => value + 1)}>Retry</button>}
      <button type="button" onClick={onClose}>Back to job</button>
    </div>
  </div>;
}
