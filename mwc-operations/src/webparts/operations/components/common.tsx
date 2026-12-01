import * as React from 'react';
import type { Page } from '../data/models';
import { NARROW_LAYOUT_WIDTH } from '../data/rules';
export const message = (error: unknown): string => error instanceof Error ? error.message : 'Unable to complete the request. Please retry.';
export function ErrorMessage({ error }: { error: string }): React.ReactElement {
  return error ? <div className="error" role="alert">{error}</div> : <></>;
}
export function useNarrowLayout(): boolean {
  const [narrow, setNarrow] = React.useState(() => window.matchMedia(`(max-width: ${NARROW_LAYOUT_WIDTH}px)`).matches);
  React.useEffect(() => {
    const query = window.matchMedia(`(max-width: ${NARROW_LAYOUT_WIDTH}px)`);
    const update = (): void => setNarrow(query.matches);
    update(); query.addEventListener('change', update);
    return () => query.removeEventListener('change', update);
  }, []);
  return narrow;
}
export function usePage<T extends { Id: number }>(loader: (next?: string) => Promise<Page<T>>, automatic?: { limit: number; paused: boolean }): {
  items: T[]; loading: boolean; error: string; next?: string; more: () => Promise<void>; reload: () => void; update: (item: T) => void;
} {
  const [items, setItems] = React.useState<T[]>([]);
  const [next, setNext] = React.useState<string>();
  const [loading, setLoading] = React.useState(false);
  const [error, setError] = React.useState('');
  const [revision, setRevision] = React.useState(0);
  const generation = React.useRef(0);
  const lock = React.useRef(false);
  const received = React.useRef(0);
  const savedItems = React.useRef(new Map<number, T>());
  const unlock = (): void => { lock.current = false; };
  React.useEffect(() => {
    const current = ++generation.current;
    received.current = 0;
    savedItems.current.clear();
    lock.current = true; setLoading(true); setError(''); setItems([]); setNext(undefined);
    loader().then(page => {
      if (current === generation.current) { received.current = page.items.length; setItems(Array.from(new Map(page.items.map(item => [item.Id, item])).values())); setNext(page.next); }
    }).catch(error => { if (current === generation.current) setError(message(error)); })
      .finally(() => { if (current === generation.current) { setLoading(false); unlock(); } });
    return () => { generation.current++; };
  }, [loader, revision]);
  const more = async (): Promise<void> => {
    if (!next || lock.current) return;
    lock.current = true; setLoading(true); setError('');
    const current = generation.current;
    try {
      const page = await loader(next);
      if (current === generation.current) {
        received.current += page.items.length;
        setItems(previous => Array.from(new Map(previous.concat(page.items).map(item => [item.Id, savedItems.current.get(item.Id) || item] as const)).values()));
        setNext(page.next);
      }
    } catch (error) { if (current === generation.current) setError(message(error)); }
    finally { if (current === generation.current) { setLoading(false); unlock(); } }
  };
  React.useEffect(() => {
    if (automatic && !automatic.paused && received.current < automatic.limit && next && !loading && !error) more().catch(() => undefined);
  });
  return { items, next, loading, error, more, reload: () => setRevision(value => value + 1),
    update: item => { savedItems.current.set(item.Id, item); setItems(previous => previous.map(current => current.Id === item.Id ? item : current)); } };
}
export function dateLabel(value?: string): string {
  return value ? new Date(value).toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' }) : 'Not scheduled';
}
export function PageFooter({ loading, next, more, error, reload, items }: {
  loading: boolean; next?: string; more: () => Promise<void>; error: string; reload: () => void; items?: unknown[];
}): React.ReactElement {
  return <div className="pageFooter">{loading && <span role="status">{items?.length ? 'Loading more…' : 'Loading…'}</span>}<ErrorMessage error={error} />
    {error && !next && <button type="button" onClick={reload} disabled={loading}>Retry loading</button>}
    {next && <button type="button" onClick={more} disabled={loading}>{error ? 'Retry load more' : 'Load more'}</button>}</div>;
}
