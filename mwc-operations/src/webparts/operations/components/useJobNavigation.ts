import * as React from 'react';
import type { DraftProtection, WorkspaceController } from './WorkspaceSession';

interface Entry { position: number; home: string; pushed: boolean; }
const key = '__mwcOperationsJob';
function route(): string | undefined { return new URL(window.location.href).searchParams.get('jobId') ?? undefined; }
function homeUrl(): string { const url = new URL(window.location.href); url.searchParams.delete('jobId'); return url.href; }
function marker(): Entry | undefined { return (window.history.state as Record<string, Entry> | undefined)?.[key]; }
function write(method: 'pushState' | 'replaceState', entry: Entry, url: string): void {
  window.history[method]({ ...window.history.state, [key]: entry }, '', url);
}

export function useJobNavigation(enabled: boolean, controller: React.MutableRefObject<WorkspaceController | undefined>, protection: React.MutableRefObject<DraftProtection>): {
  selected?: string; open: (id: number) => void; close: () => void;
} {
  const [selected, setSelected] = React.useState(route);
  const accepted = React.useRef({ entry: marker(), url: window.location.href });
  const restoration = React.useRef<(() => void)>();
  const bypass = React.useRef(false);
  React.useEffect(() => {
    if (!enabled) return;
    const home = homeUrl();
    const entry = marker();
    const initial = entry?.home === home ? entry : { home, position: 0, pushed: false };
    write('replaceState', initial, window.location.href);
    accepted.current = { entry: initial, url: window.location.href };
    const onPop = (): void => {
      if (restoration.current) { const after = restoration.current; restoration.current = undefined; after(); return; }
      const target = marker();
      const previous = accepted.current;
      const accept = (): void => { accepted.current = { entry: target, url: window.location.href }; setSelected(route()); };
      if (bypass.current) { bypass.current = false; accept(); return; }
      if ((protection.current.dirty || protection.current.busy) && target && previous.entry && target.home === previous.entry.home) {
        const delta = previous.entry.position - target.position;
        if (delta) {
          restoration.current = () => controller.current?.leave(() => { bypass.current = true; window.history.go(-delta); });
          window.history.go(delta);
          return;
        }
      }
      accept();
    };
    window.addEventListener('popstate', onPop);
    return () => window.removeEventListener('popstate', onPop);
  }, [enabled, controller, protection]);
  const open = React.useCallback((id: number): void => {
    const action = (): void => {
      const current = marker() || { home: homeUrl(), position: 0, pushed: false };
      const url = new URL(window.location.href); url.searchParams.set('jobId', String(id));
      const entry = { home: current.home, position: current.position + 1, pushed: true };
      write('pushState', entry, url.href); accepted.current = { entry, url: url.href }; setSelected(String(id));
    };
    if (controller.current) controller.current.leave(action); else action();
  }, [controller]);
  const close = React.useCallback((): void => {
    const current = marker();
    if (current?.pushed) { bypass.current = true; window.history.back(); return; }
    const url = new URL(window.location.href); url.searchParams.delete('jobId');
    const entry = { home: url.href, position: current?.position || 0, pushed: false };
    write('replaceState', entry, url.href); accepted.current = { entry, url: url.href }; setSelected(undefined);
  }, []);
  return { selected, open, close };
}
