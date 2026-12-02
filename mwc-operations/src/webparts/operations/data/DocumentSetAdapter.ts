import type { DocumentSetAdapter } from './creationModels';
import { safeUrl } from './rules';

interface Context {
  get_web(): { getFolderByServerRelativeUrl(path: string): object; getList(path: string): { get_contentTypes(): { getById(id: string): { get_id(): object } } } };
  load(value: object): void;
  executeQueryAsync(success: () => void, failure: (_sender: unknown, error: { get_message(): string }) => void): void;
  dispose?(): void;
}
interface SharePointSdk {
  ClientContext: new (site: string) => Context;
  DocumentSet: { DocumentSet: { create(context: Context, parent: object, name: string, contentType: object): { get_value(): string } } };
}
type Host = Window & { SP?: Partial<SharePointSdk>; Type?: unknown };
const scripts = new Map<string, Promise<void>>();
function load(url: string): Promise<void> {
  if (!scripts.has(url)) scripts.set(url, new Promise<void>((resolve, reject) => {
    const script = document.createElement('script'); script.src = url; script.async = false;
    script.onload = () => resolve();
    script.onerror = () => { scripts.delete(url); script.remove(); reject(new Error('SharePoint Document Set support could not be loaded. No job was created.')); };
    document.head.appendChild(script);
  }));
  return scripts.get(url)!;
}

// Never substitute an ordinary folder/content-type conversion for native creation.
export class NativeDocumentSetAdapter implements DocumentSetAdapter {
  private preparation?: Promise<void>;
  public constructor(private readonly siteUrl: string) {}
  public prepare(): Promise<void> {
    if (!this.preparation) this.preparation = (async () => {
      const host = window as Host;
      if (host.SP?.DocumentSet?.DocumentSet?.create) return;
      await load(safeUrl(`${this.siteUrl}/_layouts/15/init.js`, this.siteUrl));
      if (!host.Type) await load(safeUrl(`${this.siteUrl}/_layouts/15/MicrosoftAjax.js`, this.siteUrl));
      if (!host.SP?.ClientContext) {
        await load(safeUrl(`${this.siteUrl}/_layouts/15/sp.runtime.js`, this.siteUrl));
        await load(safeUrl(`${this.siteUrl}/_layouts/15/sp.js`, this.siteUrl));
      }
      await load(safeUrl(`${this.siteUrl}/_layouts/15/sp.documentmanagement.js`, this.siteUrl));
      if (!host.SP?.DocumentSet?.DocumentSet?.create) throw new Error('Native Document Set creation is unavailable. No job was created.');
    })().catch(error => { this.preparation = undefined; throw error; });
    return this.preparation;
  }
  public async create(siteUrl: string, root: string, name: string, contentTypeId: string, beforeWrite: () => void): Promise<string> {
    if (siteUrl !== this.siteUrl) throw new Error('Invalid Document Set source web.');
    await this.prepare();
    const sdk = (window as Host).SP as SharePointSdk;
    const context = new sdk.ClientContext(siteUrl);
    try {
      const type = context.get_web().getList(root).get_contentTypes().getById(contentTypeId);
      context.load(type);
      await new Promise<void>((resolve, reject) => context.executeQueryAsync(resolve, (_sender, error) => reject(new Error(error.get_message()))));
      const result = sdk.DocumentSet.DocumentSet.create(context, context.get_web().getFolderByServerRelativeUrl(root), name, type.get_id());
      beforeWrite();
      return await new Promise<string>((resolve, reject) => context.executeQueryAsync(() => resolve(result.get_value()), (_sender, error) => reject(new Error(error.get_message()))));
    } finally { context.dispose?.(); }
  }
}
