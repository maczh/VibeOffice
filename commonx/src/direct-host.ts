import { createIndexedDbDraftStore, createUrlReadProvider, openLocalDocument, saveLocalDocument, type DraftStore, type EditorMount, type LocalDocument, type LocalDraft } from './index.js';
import { mountLegacyEngineDocument } from './direct-engine.js';

export interface DirectHostOptions {
  editor: 'wordx' | 'excelx' | 'pptx';
  engine: { url: string | URL; launch?: 'new' | 'sample' };
  title?: string;
  accept: Record<string, string[]>;
  allowedRemoteOrigins?: readonly string[];
  draftStore?: DraftStore<Blob>;
  onDraftSaved?: (draft: LocalDraft<Blob>) => void;
  onTitleChange?: (title: string) => void;
  onOpenFile?: (signal: AbortSignal) => Promise<LocalDocument | null>;
  onOpenUrl?: (url: string, signal: AbortSignal) => Promise<LocalDocument | null>;
  initialFile?: File;
  initialDocument?: LocalDocument;
  onSaveFile?: (name: string, blob: Blob, current?: LocalDocument, signal?: AbortSignal, operation?: SaveFileOperation) => Promise<LocalDocument | void | null>;
  onEngineReady?: (restore: (draft: LocalDraft<Blob>) => void) => void;
  onDraftsAvailable?: (drafts: LocalDraft<Blob>[], restore: (draft: LocalDraft<Blob>) => void, discard: (id: string) => Promise<void>) => void;
  configureRuntime?: (runtime: Window) => void;
  skipLegacyScripts?: readonly string[];
  beforeLegacyScript?: (runtime: Window, script: URL) => void | (() => void);
  shellOwnedByReact?: boolean;
}

/** Context passed to host save callbacks so Save As never silently becomes an in-place remote overwrite. */
export interface SaveFileOperation { saveAs: boolean }

type EngineHooks = {
  open?: (file: File, options?: Record<string, unknown>) => Promise<void> | void;
  close?: () => Promise<boolean> | boolean;
  current?: () => unknown;
  isDirty?: (document: unknown) => boolean;
  message?: (text: string) => void;
};

const directMounts = new WeakSet<EditorMount>();
export function isDirectEngineMount(mount?: EditorMount): boolean {
  return !!mount && directMounts.has(mount);
}

/** Mount the existing engine in the host document and route file operations without postMessage. */
export function createDirectEngineBridge(options: DirectHostOptions): EditorMount {
  const store = options.draftStore ?? createIndexedDbDraftStore<Blob>();
  const mount: EditorMount = async ({ host, signal }) => {
    const view = host.ownerDocument.defaultView;
    if (!view) throw new Error('The editor host document has no window');
    const source = new URL(options.engine.url, view.location.href);
    if (source.origin !== view.location.origin) throw new TypeError('The editor runtime must be served from the host origin');
    const remoteOrigins = options.allowedRemoteOrigins ?? [view.location.origin];
    const allowedRemoteOrigins = new Set(remoteOrigins.map((origin) => new URL(origin).origin));
    const urlProvider = createUrlReadProvider(remoteOrigins, view.fetch.bind(view));
    let disposed = false;
    // A mount can contain several open documents. Associate a picker result only
    // when the engine reports which document actually opened that File.
    const opening = new WeakMap<File, LocalDocument>();
    const bindings = new WeakMap<object, LocalDocument>();
    let hooks: EngineHooks | undefined;
    let stopEngine: void | (() => void);
    let latestDraftUpdate: { editor: string; drafts: LocalDraft<Blob>[]; restore(draft: LocalDraft<Blob>): void; discard(id: string): Promise<void> } | undefined;
    const live = () => !disposed && !signal.aborted;
    const cancelled = () => new view.DOMException('The editor mount was cancelled', 'AbortError');
    // Only files created by this mount's recovery flow can claim a persisted draft.
    type DraftReceipt = Pick<LocalDraft<Blob>, 'id' | 'editor' | 'updatedAt' | 'storageRevision'> & { storageId?: string };
    const recoveryFiles = new WeakMap<File, DraftReceipt>();
    // Keep only metadata, not the potentially large snapshot. A save can finish
    // while the document's draft transaction is still in flight.
    const receipts = new WeakMap<object, Promise<DraftReceipt | undefined>>();
    const restore = (draft: LocalDraft<Blob>) => {
      if (!live()) return;
      if (!isDraft(draft, options.editor)) throw new TypeError(`Invalid ${options.editor} draft`);
      if (!hooks?.open) return;
      const file = new File([draft.snapshot], draft.name, { type: draft.snapshot.type });
      const { id, editor, updatedAt, storageRevision } = draft;
      recoveryFiles.set(file, { id, editor, updatedAt, ...(storageRevision !== undefined ? { storageRevision } : {}) });
      void hooks.open(file, { draft: true, name: draft.name, saved: false, lossState: draft.lossState });
    };
    let listRevision = 0;
    const publishDrafts = async () => {
      const revision = ++listRevision;
      const drafts = await store.list(options.editor, signal);
      if (!live() || revision !== listRevision) return;
      const update = {
        editor: options.editor,
        drafts,
        restore(draft: LocalDraft<Blob>) {
          if (latestDraftUpdate === update && drafts.includes(draft)) restore(draft);
        },
        async discard(id: string) {
          if (!live() || latestDraftUpdate !== update) return;
          const draft = drafts.find(item => item.id === id);
          if (!draft) return;
          await store.remove(id, signal, draft);
          if (live()) await publishDrafts();
        },
      };
      const recoveryWindow = view as Window & { __vibeofficeDraftRecoveries?: Record<string, typeof update> };
      (recoveryWindow.__vibeofficeDraftRecoveries ??= {})[options.editor] = update;
      latestDraftUpdate = update;
      options.onDraftsAvailable?.(drafts, update.restore, update.discard);
      if (!live() || revision !== listRevision) return;
      view.dispatchEvent(new view.CustomEvent('vibeoffice-drafts-update', { detail: update }));
    };
    const template = source.searchParams.get('template');
    const save = async (name: string, blob: Blob, saveAs: boolean) => {
      if (!live()) throw new DOMException('The editor mount was cancelled', 'AbortError');
      const active = hooks?.current?.();
      const owner = active && typeof active === 'object' ? active : undefined;
      const current = owner ? bindings.get(owner) : undefined;
      const result = options.onSaveFile
        ? await options.onSaveFile(name, blob, current, signal, saveAs ? { saveAs: true } : undefined)
        : await saveLocalDocument(saveAs ? { file: new File([], name) } : current ?? { file: new File([], name) }, blob, name, view, signal);
      if (!live()) throw new DOMException('The editor mount was cancelled', 'AbortError');
      if (result === null) return 'cancelled';
      if (result && owner) bindings.set(owner, result);
      return 'saved';
    };
    const runtime = {
      editor: options.editor,
      launch: options.engine.launch === 'sample' ? null : template ? { template } : { new: true },
      async open() {
        if (!live()) return;
        const file = options.onOpenFile ? await options.onOpenFile(signal) : await openLocalDocument(options.accept, view, signal);
        if (!file || !live() || (hooks?.close && !(await hooks.close())) || !live()) return;
        opening.set(file.file, file);
        await hooks?.open?.(file.file);
      },
      async openUrl(value: string) {
        if (!live()) return;
        const url = new URL(value);
        if (!['http:', 'https:'].includes(url.protocol) || url.username || url.password) throw new TypeError('Only credential-free HTTP and HTTPS document URLs can be opened');
        if (!allowedRemoteOrigins.has(url.origin)) throw new TypeError('URL origin is not allowed');
        const file = options.onOpenUrl
          ? await options.onOpenUrl(url.href, signal)
          : await urlProvider.read(url.href, signal).then(({ file: remoteFile, blob }) => ({
            file: new File([blob], remoteFile.name, { type: remoteFile.mimeType || blob.type }),
            remote: { provider: urlProvider, file: remoteFile },
          }));
        if (!file || !live() || (hooks?.close && !(await hooks.close())) || !live()) return;
        opening.set(file.file, file);
        await hooks?.open?.(file.file, { url: url.href });
      },
      save(name: string, blob: Blob) { return save(name, blob, false); },
      saveAs(name: string, blob: Blob) { return save(name, blob, true); },
      documentOpened(file: File, owner: object) {
        if (!live() || !owner) return;
        const source = opening.get(file);
        opening.delete(file);
        if (source) bindings.set(owner, source);
        else bindings.delete(owner);
        const receipt = recoveryFiles.get(file);
        recoveryFiles.delete(file);
        if (receipt) receipts.set(owner, Promise.resolve(receipt));
        else receipts.delete(owner);
        return receipt?.id;
      },
      async saveDraft(draft: LocalDraft<Blob>, owner?: object) {
        if (!live() || !isDraft(draft, options.editor)) return;
        const { id, editor, updatedAt } = draft;
        // Serialize this document's writes so a second autosave follows any
        // conflict copy created by the first, not the original shared ID.
        const previous = owner && receipts.get(owner);
        const pending = (async (): Promise<DraftReceipt> => {
          const prior = await previous;
          if (!live()) throw cancelled();
          const expected = prior?.id === id ? prior : undefined;
          const target = expected?.storageId ?? id;
          const result = await store.put({ ...draft, id: target }, signal, expected);
          const storageId = typeof result === 'object' ? result.id : target;
          const storageRevision = typeof result === 'object' ? result.storageRevision : result;
          return { id, storageId, editor, updatedAt, ...(typeof storageRevision === 'string' ? { storageRevision } : {}) };
        })();
        // Failed writes must not poison subsequent autosaves or lose the last receipt.
        if (owner) receipts.set(owner, pending.catch(() => previous));
        const { storageId, ...receipt } = await pending;
        if (live()) {
          options.onDraftSaved?.({ ...draft, ...receipt, id: storageId ?? id });
          await publishDrafts();
        }
      },
      async removeDraft(id: string, owner?: object) {
        if (!live()) return;
        const pending = owner && receipts.get(owner);
        const expected = await pending;
        if (!live() || (owner && (expected?.id !== id || receipts.get(owner) !== pending))) return;
        if (owner) receipts.delete(owner);
        await store.remove(expected?.storageId ?? id, signal, expected);
        if (live()) await publishDrafts();
      },
      titleChanged(title: string) {
        if (live()) options.onTitleChange?.(title);
      },
      ready(_app: string, mountedHooks: EngineHooks) {
        if (!live()) return;
        hooks = mountedHooks;
        const initial = options.initialDocument ?? (options.initialFile ? { file: options.initialFile } : undefined);
        if (initial) {
          opening.set(initial.file, initial);
          void mountedHooks.open?.(initial.file, { initial: true });
        }
        options.onEngineReady?.(restore);
        void publishDrafts().catch((error: unknown) => { if (live()) console.warn(`${options.editor} draft list:`, error); });
      },
    };
    const cleanupDocument = await mountLegacyEngineDocument(source, { host, signal, directHost: runtime, ...(options.skipLegacyScripts ? { skipLegacyScripts: options.skipLegacyScripts } : {}), ...(options.beforeLegacyScript ? { beforeLegacyScript: options.beforeLegacyScript } : {}), ...(options.shellOwnedByReact ? { shellOwnedByReact: true } : {}) });
    if (!live()) { cleanupDocument(); throw cancelled(); }
    const root = host.querySelector<HTMLElement>('[data-vibeoffice-engine-root]');
    const runtimeWindow = view as Window & { L?: { app?: { mount?: (element: HTMLElement) => void | (() => void) | Promise<void | (() => void)>; newDocument?: () => void; newWorkbook?: () => void; newPresentation?: () => void }; ui?: { exec?(id: string): unknown; searchResults?(query: string, layout: string): unknown[]; searchRemember?(id: string): void } } };
    if (!root || !runtimeWindow.L?.app?.mount) { cleanupDocument(); throw new Error(`The ${options.editor} runtime does not expose a direct mount API`); }
    try {
      options.configureRuntime?.(runtimeWindow);
    } catch (error) {
      cleanupDocument();
      throw error;
    }
    if (!live()) { cleanupDocument(); throw cancelled(); }
    root.dispatchEvent(new CustomEvent('vibeoffice-engine-runtime-ready', { bubbles: true, detail: { editor: options.editor } }));
    if (!live()) { cleanupDocument(); throw cancelled(); }
    const onCommand = (event: Event) => {
      const detail = (event as CustomEvent<{ command?: unknown; rememberSearch?: boolean }>).detail;
      const command = detail?.command;
      const app = runtimeWindow.L?.app;
      if (command === 'new') {
        const create = options.editor === 'wordx' ? app?.newDocument : options.editor === 'excelx' ? app?.newWorkbook : app?.newPresentation;
        create?.call(app);
      } else if (typeof command === 'string') {
        if (detail?.rememberSearch) runtimeWindow.L?.ui?.searchRemember?.(command);
        runtimeWindow.L?.ui?.exec?.(command);
      }
    };
    const onChrome = (event: Event) => {
      const detail = (event as CustomEvent<{ look?: string; language?: string }>).detail;
      const runtimeWindow = view as Window & { VO?: { look?: { set(id: string): void }; lang?: { set(id: string): void } } };
      if (detail.look) runtimeWindow.VO?.look?.set(detail.look);
      if (detail.language) runtimeWindow.VO?.lang?.set(detail.language);
    };
    const onOpenUrl = (event: Event) => {
      const detail = (event as CustomEvent<{ url?: unknown; respond?: (error?: string) => void }>).detail;
      const url = detail?.url;
      if (typeof url !== 'string' || !url.trim()) return;
      void runtime.openUrl(url).then(() => detail?.respond?.()).catch((error: unknown) => {
        const message = error instanceof Error ? error.message : String(error);
        if (live()) {
          if (detail?.respond) detail.respond(message);
          else hooks?.message?.(message);
        }
      });
    };
    const onSearch = (event: Event) => {
      const detail = (event as CustomEvent<{ query?: unknown; layout?: unknown; respond?: (results: unknown[]) => void }>).detail;
      if (typeof detail?.query !== 'string' || typeof detail.respond !== 'function') return;
      detail.respond(runtimeWindow.L?.ui?.searchResults?.(detail.query, typeof detail.layout === 'string' ? detail.layout : 'bars') ?? []);
    };
    host.addEventListener('vibeoffice-react-command', onCommand);
    host.addEventListener('vibeoffice-react-chrome', onChrome);
    host.addEventListener('vibeoffice-react-open-url', onOpenUrl);
    host.addEventListener('vibeoffice-react-search', onSearch);
    const dispose = () => {
      if (disposed) return;
      disposed = true;
      host.removeEventListener('vibeoffice-react-command', onCommand);
      host.removeEventListener('vibeoffice-react-chrome', onChrome);
      host.removeEventListener('vibeoffice-react-open-url', onOpenUrl);
      host.removeEventListener('vibeoffice-react-search', onSearch);
      const recoveryWindow = view as Window & { __vibeofficeDraftRecoveries?: Record<string, typeof latestDraftUpdate> };
      const publishedDrafts = recoveryWindow.__vibeofficeDraftRecoveries;
      if (publishedDrafts && publishedDrafts[options.editor] === latestDraftUpdate) delete publishedDrafts[options.editor];
      latestDraftUpdate = undefined;
      hooks = undefined;
      if (typeof stopEngine === 'function') {
        const stop = stopEngine;
        stopEngine = undefined;
        try { stop(); }
        finally { cleanupDocument(); }
      } else {
        cleanupDocument();
      }
    };
    signal.addEventListener('abort', dispose, { once: true });
    try {
      if (!live()) throw cancelled();
      stopEngine = await runtimeWindow.L.app.mount(root);
      // The host may unmount while an asynchronous engine mount is still settling.
      // Abort cleanup runs immediately; release anything the mount returns afterward.
      if (disposed && typeof stopEngine === 'function') {
        const stop = stopEngine;
        stopEngine = undefined;
        stop();
      }
    } catch (error) {
      signal.removeEventListener('abort', dispose);
      dispose();
      throw error;
    }
    return () => { signal.removeEventListener('abort', dispose); dispose(); };
  };
  directMounts.add(mount);
  return mount;
}

function isDraft(value: unknown, editor: string): value is LocalDraft<Blob> {
  if (!value || typeof value !== 'object') return false;
  const draft = value as Partial<LocalDraft<Blob>>;
  return draft.editor === editor && typeof draft.id === 'string' && typeof draft.name === 'string'
    && typeof draft.updatedAt === 'number' && draft.snapshot instanceof Blob;
}
