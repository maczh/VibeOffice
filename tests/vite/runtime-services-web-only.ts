import { installSharedRuntimeService, installSharedI18n, installSharedLanguage, installSharedLook } from '../../commonx/src/runtime-services.js';

declare global {
  interface Window {
    checkWorkspaceRuntimeServices(): Promise<Record<string, unknown>>;
    __VO_HOST__?: Record<string, unknown>;
    __TAURI_INTERNALS__?: { invoke: (...args: unknown[]) => Promise<unknown> };
    __VO_SETTINGS__?: Record<string, string>;
    VO?: any;
  }
}

window.checkWorkspaceRuntimeServices = async () => {
  let desktopInvocations = 0;
  window.__VO_HOST__ = {};
  window.__TAURI_INTERNALS__ = { invoke: async () => { desktopInvocations++; throw new Error('workspace must not invoke desktop APIs'); } };
  window.__VO_SETTINGS__ = { 'vibeoffice.look': 'paper' };
  const meta = document.createElement('meta');
  meta.name = 'theme-color';
  meta.content = 'host';
  document.head.append(meta);
  document.documentElement.style.setProperty('--theme-color', '#123456');
  const host = document.createElement('div');
  host.dataset.lookRoot = '';
  document.body.append(host);
  const runtime = window as Window & { __VIBE_OFFICE_DIRECT_HOST__?: { preserveHostLook: boolean; root: HTMLElement } };
  runtime.__VIBE_OFFICE_DIRECT_HOST__ = { preserveHostLook: true, root: host };
  const storageChange = () => window.dispatchEvent(new StorageEvent('storage', { key: 'vibeoffice.look', storageArea: localStorage }));
  const release = installSharedLook(window);
  window.VO.look.set('paper');
  const embedded = [host.dataset.look, document.documentElement.dataset.look ?? null, meta.content];
  let oldCalls = 0;
  window.VO.settings.on(() => oldCalls++);
  release?.();
  localStorage.setItem('vibeoffice.look', 'paper2016');
  storageChange();
  const disposed = host.dataset.look;
  const releaseAgain = installSharedLook(window);
  release?.();
  let newCalls = 0;
  window.VO.settings.on(() => newCalls++);
  localStorage.removeItem('vibeoffice.look');
  storageChange();
  const remounted = [host.dataset.look, oldCalls, newCalls];
  releaseAgain?.();
  host.remove();
  delete runtime.__VIBE_OFFICE_DIRECT_HOST__;
  meta.remove();
  installSharedLook(window);
  const pageTheme = document.querySelector<HTMLMetaElement>('meta[name="theme-color"]')?.content ?? null;
  installSharedLanguage(window);
  installSharedI18n(window, new URL('/common/i18n.js', location.href));
  const firstLanguage = window.VO.lang;
  const firstI18n = window.VO.i18n;
  const secondRoot = document.createElement('div');
  secondRoot.dataset.lookRoot = '';
  document.body.append(secondRoot);
  runtime.__VIBE_OFFICE_DIRECT_HOST__ = { preserveHostLook: true, root: secondRoot };
  const pageSettings = window.VO.settings;
  installSharedLook(window);
  installSharedLanguage(window);
  installSharedI18n(window, new URL('/common/i18n.js', location.href));
  const remountServices = {
    sharedSettings: window.VO.settings === pageSettings,
    rootLook: secondRoot.dataset.look,
    languageReinstalled: window.VO.lang !== firstLanguage,
    i18nReinstalled: window.VO.i18n !== firstI18n,
    rootLanguage: secondRoot.lang,
  };
  const hostLabel = document.createElement('span');
  hostLabel.textContent = hostLabel.title = 'Probe';
  document.body.append(hostLabel);
  const originalFetch = window.fetch;
  let finish!: (response: Response) => void;
  let signal: AbortSignal | null = null;
  window.fetch = (_, init) => new Promise<Response>(resolve => {
    finish = resolve;
    signal = init?.signal ?? null;
  });
  const url = new URL('/common/i18n.js', location.href);
  secondRoot.lang = 'qps-ploc';
  const cleanup = installSharedRuntimeService(window, url);
  const pending = window.VO.i18n;
  let lateCalls = 0;
  pending.whenReady(() => lateCalls++);
  cleanup?.();
  secondRoot.remove();
  const next = document.createElement('div');
  next.lang = 'en';
  next.textContent = 'Probe';
  document.body.append(next);
  runtime.__VIBE_OFFICE_DIRECT_HOST__.root = next;
  const cleanupNext = installSharedRuntimeService(window, url);
  // Simulate an already buffered response that resolves even after abort.
  finish(Response.json({ Probe: 'Probe' }));
  await pending.ready;
  const delayed = [hostLabel.textContent, hostLabel.title, next.textContent, lateCalls, signal?.aborted ?? false];
  cleanupNext?.();
  window.fetch = originalFetch;
  hostLabel.remove();
  next.remove();
  delete runtime.__VIBE_OFFICE_DIRECT_HOST__;
  const key = 'vibeoffice.workspace-runtime-test';
  localStorage.removeItem(key);
  const stored = window.VO!.settings.set(key, 'browser-storage');
  await window.VO!.settings.kept();
  const settings = {
    stored,
    value: localStorage.getItem(key),
    look: window.VO!.look.get(),
    desktopInvocations,
    desktopSettingsUntouched: window.__VO_SETTINGS__?.['vibeoffice.look'] === 'paper',
  };
  const brand = window.VO!.t('Welcome to Quire / Ledger / Lectern');
  localStorage.removeItem(key);
  return { settings, brand, embedded, disposed, remounted, pageTheme, remountServices, delayed };
};
