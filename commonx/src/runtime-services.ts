// @ts-nocheck -- exact compatibility service bodies retain the established VO runtime contract.
import { installReactRibbonService } from './ribbon-service.js';
import { createLocalFonts } from './local-fonts.js';

/* Shared Vite-host settings and language services extracted from public/common; classic/Tauri pages keep their originals. */

const refreshLookByWindow = new WeakMap<Window, () => void>();
export function installSharedLook(runtime: Window): void | (() => void) {
  const window = runtime;
  const refresh = refreshLookByWindow.get(runtime);
  if (refresh) { refresh(); return; }
  const document = runtime.document;
  // Suite and standalone pages initialize before any editor mounts. An external
  // host only borrows the settings service for the lifetime of its editor.
  const initiallyEmbedded = !!window.__VIBE_OFFICE_DIRECT_HOST__?.preserveHostLook;
  const isEmbedded = () => !!window.__VIBE_OFFICE_DIRECT_HOST__?.preserveHostLook;
  const VO = window.VO || (window.VO = {});
  const priorSettings = Object.getOwnPropertyDescriptor(VO, 'settings');
  const priorLook = Object.getOwnPropertyDescriptor(VO, 'look');
  const priorLocalFonts = Object.getOwnPropertyDescriptor(VO, 'localFonts');
  const listeners = new Set();
  const settings = {
    /** the string kept for key, else dflt */
    get(key, dflt = null) {
      try { const v = window.localStorage.getItem(key); return v == null ? dflt : v; } catch (e) { return dflt; }
    },
    /** keeps value (a string; null removes the key) for every window of the suite; false if it can't be kept */
    set(key, value) {
      value = value == null ? null : String(value);
      try { if (value == null) window.localStorage.removeItem(key); else window.localStorage.setItem(key, value); return true; } catch (e) { return false; }
    },
    remove: (key) => settings.set(key, null),
    /** Workspace settings are persisted synchronously by the browser storage API. */
    kept: () => Promise.resolve(),
    /** fn(key, value) when another window changes a setting (value null: removed; key null: all may have); returns
     *  the function that stops it */
    on(fn) { listeners.add(fn); return () => listeners.delete(fn); },
  };
  const onStorage = (e) => {
    if (e.storageArea === window.localStorage) for (const fn of listeners) fn(e.key, e.newValue);
  };

  const LOOKS = [{ id: 'classic' }, { id: 'paper' }, { id: 'paper2016', layout: 'ribbon' }];
  const LOOK = 'vibeoffice.look';
  const lookRoot = () => isEmbedded() && window.__VIBE_OFFICE_DIRECT_HOST__?.root?.isConnected
    ? window.__VIBE_OFFICE_DIRECT_HOST__.root : document.documentElement;
  const applyLook = (id) => {
    if (!LOOKS.some((look) => look.id === id)) return;
    const root = lookRoot();
    const changed = root.dataset.look !== id;
    root.dataset.look = id;
    root.dataset.layout = LOOKS.find((look) => look.id === id).layout || 'bars';
    if (!initiallyEmbedded) {
      const color = window.getComputedStyle(root).getPropertyValue('--theme-color').trim();
      if (color) {
        const meta = document.querySelector('meta[name="theme-color"]') || document.createElement('meta');
        meta.name = 'theme-color';
        meta.content = color;
        if (!meta.isConnected) document.head.append(meta);
      }
    }
    if (changed) window.dispatchEvent(new window.Event('vo-look'));
  };
  const look = VO.look = {
    list: () => LOOKS.map((look) => ({ ...look, name: ({ classic: 'Classic', paper: 'Paper', paper2016: 'Paper 2016' })[look.id] })),
    get: () => lookRoot().dataset.look || 'classic',
    layout: () => lookRoot().dataset.layout || 'bars',
    set(id) {
      if (!LOOKS.some((look) => look.id === id)) return;
      if (disposed) return;
      settings.set(LOOK, id);
      applyLook(id);
    },
  };
  VO.settings = settings;
  const localFonts = createLocalFonts(window, settings);
  VO.localFonts = localFonts;
  const refreshLook = () => applyLook(settings.get(LOOK) || 'classic');
  refreshLookByWindow.set(runtime, refreshLook);
  const unsubscribe = VO.settings.on((key) => { if (key === LOOK || key === null) applyLook(settings.get(LOOK) || 'classic'); });
  window.addEventListener('storage', onStorage);
  let disposed = false;
  const dispose = () => {
    if (disposed) return;
    disposed = true;
    window.removeEventListener('storage', onStorage);
    localFonts.dispose();
    unsubscribe();
    listeners.clear();
    refreshLookByWindow.delete(runtime);
    if (VO.look === look) {
      if (priorLook) Object.defineProperty(VO, 'look', priorLook); else delete VO.look;
    }
    if (VO.localFonts === localFonts) {
      if (priorLocalFonts) Object.defineProperty(VO, 'localFonts', priorLocalFonts); else delete VO.localFonts;
    }
    if (VO.settings === settings) {
      if (priorSettings) Object.defineProperty(VO, 'settings', priorSettings); else delete VO.settings;
    }
  };
  try { refreshLook(); }
  catch (error) { dispose(); throw error; }
  if (initiallyEmbedded) return dispose;
}

// Direct-host mounts need to reinstall this when cached legacy scripts are
// skipped on a sequential remount. Page-owned initialization remains idempotent.
const installSharedLanguageInstalled = new WeakSet<Window>();
export function installSharedLanguage(runtime: Window): void {
  if (installSharedLanguageInstalled.has(runtime) && !runtime.__VIBE_OFFICE_DIRECT_HOST__?.preserveHostLook) return;
  installSharedLanguageInstalled.add(runtime);
  const window = runtime;
  (function () {
  'use strict';
  const VO = window.VO || (window.VO = {});
  const LANGS = [['auto', 'Auto'], ['en', 'English'], ['fr', 'Français'], ['de', 'Deutsch'], ['zh-CN', '简体中文'],
    ['zh-Hant', '繁體中文'], ['ja', '日本語'], ['ko', '한국어']];
  const normalize = (tag) => {
    const s = String(tag || '').trim().toLowerCase();
    if (/^zh-(?:tw|hk|mo|hant)(?:-|$)/.test(s)) return 'zh-Hant';
    if (s === 'zh' || s.startsWith('zh-')) return 'zh-CN';
    const base = s.split('-')[0];
    return base === 'qps' || LANGS.some(([id]) => id === base) ? base : null;
  };
  const KEY = 'vibeoffice.lang';   // VO.settings (common/look.js)
  const stored = () => (VO.settings && VO.settings.get(KEY)) || 'auto';
  VO.lang = {
    normalize,
    list: () => LANGS.map(([id, name]) => ({ id, name })),
    get: () => normalize(stored()) || 'auto',
    set(id) {
      id = normalize(id);
      if (!LANGS.some(([l]) => l === id) || id === stored()) return;
      VO.settings.set(KEY, id);
    },
    resolve(choice, languages) {
      const id = normalize(choice);
      if (id && id !== 'auto') return id;
      return (languages || []).map(normalize).find((l) => l && l !== 'auto' && l !== 'qps') || 'en';
    },
  };
  if (window.document && window.location) {
    const choice = new URLSearchParams(window.location.search).get('lang') || VO.lang.get();
    const lang = VO.lang.resolve(choice, window.navigator.languages || [window.navigator.language]);
    const directRoot = window.__VIBE_OFFICE_DIRECT_HOST__?.root;
    const target = window.__VIBE_OFFICE_DIRECT_HOST__?.preserveHostLook ? directRoot : window.document.documentElement;
    if (target) target.lang = lang === 'qps' ? 'qps-ploc' : lang;
  }

  })();
}

const installSharedI18nInstalled = new WeakSet<Window>();
export function installSharedI18n(runtime: Window, scriptUrl: URL): void | (() => void) {
  const window = runtime;
  const doc = runtime.document;
  const embedded = !!window.__VIBE_OFFICE_DIRECT_HOST__?.preserveHostLook;
  let target = embedded ? window.__VIBE_OFFICE_DIRECT_HOST__.root : doc.documentElement;
  if (!target || (!embedded && installSharedI18nInstalled.has(runtime))) return;
  if (!embedded) installSharedI18nInstalled.add(runtime);
  const controller = embedded ? new window.AbortController() : undefined;
  const VO = window.VO || (window.VO = {});
  const tag = target.getAttribute('lang') || 'en';
  const lang = VO.lang.normalize(tag) || 'en';

  /* qps: each string of the English catalog (i18n/en.json, tools/i18n.mjs) mechanically changed, as a complete
     translation would change it: it stands out (accented, in brackets) and is about 40% longer, as French and German
     are; {0} placeholders and the letter after & stay as they are. English left on screen isn't in the catalog. */
  const ACC = { a: 'á', c: 'ç', e: 'é', i: 'í', n: 'ñ', o: 'ó', u: 'ú', y: 'ý', A: 'Á', C: 'Ç', E: 'É', I: 'Í', N: 'Ñ', O: 'Ó', U: 'Ú', Y: 'Ý' };
  const pseudo = (s) => {
    const body = s.replace(/(\{\d+\}|&.)|[aceinouyACEINOUY]/g, (m, keep) => keep || ACC[m]);
    const letters = s.replace(/\{\d+\}|[^A-Za-z]/g, '').length;
    return '[' + body + (letters > 2 ? ' ' + '·'.repeat(Math.ceil(letters * 0.4)) : '') + ']';
  };
  const marks = (s) => (s.match(/\{\d+\}/g) || []).sort().join();
  /** the text without its context: "Line|chart" is "Line". A context is words (letters, spaces, hyphens) right after
      the "|" that ends the text; other text with a "|" is shown whole, as text that is the user's can reach VO.t again
      (a file name A|B.docx filled into a message, "Revenue | Expenses") */
  const plain = (s) => s.replace(/(\S)\|[A-Za-z][A-Za-z -]*$/, '$1');
  /* Locale catalogs are also consumed by the out-of-scope desktop app; keep them unchanged and brand only web UI. */
  const webBrand = (s) => s.replace(/\bQuire\b/g, 'Wordx').replace(/\bLedger\b/g, 'Excelx').replace(/\bLectern\b/g, 'PPTX');

  let dict = null;
  /* in the pseudo-locale, the text asked for that the catalog lacks (tools/i18n.mjs harvest reads it) */
  const missed = new Set();
  const t = (s, ...args) => {
    if (typeof s !== 'string' || !s) return s;
    const has = (k) => dict && Object.prototype.hasOwnProperty.call(dict, k) && typeof dict[k] === 'string' && dict[k];
    const base = plain(s);
    let out = base;
    if (lang === 'qps') { if (!dict || Object.prototype.hasOwnProperty.call(dict, s)) out = pseudo(webBrand(base)); else if (/[A-Za-z]{2}/.test(s) && s[0] !== '[') missed.add(s); }
    else out = webBrand([s, base].map((k) => has(k) && marks(dict[k]) === marks(base) && dict[k]).find(Boolean) || base);
    return args.length ? out.replace(/\{(\d+)\}/g, (m, i) => (args[i] != null ? String(args[i]) : m)) : out;
  };

  /* the dictionary beside this file (for qps, the catalog) */
  const here = scriptUrl.href;
  let loaded = lang === 'en' || !here || typeof window.fetch !== 'function';
  const ready = loaded ? Promise.resolve() : window.fetch(new URL('i18n/' + (lang === 'qps' ? 'en' : lang) + '.json', here), { signal: controller?.signal })
    .then((r) => (r.ok ? r.json() : null))
    .then((d) => { if (d && typeof d === 'object') dict = d; })
    .catch(() => {})
    .then(() => { loaded = true; });

  // A response may already be buffered when the previous mount is cancelled.
  const active = () => !embedded || (target?.isConnected && window.__VIBE_OFFICE_DIRECT_HOST__?.root === target && VO.i18n === service);
  const service = VO.i18n = {
    /** the language of this page's UI (common/lang.js) */
    lang,
    /** the locales argument of toLocaleDateString and the like for dates the UI shows: the UI's language, or with
        English the browser's own (an English UI in Britain writes 14 Oct) */
    dates: lang === 'en' || lang === 'qps' ? [] : lang,
    ready,
    /** run fn once the dictionary is here: now if it is (English), else when it arrives */
    whenReady(fn) {
      const invoke = () => active() ? fn() : undefined;
      return loaded ? invoke() : ready.then(invoke);
    },
    missed,
    t,
    plain,
  };
  VO.t = t;
  /** UI text kept in a table and translated where it is shown (VO.t then): marks it for the catalog, returns it as is */
  VO.N = (s) => s;

  /* the page's own HTML (the Start Center's text, a spreadsheet formula bar): its text and the attributes the UI shows,
     translated once, before the app builds the rest of its UI with VO.t (tools/i18n.mjs gathers the same text) */
  const ATTRS = ['title', 'placeholder', 'aria-label', 'data-tip', 'alt'];
  const translateTree = (top) => {
    if (lang === 'en' || !top) return;
    /* not inside translate="no" (data: a version, a language's own name) */
    const walker = doc.createTreeWalker(top, window.NodeFilter.SHOW_TEXT | window.NodeFilter.SHOW_ELEMENT, { acceptNode: (n) => (n.nodeType === 1 && n.getAttribute('translate') === 'no' ? 2 : 1) });   // FILTER_REJECT skips the subtree
    for (let n = walker.currentNode; n; n = walker.nextNode()) {
      if (n.nodeType === 1) {
        for (const a of ATTRS) { const v = n.getAttribute(a); if (v) { const x = t(v); if (x !== v) n.setAttribute(a, x); } }
        continue;
      }
      const p = n.parentNode && n.parentNode.nodeName;
      if (p === 'SCRIPT' || p === 'STYLE') continue;
      const s = n.data.replace(/\s+/g, ' ').trim();
      if (!s || !/[A-Za-z]/.test(s)) continue;
      const x = t(s);
      if (x !== s) n.data = n.data.match(/^\s*/)[0] + x + n.data.match(/\s*$/)[0];
    }
  };
  service.translateTree = translateTree;
  const run = () => service.whenReady(() => translateTree(target));
  if (doc.readyState === 'loading') doc.addEventListener('DOMContentLoaded', run, { once: true, signal: controller?.signal });
  else run();
  if (window.L) { window.L.t = t; window.L.N = VO.N; }
  if (controller) return () => {
    target = null;
    controller.abort();
  };
}

export function installSharedRuntimeService(runtime: Window, scriptUrl: URL): void | (() => void) {
  if (scriptUrl.pathname.endsWith('/common/look.js')) return installSharedLook(runtime);
  else if (scriptUrl.pathname.endsWith('/common/lang.js')) installSharedLanguage(runtime);
  else if (scriptUrl.pathname.endsWith('/common/i18n.js')) return installSharedI18n(runtime, scriptUrl);
  else if (scriptUrl.pathname.endsWith('/common/ribbon.js')) return installReactRibbonService(runtime);
}

export function initializeSharedRuntime(runtime: Window = window): void {
  installSharedLook(runtime);
  installSharedLanguage(runtime);
  installSharedI18n(runtime, new URL('/common/i18n.js', runtime.location.href));
}
