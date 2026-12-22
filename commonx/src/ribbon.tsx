import { createElement, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { createPortal, flushSync } from 'react-dom';
import { RibbonComboControl, type ComboOptions } from './combo.js';

import { commandSwatchStyle } from './command-swatch.js';

interface LegacyCommand {
  swatch?: () => string;
  label?: string;
  tip?: string;
  tbLabel?: string;
  key?: string;
  icon?: string;
  enabled?: () => boolean;
  checked?: () => boolean;
}

interface LegacyRibbonItem {
  cmd?: string;
  arg?: unknown;
  size?: 'large' | 'medium' | 'small';
  label?: string;
  tip?: string;
  icon?: string;
  split?: string;
  drop?: string;
  menu?: (...args: unknown[]) => unknown;
  combo?: string;
  id?: string;
  width?: number;
  row?: Array<LegacyRibbonItem | string>;
}

interface LegacyRibbonGroup {
  id?: string;
  label: string;
  icon?: string;
  launcher?: string;
  items: Array<LegacyRibbonItem | string>;
}

interface LegacyRibbonTab { id: string; label: string; groups: LegacyRibbonGroup[] }
interface LegacyRibbonContext { id: string; set: string; when: () => boolean; open?: boolean; tabs: LegacyRibbonTab[] }
interface LegacyRibbonSpec {
  qat?: Array<LegacyRibbonItem | string>;
  file?: () => unknown[];
  icons?: Record<string, string>;
  tabs: LegacyRibbonTab[];
  contextual?: LegacyRibbonContext[];
}

interface LegacyRibbonUi {
  cmds: Record<string, LegacyCommand>;
  exec(id: string, arg?: unknown, event?: Event): unknown;
  openMenu(items: unknown[], rect: DOMRect | { left: number; bottom: number }): unknown;
  stripAmp(text: string): string;
  ampHTML(text: string): string;
  barKeys?: { active(): boolean; byKey(key: string): boolean; index(index: number): void } | null;
}

interface LegacyRibbonRuntime {
  app?: { parts?: { reactComboOptions?(name: string, options: { id: string; width: number }): ComboOptions | null } };
  ui: LegacyRibbonUi;
  icons: { get(name: string, size?: number): string };
  t(text: string): string;
  store: { get(key: string, fallback: unknown): unknown; set(key: string, value: unknown): void };
  bus: { on(event: string, callback: () => void): () => void };
  ribbonUI: { select(id: string): void; collapse(on?: boolean): void };
  ribbonSpec?: () => LegacyRibbonSpec;
}

function runtime(): LegacyRibbonRuntime | undefined { return (window as Window & { L?: LegacyRibbonRuntime }).L; }
function enabled(command: LegacyCommand | undefined): boolean { try { return !command?.enabled || !!command.enabled(); } catch { return false; } }
function checked(command: LegacyCommand | undefined): boolean { try { return !!command?.checked?.(); } catch { return false; } }

/** Split and drop actions are React buttons; the legacy callback only supplies the existing menu model. */
function RibbonMenuControl({ item, size, spec }: { item: LegacyRibbonItem; size: LegacyRibbonItem['size']; spec: LegacyRibbonSpec }) {
  const office = runtime();
  if (!office) return null;
  const split = !!item.split;
  const id = item.split;
  const command = id ? office.ui.cmds[id] : undefined;
  const actualSize = item.size || size || 'medium';
  const label = actualSize === 'small' ? '' : item.label ?? (id ? office.ui.stripAmp(command?.label || id).replace(/(\.\.\.|…)$/, '') : item.drop || '');
  const icon = item.icon || (id ? spec.icons?.[id] || command?.icon : undefined);
  const tip = split
    ? office.ui.stripAmp(command?.tip || command?.label || id || '') + (command?.key ? ` (${command.key})` : '')
    : office.ui.stripAmp(item.tip || item.drop || label);
  const iconHtml = icon ? office.icons.get(icon, actualSize === 'large' ? 32 : undefined) : '';
  const labelHtml = label ? `<span class="tb-lbl">${office.ui.ampHTML(label)}</span>` : '';
  const openMenu = (anchor: HTMLElement) => {
    if (!item.menu) return;
    const rect = anchor.getBoundingClientRect();
    item.menu({ left: rect.left, bottom: rect.bottom }, anchor);
  };

  if (split && id) return <div className={`tb-split rb-${actualSize}`}>
    <button type="button" className={`tb-btn${label ? ' with-label' : ''}`} data-cmd={id} style={commandSwatchStyle(command)} data-tip={tip} aria-label={office.ui.stripAmp(command?.label || label || id)} aria-pressed={command?.checked ? checked(command) : undefined} disabled={!enabled(command)} dangerouslySetInnerHTML={{ __html: iconHtml + labelHtml }} onPointerDown={(event) => event.preventDefault()} onClick={(event) => office.ui.exec(id, item.arg, event.nativeEvent)} />
    <button type="button" className="tb-dd" aria-label={`More ${office.ui.stripAmp(command?.label || id)} options`} aria-haspopup="menu" data-tip={`More ${office.ui.stripAmp(command?.label || id)} options`} onPointerDown={(event) => event.preventDefault()} onClick={(event) => openMenu(event.currentTarget.parentElement as HTMLElement)}><span className="dd-arrow" /></button>
  </div>;

  const dropLabel = actualSize === 'small' ? '' : item.label ?? item.drop ?? '';
  const dropTip = office.ui.stripAmp(item.tip || item.drop || dropLabel);
  return <button type="button" className={`tb-btn tb-drop rb-${actualSize}${dropLabel ? ' with-label' : ''}`} data-tip={dropTip} aria-label={dropTip} aria-haspopup="menu" dangerouslySetInnerHTML={{ __html: iconHtml + (dropLabel ? `<span class="tb-lbl">${office.ui.ampHTML(dropLabel)}</span>` : '') + '<span class="dd-arrow"></span>' }} onPointerDown={(event) => event.preventDefault()} onClick={(event) => openMenu(event.currentTarget)} />;
}

function RibbonItem({ value, size = 'medium', spec, refresh }: { value: LegacyRibbonItem | string; size?: LegacyRibbonItem['size']; spec: LegacyRibbonSpec; refresh: number }): ReactNode {
  const office = runtime();
  if (!office) return null;
  const item: LegacyRibbonItem = typeof value === 'string' ? { cmd: value } : value;
  if (item.row) return <div className="rb-row">{item.row.map((child, index) => child === '|' ? <span key={`gap:${index}`} className="rb-gap" /> : <RibbonItem key={`item:${index}`} value={child} size="small" spec={spec} refresh={refresh} />)}</div>;
  if (item.combo) {
    const combo = office.app?.parts?.reactComboOptions?.(item.combo, { id: item.id || 'ribbon-combo', width: item.width || 120 });
    return combo ? <RibbonComboControl options={combo} size={item.size || size} refresh={refresh} /> : null;
  }
  if (item.split || item.drop) return <RibbonMenuControl item={item} size={item.size || size} spec={spec} />;
  const id = item.cmd;
  if (!id) return null;
  const command = office.ui.cmds[id];
  const icon = item.icon || spec.icons?.[id] || command?.icon;
  const actualSize = item.size || size;
  const label = actualSize === 'small' ? '' : item.label ?? office.ui.stripAmp(command?.label || id).replace(/(\.\.\.|…)$/, '');
  const title = office.ui.stripAmp(command?.tip || command?.label || id) + (command?.key ? ` (${command.key})` : '');
  return <button
    type="button"
    className={`tb-btn rb-${actualSize}${label ? ' with-label' : ''}${checked(command) ? ' on' : ''}${enabled(command) ? '' : ' dis'}`}
    data-cmd={id} style={commandSwatchStyle(command)}
    data-tip={title}
    aria-label={office.ui.stripAmp(command?.label || label || id)}
    aria-pressed={command?.checked ? checked(command) : undefined}
    disabled={!enabled(command)}
    onPointerDown={(event) => event.preventDefault()}
    onClick={(event) => office.ui.exec(id, item.arg, event.nativeEvent)}
    key={`${id}:${refresh}`}
  >{icon && <span className="tb-icon" aria-hidden="true" dangerouslySetInnerHTML={{ __html: office.icons.get(icon, actualSize === 'large' ? 32 : undefined) }} />}{label && <span className="tb-lbl">{office.t(label)}</span>}</button>;
}

function RibbonGroupContents({ group, spec, refresh }: { group: LegacyRibbonGroup; spec: LegacyRibbonSpec; refresh: number }) {
  const office = runtime();
  if (!office) return null;
  const columns: Array<{ kind: 'rows' | 'stack'; items: Array<LegacyRibbonItem | string> }> = [];
  const large: Array<LegacyRibbonItem | string> = [];
  let column: { kind: 'rows' | 'stack'; items: Array<LegacyRibbonItem | string> } | null = null;
  for (const value of group.items) {
    if (value === '|') { column = null; continue; }
    const item: LegacyRibbonItem = typeof value === 'string' ? { cmd: value } : value;
    if (item.size === 'large') { large.push(value); column = null; continue; }
    const kind = item.row ? 'rows' : 'stack';
    if (!column || column.kind !== kind || column.items.length >= (kind === 'rows' ? 2 : 3)) {
      column = { kind, items: [] };
      columns.push(column);
    }
    column.items.push(value);
  }
  const first = group.items.flatMap((value) => typeof value === 'object' && value.row ? value.row : [value]).find((value) => value !== '|');
  const firstItem = typeof first === 'string' ? { cmd: first } : first;
  const firstId = firstItem?.cmd || firstItem?.split;
  const icon = group.icon || (firstId ? spec.icons?.[firstId] || office.ui.cmds[firstId]?.icon : undefined);
  return <>
    <div className="rb-body">
      {large.map((item, index) => <RibbonItem key={`large:${index}`} value={item} size="large" spec={spec} refresh={refresh} />)}
      {columns.map((column, colIndex) => <div key={`column:${colIndex}`} className="rb-col" data-kind={column.kind}>{column.items.map((item, index) => <RibbonItem key={`${colIndex}:${index}`} value={item} spec={spec} refresh={refresh} />)}</div>)}
    </div>
    <div className="rb-label">{office.t(group.label)}{group.launcher && <button type="button" className="rb-launch" aria-label={office.ui.stripAmp(office.ui.cmds[group.launcher]?.label || group.launcher)} onPointerDown={(event) => event.preventDefault()} onClick={(event) => office.ui.exec(group.launcher!, undefined, event.nativeEvent)}>↗</button>}</div>
  </>;
}

function RibbonGroup({ group, spec, refresh, folded, open, onOpen }: { group: LegacyRibbonGroup; spec: LegacyRibbonSpec; refresh: number; folded: boolean; open: boolean; onOpen(key: string, anchor: HTMLButtonElement): void }) {
  const office = runtime();
  if (!office) return null;
  const first = group.items.flatMap((value) => typeof value === 'object' && value.row ? value.row : [value]).find((value) => value !== '|');
  const firstItem = typeof first === 'string' ? { cmd: first } : first;
  const firstId = firstItem?.cmd || firstItem?.split;
  const icon = group.icon || (firstId ? spec.icons?.[firstId] || office.ui.cmds[firstId]?.icon : undefined);
  const key = group.id!;
  return <div className={`rb-group${folded ? ' folded' : ''}`} role="group" aria-label={group.label} data-ribbon-group={key}>
    <button type="button" className="tb-btn rb-large rb-fold tb-drop with-label" aria-label={group.label} data-tip={group.label} aria-haspopup="true" aria-expanded={folded && open} onPointerDown={(event) => event.preventDefault()} onClick={(event) => onOpen(key, event.currentTarget)}>
      {icon && <span className="tb-icon" aria-hidden="true" dangerouslySetInnerHTML={{ __html: office.icons.get(icon, 32) }} />}<span className="tb-lbl">{office.t(group.label)}</span><span className="dd-arrow" />
    </button>
    {!folded && <RibbonGroupContents group={group} spec={spec} refresh={refresh} />}
  </div>;
}

function RibbonTab({ tab, selected, select, spec, refresh }: { tab: LegacyRibbonTab; selected: boolean; select: () => void; spec: LegacyRibbonSpec; refresh: number }) {
  const office = runtime();
  if (!office) return null;
  return <button type="button" role="tab" data-tab={tab.id} aria-selected={selected} className={`rb-tab${selected ? ' on' : ''}`} dangerouslySetInnerHTML={{ __html: office.ui.ampHTML(tab.label) }} onPointerDown={(event) => event.preventDefault()} onDoubleClick={() => runtime()?.ribbonUI.collapse()} onClick={select} />;
}

/** React-owned Ribbon structure, tabs, command buttons and live enabled/checked state. */
export function EditorRibbon({ host }: { host: HTMLElement }) {
  const [spec, setSpec] = useState<LegacyRibbonSpec | null>(null);
  const [refresh, setRefresh] = useState(0);
  const [selected, setSelected] = useState('home');
  const [collapsed, setCollapsed] = useState(false);
  const [peek, setPeek] = useState(false);
  const [foldedGroups, setFoldedGroups] = useState<string[]>([]);
  const [foldedOpen, setFoldedOpen] = useState<{ key: string; left: number; top: number; anchor: HTMLButtonElement } | null>(null);
  const [keyTips, setKeyTips] = useState<{ level: 'tabs' | 'commands'; entries: Array<{ key: string; x: number; y: number; tab?: string; target: HTMLElement }>; buffer: string } | null>(null);
  const panelRef = useRef<HTMLDivElement>(null);
  const groupsRef = useRef<HTMLDivElement>(null);
  const focusFrame = useRef<number | null>(null);
  const peekTimer = useRef<number | null>(null);
  const engineRoot = host.querySelector<HTMLElement>('.vibeoffice-legacy-root[data-vibeoffice-engine-root]');
  const target = engineRoot?.querySelector<HTMLElement>('.cmdbars');

  useEffect(() => () => {
    if (focusFrame.current !== null) cancelAnimationFrame(focusFrame.current);
    if (peekTimer.current !== null) window.clearTimeout(peekTimer.current);
  }, [host]);

  const deferPeekClose = () => {
    if (peekTimer.current !== null) window.clearTimeout(peekTimer.current);
    peekTimer.current = window.setTimeout(() => { peekTimer.current = null; setPeek(false); }, 0);
  };

  const select = useCallback((id: string) => setSelected(id), []);
  const toggleCollapse = useCallback((value?: boolean) => {
    const next = value == null ? !collapsed : !!value;
    setCollapsed(next);
    setPeek(false);
    runtime()?.store.set('ribbonCollapsed', next);
  }, [collapsed]);

  useEffect(() => {
    const onSpec = (event: Event) => {
      const detail = (event as CustomEvent<{ spec?: LegacyRibbonSpec }>).detail;
      if (detail?.spec?.tabs?.length) setSpec(detail.spec);
    };
    const onSelect = (event: Event) => {
      const id = (event as CustomEvent<{ id?: string }>).detail?.id;
      if (id) select(id);
    };
    const onCollapse = (event: Event) => toggleCollapse((event as CustomEvent<{ collapsed?: boolean }>).detail?.collapsed);
    const hasVisibleRibbon = () => !!target?.querySelector<HTMLElement>('.vibeoffice-react-ribbon') && (target.closest<HTMLElement>('[data-layout]')?.dataset.layout === 'ribbon' || document.documentElement.dataset.layout === 'ribbon');
    const hasKeyTipOverlay = () => !!engineRoot?.querySelector('.rb-keytip');
    const showKeyTips = (level: 'tabs' | 'commands') => {
      const ribbon = target?.querySelector<HTMLElement>('.vibeoffice-react-ribbon');
      if (!ribbon || !spec || !hasVisibleRibbon()) return;
      const candidates: Array<{ target: HTMLElement; label: string; key?: string; tab?: string }> = [];
      if (level === 'tabs') {
        ribbon.querySelectorAll<HTMLElement>('.rb-qat > *, .rb-tabs .rb-tab').forEach((element, index) => {
          const tab = element.dataset.tab;
          const label = tab === 'file' ? 'File' : tab ? [...spec.tabs, ...(spec.contextual || []).flatMap((context) => context.tabs)].find((item) => item.id === tab)?.label || element.textContent || '' : element.getAttribute('aria-label') || element.textContent || '';
          const access = /&([A-Za-z0-9])/.exec(label)?.[1];
          candidates.push({ target: element, label, ...(tab ? { tab } : {}), ...(!tab && element.closest('.rb-qat') ? { key: String(index + 1) } : access ? { key: access.toUpperCase() } : {}) });
        });
      } else {
        ribbon.querySelectorAll<HTMLElement>('.rb-panel .tb-btn:not(.tb-dd), .rb-panel .combo, .rb-panel .rb-launch').forEach((element) => {
          if (!element.getClientRects().length) return;
          const commandId = element.dataset.cmd;
          const commandKey = commandId ? runtime()?.ui.cmds[commandId]?.key : undefined;
          candidates.push({ target: element, label: element.getAttribute('aria-label') || element.textContent || '', ...(commandKey ? { key: commandKey.toUpperCase() } : {}) });
        });
      }
      const used = new Set<string>();
      const entries: Array<{ key: string; x: number; y: number; tab?: string; target: HTMLElement }> = [];
      for (const candidate of candidates) {
        const letters = [...candidate.label.toUpperCase()].filter((character) => /[A-Z]/.test(character));
        let key = candidate.key && !used.has(candidate.key) ? candidate.key : letters.find((character) => !used.has(character));
        if (!key) {
          const first = letters[0] || 'A';
          key = [...'ABCDEFGHIJKLMNOPQRSTUVWXYZ'].map((character) => first + character).find((candidateKey) => !used.has(candidateKey)) || `${first}A`;
        }
        used.add(key);
        const rect = candidate.target.getBoundingClientRect();
        entries.push({ key, x: rect.left + rect.width / 2, y: rect.bottom - 7, target: candidate.target, ...(candidate.tab ? { tab: candidate.tab } : {}) });
      }
      // A one-character tip is an immediate match, so it must not be a
      // prefix of another tip. Otherwise typing the longer tip can never
      // reach the later command. Expand the earlier tip where necessary.
      for (const entry of entries) {
        if (entry.key.length !== 1 || !entries.some((other) => other !== entry && other.key.startsWith(entry.key))) continue;
        const prefix = entry.key;
        const replacement = [...'ABCDEFGHIJKLMNOPQRSTUVWXYZ']
          .map((character) => prefix + character)
          .find((candidateKey) => !used.has(candidateKey) && !entries.some((other) => other !== entry && other.key.startsWith(candidateKey)));
        if (!replacement) continue;
        used.delete(entry.key);
        used.add(replacement);
        entry.key = replacement;
      }
      setKeyTips({ level, entries, buffer: '' });
    };
    const onKeyTipRequest = (event: Event) => showKeyTips((event as CustomEvent<{ level?: 'tabs' | 'commands' }>).detail?.level || 'tabs');
    const onLook = () => { const next = runtime()?.ribbonSpec?.(); if (next) setSpec(next); };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.target instanceof Element && event.target.closest('input, textarea, select, [contenteditable=""], [contenteditable="true"], dialog, [role="dialog"], [data-menu-keyboard-owner="react"]')) return;
      if (event.key === 'F1' && event.ctrlKey && !event.altKey && !event.shiftKey) { event.preventDefault(); event.stopPropagation(); toggleCollapse(); }
      else if (keyTips && hasKeyTipOverlay() && hasVisibleRibbon() && event.key === 'Escape') {
        event.preventDefault(); event.stopPropagation();
        if (keyTips.level === 'commands') showKeyTips('tabs'); else { setKeyTips(null); if (peek) setPeek(false); }
      } else if (keyTips && hasKeyTipOverlay() && hasVisibleRibbon() && !['Alt', 'Shift', 'Control', 'Meta'].includes(event.key)) {
        event.preventDefault(); event.stopPropagation();
        if (event.key.length !== 1) { setKeyTips(null); return; }
        const buffer = keyTips.buffer + event.key.toUpperCase();
        const hit = keyTips.entries.find((entry) => entry.key === buffer);
        if (hit) {
          setKeyTips(null);
          if (keyTips.level === 'tabs' && hit.tab) {
            if (hit.tab === 'file') hit.target.click();
            else {
              flushSync(() => select(hit.tab!));
              showKeyTips('commands');
            }
          } else if (hit.target.matches('.combo')) hit.target.querySelector('input')?.focus();
          else hit.target.click();
        } else if (keyTips.entries.some((entry) => entry.key.startsWith(buffer))) setKeyTips({ ...keyTips, buffer });
        else setKeyTips({ ...keyTips, buffer: '' });
      } else if ((event.key === 'Alt' || event.key === 'F10') && !event.ctrlKey && !event.metaKey && hasVisibleRibbon()) {
        event.preventDefault(); showKeyTips('tabs');
      } else if (event.key === 'Escape' && peek) setPeek(false);
    };
    const onPointerDown = (event: PointerEvent) => { if (peek && target && !target.contains(event.target as Node)) setPeek(false); };
    host.addEventListener('vibeoffice-react-ribbon', onSpec);
    host.addEventListener('vibeoffice-react-ribbon-select', onSelect);
    host.addEventListener('vibeoffice-react-ribbon-collapse', onCollapse);
    host.addEventListener('vibeoffice-react-ribbon-keytips', onKeyTipRequest);
    window.addEventListener('vo-look', onLook);
    document.addEventListener('keydown', onKeyDown, true);
    document.addEventListener('pointerdown', onPointerDown, true);
    const offRefresh = runtime()?.bus.on('ui-refresh', () => setRefresh((current) => current + 1));
    const office = runtime();
    const priorBarKeys = office?.ui.barKeys;
    if (office?.ui) office.ui.barKeys = {
      active: () => !!keyTips && hasVisibleRibbon(),
      byKey: () => { host.dispatchEvent(new CustomEvent('vibeoffice-react-ribbon-keytips', { detail: { level: 'tabs' }, bubbles: true })); return true; },
      index: () => { host.dispatchEvent(new CustomEvent('vibeoffice-react-ribbon-keytips', { detail: { level: 'tabs' }, bubbles: true })); },
    };
    setCollapsed(!!runtime()?.store.get('ribbonCollapsed', false));
    return () => { host.removeEventListener('vibeoffice-react-ribbon', onSpec); host.removeEventListener('vibeoffice-react-ribbon-select', onSelect); host.removeEventListener('vibeoffice-react-ribbon-collapse', onCollapse); host.removeEventListener('vibeoffice-react-ribbon-keytips', onKeyTipRequest); window.removeEventListener('vo-look', onLook); document.removeEventListener('keydown', onKeyDown, true); document.removeEventListener('pointerdown', onPointerDown, true); offRefresh?.(); if (office?.ui.barKeys !== priorBarKeys) office!.ui.barKeys = priorBarKeys || null; };
  }, [host, keyTips, peek, select, spec, target, toggleCollapse]);

  const activeContexts = useMemo(() => (spec?.contextual || []).filter((context) => { try { return context.when(); } catch { return false; } }), [refresh, spec]);
  const office = runtime();
  const tabList = spec ? [...spec.tabs, ...activeContexts.flatMap((context) => context.tabs)] : [];
  const activeTab = tabList.find((tab) => tab.id === selected) || spec?.tabs[0];
  const groups = activeTab?.groups.map((group, index) => ({ ...group, id: `${activeTab.id}:${index}` })) || [];
  useLayoutEffect(() => {
    const panel = panelRef.current;
    const container = groupsRef.current;
    if (!panel || !container || !activeTab || (!peek && collapsed)) return;
    const fit = () => {
      const available = panel.clientWidth;
      if (!available) return;
      const elements = Array.from(container.querySelectorAll<HTMLElement>(':scope > .rb-group'));
      const measurements = elements.map((element) => {
        const wasFolded = element.classList.contains('folded');
        element.classList.remove('folded');
        const full = element.getBoundingClientRect().width;
        element.classList.add('folded');
        const compact = element.getBoundingClientRect().width;
        if (!wasFolded) element.classList.remove('folded');
        // The live React tree may still be in its previous folded state; don't measure
        // that stale DOM when React has already committed the requested wider layout.
        if (wasFolded && panel.clientWidth >= window.innerWidth - 24) element.classList.remove('folded');
        return { key: element.dataset.ribbonGroup || '', full, compact };
      });
      const next: string[] = [];
      let width = measurements.reduce((sum, item) => sum + item.full, 0) + 4;
      for (let index = measurements.length - 1; index > 0 && width > available; index--) {
        const item = measurements[index]!;
        next.push(item.key);
        width -= item.full - item.compact;
      }
      next.sort((left, right) => measurements.findIndex((item) => item.key === left) - measurements.findIndex((item) => item.key === right));
      setFoldedGroups((current) => current.length === next.length && current.every((key, index) => key === next[index]) ? current : next);
    };
    fit();
    const observer = new ResizeObserver(fit);
    observer.observe(panel);
    window.addEventListener('resize', fit);
    return () => { observer.disconnect(); window.removeEventListener('resize', fit); };
  }, [activeTab, collapsed, peek]);

  useEffect(() => {
    if (!foldedOpen) return;
    const popup = () => host.querySelector<HTMLElement>('[data-react-ribbon-pop]');
    const onPointerDown = (event: PointerEvent) => {
      const node = event.target;
      if (node instanceof Node && (foldedOpen.anchor.contains(node) || popup()?.contains(node) || (node instanceof Element && node.closest('.menu')))) return;
      setFoldedOpen(null);
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key !== 'Escape' || document.querySelector('.menu')) return;
      event.preventDefault();
      event.stopPropagation();
      setFoldedOpen(null);
      if (focusFrame.current !== null) cancelAnimationFrame(focusFrame.current);
      focusFrame.current = requestAnimationFrame(() => { focusFrame.current = null; if (foldedOpen.anchor.isConnected) foldedOpen.anchor.focus(); });
    };
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    return () => { document.removeEventListener('pointerdown', onPointerDown, true); document.removeEventListener('keydown', onKeyDown, true); };
  }, [foldedOpen, host]);

  useEffect(() => {
    if (foldedOpen && !groups.some((group) => group.id === foldedOpen.key)) setFoldedOpen(null);
  }, [activeTab, foldedGroups, foldedOpen]);

  if (!target || !spec || !office || !activeTab) return null;
  const openFile = (event: React.MouseEvent<HTMLButtonElement>) => {
    const rect = event.currentTarget.getBoundingClientRect();
    office.ui.openMenu(spec.file?.() || [], { left: rect.left, bottom: rect.bottom });
  };
  return createPortal(<div className={`ribbon vibeoffice-react-ribbon${collapsed ? ' collapsed' : ''}${peek ? ' peek' : ''}`}>
    <div className="rb-bar">
      <div className="rb-qat" role="toolbar" aria-label="Quick Access Toolbar">{(spec.qat || []).map((item, index) => <RibbonItem key={`qat:${index}`} value={item} size="small" spec={spec} refresh={refresh} />)}</div>
      <div className="rb-tabs" role="tablist">
        <button type="button" role="tab" data-tab="file" className="rb-tab file" onPointerDown={(event) => event.preventDefault()} onClick={openFile}>{office.t('File')}</button>
        {spec.tabs.map((tab) => <RibbonTab key={tab.id} tab={tab} selected={activeTab.id === tab.id} select={() => { select(tab.id); if (collapsed) setPeek(true); }} spec={spec} refresh={refresh} />)}
        {activeContexts.map((context) => <div key={context.id} className="rb-ctx"><span className="rb-ctx-name">{office.t(context.set)}</span><div className="rb-ctx-tabs">{context.tabs.map((tab) => <RibbonTab key={tab.id} tab={tab} selected={activeTab.id === tab.id} select={() => select(tab.id)} spec={spec} refresh={refresh} />)}</div></div>)}
      </div>
      <button type="button" className="rb-pin" aria-label={office.t('Collapse the Ribbon (Ctrl+F1)')} data-tip="Collapse the Ribbon (Ctrl+F1)" onClick={() => toggleCollapse()}><svg width="10" height="6" viewBox="0 0 10 6" aria-hidden="true"><path d={collapsed ? 'M1 1l4 4 4-4' : 'M1 5l4-4 4 4'} fill="none" stroke="currentColor" strokeWidth="1.4" /></svg></button>
    </div>
    <div className="rb-panelwrap">{collapsed && !peek ? null : <div className="rb-panel" ref={panelRef} onClick={(event) => { if (peek && (event.target as HTMLElement).closest('.tb-btn:not(.tb-drop)')) deferPeekClose(); }}><div className="rb-groups" ref={groupsRef} role="tabpanel">{groups.map((group) => <RibbonGroup key={group.id} group={group} spec={spec} refresh={refresh} folded={foldedGroups.includes(group.id)} open={foldedOpen?.key === group.id} onOpen={(key, anchor) => { const rect = anchor.getBoundingClientRect(); setFoldedOpen({ key, left: Math.max(2, Math.min(rect.left, window.innerWidth - 320)), top: rect.bottom, anchor }); }} />)}</div></div>}</div>
    {foldedOpen && groupsRef.current && groups.find((group) => group.id === foldedOpen.key) && createPortal(<div className="rb-pop rb-group" data-react-ribbon-pop="true" style={{ left: foldedOpen.left, top: foldedOpen.top }} onClick={(event) => { if ((event.target as HTMLElement).closest('.tb-btn:not(.tb-drop)')) deferPeekClose(); }}><RibbonGroupContents group={groups.find((group) => group.id === foldedOpen.key)!} spec={spec} refresh={refresh} /></div>, engineRoot || target)}
    {keyTips && createPortal(<>{keyTips.entries.map((entry) => <span key={`${entry.key}:${entry.x}:${entry.y}`} className="rb-keytip" style={{ left: entry.x, top: entry.y }}>{entry.key}</span>)}</>, engineRoot || target)}
  </div>, target);
}
