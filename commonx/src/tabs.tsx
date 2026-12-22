import { type ReactNode, useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal, flushSync } from 'react-dom';
import { AccessLabel } from './access-label.js';

interface TabItem { label: string; body: HTMLElement; onShow?: () => void }
interface TabsRequest {
  target: HTMLDivElement;
  bodyHost: HTMLElement;
  tabs: TabItem[];
  getSnapshot(): number;
  subscribe(listener: () => void): () => void;
  select(index: number): void;
}
interface TabsRuntime { ui: { ampHTML(text: string): string } }

function TabPanel({ request, tab, index, active }: { request: TabsRequest; tab: TabItem; index: number; active: boolean }) {
  const panelRef = useRef<HTMLDivElement>(null);
  const body = tab.body;
  const originalHidden = useRef<string | null>(null);
  useLayoutEffect(() => {
    const panel = panelRef.current;
    if (!panel) return;
    originalHidden.current = body.getAttribute('hidden');
    panel.append(body);
    return () => {
      request.bodyHost.append(body);
      if (originalHidden.current === null) body.removeAttribute('hidden');
      else body.setAttribute('hidden', originalHidden.current);
      originalHidden.current = null;
    };
  }, [body, request.bodyHost]);
  useLayoutEffect(() => { body.hidden = !active; }, [active, body]);
  return <div ref={panelRef} className="tab-pane" id={`${request.target.id.replace(/-head$/, '')}-panel-${index}`} role="tabpanel" aria-labelledby={`${request.target.id}-tab-${index}`} hidden={!active} />;
}

function TabHeaders({ id, labels, active, select }: {
  id: string; labels: ReactNode[]; active: number; select(index: number): void;
}) {
  return labels.map((label, index) => <button key={index} type="button" className={`tab${index === active ? ' on' : ''}`}
    role="tab" id={`${id}-head-tab-${index}`} aria-controls={`${id}-panel-${index}`}
    aria-selected={index === active} tabIndex={index === active ? 0 : -1} onClick={() => select(index)}
    onKeyDown={(event) => {
      const { key } = event;
      if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(key)) return;
      event.preventDefault();
      const next = key === 'Home' ? 0 : key === 'End' ? labels.length - 1
        : (index + (key === 'ArrowRight' ? 1 : labels.length - 1)) % labels.length;
      const head = event.currentTarget.parentElement;
      select(next);
      head?.querySelectorAll<HTMLButtonElement>('[role=tab]')[next]?.focus();
    }}>{label}</button>);
}

/** Keep every panel mounted so switching tabs preserves unsaved form state. */
export function DialogTabs({ items, initial = 0, className = '', ariaLabel }: {
  items: readonly { label: ReactNode; body: ReactNode }[]; initial?: number; className?: string; ariaLabel?: string;
}) {
  const id = useId();
  const [active, select] = useState(items[initial] ? initial : 0);
  return <div className={`tabs ${className}`}>
    <div className="tabs-head vibeoffice-react-tabs-head" role="tablist" aria-label={ariaLabel} id={`${id}-head`}>
      <TabHeaders id={id} labels={items.map(item => item.label)} active={active} select={select} />
    </div>
    <div className="tabs-body">{items.map(({ body }, index) =>
      <div key={index} className="tab-pane" role="tabpanel" id={`${id}-panel-${index}`}
        aria-labelledby={`${id}-head-tab-${index}`} hidden={index !== active}>{body}</div>)}</div>
  </div>;
}

function TabsControl({ request }: { request: TabsRequest }) {
  const [active, setActive] = useState(request.getSnapshot);
  useLayoutEffect(() => {
    // Reconcile selections made while React was rendering, then commit subsequent
    // changes before the engine's onShow reads the panel visibility.
    setActive(request.getSnapshot());
    return request.subscribe(() => flushSync(() => setActive(request.getSnapshot())));
  }, [request]);
  const view = request.target.ownerDocument.defaultView as (Window & { L?: TabsRuntime }) | null;
  const html = (label: string) => view?.L?.ui?.ampHTML?.(label) || label;
  const headers = createPortal(<TabHeaders id={request.target.id.replace(/-head$/, '')} active={active}
    labels={request.tabs.map(tab => <AccessLabel html={html(tab.label)} />)} select={request.select} />, request.target);
  const panels = createPortal(<>{request.tabs.map((tab, index) => <TabPanel key={`${index}:${tab.label}`} request={request} tab={tab} index={index} active={index === active} />)}</>, request.bodyHost);
  return <>{headers}{panels}</>;
}

/** React-owned tab headers preserve the legacy DOM panel and select/onShow contract. */
export function EditorTabsLayer({ host }: { host: HTMLElement }) {
  const [requests, setRequests] = useState<TabsRequest[]>([]);
  useLayoutEffect(() => {
    const view = host.ownerDocument.defaultView;
    if (!view) return;
    const onTabs = (event: Event) => {
      const request = (event as CustomEvent<TabsRequest>).detail;
      if (!request || !(request.target instanceof view.HTMLDivElement) || !(request.bodyHost instanceof view.HTMLElement) || !Array.isArray(request.tabs) || typeof request.select !== 'function' || typeof request.subscribe !== 'function' || typeof request.getSnapshot !== 'function') return;
      setRequests((current) => [...current.filter((entry) => entry.target !== request.target), request]);
    };
    host.addEventListener('vibeoffice-react-tabs', onTabs);
    // A dialog portal can be connected outside the engine host (e.g. Format Cells).
    const observer = new view.MutationObserver(() => setRequests((current) =>
      current.every((entry) => entry.target.isConnected) ? current : current.filter((entry) => entry.target.isConnected)));
    observer.observe(host, { childList: true, subtree: true });
    return () => { observer.disconnect(); host.removeEventListener('vibeoffice-react-tabs', onTabs); };
  }, [host]);
  return <>{requests.map((request) => <TabsControl key={request.target.id} request={request} />)}</>;
}
