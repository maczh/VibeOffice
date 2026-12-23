import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';

interface NotesAdapter {
  ed: HTMLDivElement;
  editor?: HTMLDivElement;
  initialized?: boolean;
  reactOwned?: boolean;
  reactInput?(editor: HTMLDivElement): void;
  reactPaste?(event: ClipboardEvent): void;
  reactFocus?(): void;
  attachReactEditor?(editor: HTMLDivElement): () => void;
}
interface NotesSlide { notes?: string; isMaster?: boolean }
interface NotesRuntime {
  pres?: { slides: NotesSlide[] };
  ed?: { idx: number; slide?(): NotesSlide | undefined };
  panes?: { notes?: NotesAdapter };
  te?: { active(): boolean; end(): void };
  bus?: { on(event: string, listener: () => void): () => void };
}
function runtime(host: HTMLElement): NotesRuntime | undefined {
  return (host.ownerDocument.defaultView as (Window & { L?: NotesRuntime }) | null)?.L;
}

function currentSlide(host: HTMLElement) {
  const L = runtime(host);
  if (!L?.pres) return undefined;
  const slide = L.ed?.slide ? L.ed.slide() : L.pres.slides[L.ed?.idx ?? 0];
  return slide?.isMaster ? undefined : slide;
}

/** Browser input owns the caret. Only replace the editable subtree for a new
 * editor, a new slide (including history restore), or an external text edit. */
export function useNotesEditor(slide: NotesSlide | undefined) {
  const editorRef = useRef<HTMLDivElement>(null);
  const applied = useRef<{ node: HTMLDivElement; slide: NotesSlide | undefined; text: string } | null>(null);
  useLayoutEffect(() => {
    const node = editorRef.current;
    if (!node) { applied.current = null; return; }
    const text = slide?.notes || '';
    const previous = applied.current;
    if (previous?.node === node && previous.slide === slide && previous.text === text) return;
    node.textContent = text;
    applied.current = { node, slide, text };
  });
  const recordInput = () => {
    const previous = applied.current;
    if (previous && previous.slide === slide) previous.text = slide?.notes || '';
  };
  return { editorRef, recordInput };
}

/** React-owned speaker-notes editor, synchronized through the existing Notes history adapter. */
export function PptxNotesLayer({ host }: { host: HTMLElement }) {
  const [mount, setMount] = useState<HTMLElement | null>(null);
  const [, refresh] = useState(0);
  const slide = currentSlide(host);
  const { editorRef, recordInput } = useNotesEditor(slide);
  useEffect(() => {
    let adapter: HTMLDivElement | null = null;
    let slot: HTMLElement | null = null;
    let off: (() => void) | undefined;
    const sync = () => refresh(value => value + 1);
    const attach = () => {
      const target = host.querySelector<HTMLElement>('#react-notes-root');
      const input = host.querySelector<HTMLDivElement>('#notes .notes-in');
      if (!target || !input || target === slot) return;
      off?.();
      slot?.classList.remove('vibeoffice-react-owned');
      adapter?.classList.remove('notes-engine-adapter');
      adapter?.removeAttribute('aria-hidden');
      slot = target; adapter = input;
      slot.classList.add('vibeoffice-react-owned');
      adapter.classList.add('notes-engine-adapter');
      adapter.setAttribute('aria-hidden', 'true');
      setMount(slot);
      off = runtime(host)?.bus?.on('pptx-notes-render', sync);
      sync();
    };
    const Observer = host.ownerDocument.defaultView?.MutationObserver || MutationObserver;
    const observer = new Observer(attach);
    observer.observe(host, { childList: true, subtree: true });
    attach();
    return () => { observer.disconnect(); off?.(); slot?.classList.remove('vibeoffice-react-owned'); adapter?.classList.remove('notes-engine-adapter'); adapter?.removeAttribute('aria-hidden'); };
  }, [host]);
  useEffect(() => {
    if (!mount) return;
    let disposed = false;
    let timer = 0;
    let detach: (() => void) | undefined;
    const attachWhenReady = () => {
      const notes = runtime(host)?.panes?.notes;
      const editor = editorRef.current;
      if (notes?.initialized && editor?.isConnected && notes.attachReactEditor) {
        detach = notes.attachReactEditor(editor);
        return;
      }
      const ownerWindow = host.ownerDocument.defaultView;
      if (!disposed && ownerWindow) timer = ownerWindow.setTimeout(attachWhenReady, 16);
    };
    attachWhenReady();
    return () => { disposed = true; host.ownerDocument.defaultView?.clearTimeout(timer); detach?.(); };
  }, [mount]);
  if (!mount) return null;
  const adapter = host.querySelector<HTMLDivElement>('#notes .notes-in');
  if (!adapter) return null;
  return createPortal(<div ref={editorRef} className="notes-in" contentEditable={!!slide} role="textbox" aria-multiline="true" aria-label="Speaker notes" data-ph={adapter.dataset.ph || ''} spellCheck={adapter.spellcheck} onInput={(event) => {
    if (!slide || currentSlide(host) !== slide) return;
    runtime(host)?.panes?.notes?.reactInput?.(event.currentTarget);
    recordInput();
  }} onPaste={(event) => runtime(host)?.panes?.notes?.reactPaste?.(event.nativeEvent)} onFocus={() => runtime(host)?.panes?.notes?.reactFocus?.()} />, mount, 'pptx-notes');
}
