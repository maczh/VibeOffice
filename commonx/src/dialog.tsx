import { useEffect, useId, useRef, type CSSProperties, type PointerEvent, type ReactNode } from 'react';

export interface OfficeDialogProps {
  title: string;
  children: ReactNode;
  className?: string;
  style?: CSSProperties;
  modal?: boolean;
  onRequestClose?: () => void;
  onDefaultAction?: () => void;
}

// Keep the dialog's own centering transform intact.
function translateDialog(dialog: HTMLDialogElement, offset: { x: number; y: number }, dx: number, dy: number) {
  offset.x += dx;
  offset.y += dy;
  dialog.style.translate = `${offset.x}px ${offset.y}px`;
}

/** Native, focus-trapping dialog primitive shared by the suite and editor packages. */
export function OfficeDialog({ title, children, className, style, modal = true, onRequestClose, onDefaultAction }: OfficeDialogProps) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const previousFocus = useRef<HTMLElement | null>(null);
  const closeRef = useRef(onRequestClose);
  const defaultRef = useRef(onDefaultAction);
  const titleId = useId();
  closeRef.current = onRequestClose;
  defaultRef.current = onDefaultAction;

  const drag = useRef<{ id: number; x: number; y: number } | null>(null);
  const offset = useRef({ x: 0, y: 0 });
  const startDrag = (event: PointerEvent<HTMLHeadingElement>) => {
    const dialog = dialogRef.current;
    if (!dialog || event.button !== 0 || !event.isPrimary || drag.current) return;
    event.preventDefault(); // Preserve the focused control and its selection.
    event.currentTarget.setPointerCapture(event.pointerId);
    const rect = dialog.getBoundingClientRect();
    drag.current = { id: event.pointerId, x: event.clientX - rect.left, y: event.clientY - rect.top };
  };
  const moveDrag = (event: PointerEvent<HTMLHeadingElement>) => {
    const dialog = dialogRef.current, view = dialog?.ownerDocument.defaultView;
    const start = drag.current;
    if (!dialog || !view || !start || start.id !== event.pointerId) return;
    const rect = dialog.getBoundingClientRect();
    const left = Math.max(60 - rect.width, Math.min(view.innerWidth - 60, event.clientX - start.x));
    const top = Math.max(0, Math.min(view.innerHeight - 30, event.clientY - start.y));
    translateDialog(dialog, offset.current, left - rect.left, top - rect.top);
  };
  const endDrag = (event: PointerEvent<HTMLHeadingElement>) => {
    if (drag.current?.id === event.pointerId) drag.current = null;
  };

  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;
    previousFocus.current = dialog.ownerDocument.activeElement as HTMLElement | null;
    if (modal) dialog.showModal(); else dialog.show();
    const onCancel = () => closeRef.current?.();
    const onKeyDown = (event: KeyboardEvent) => {
      // Without an explicit default, let the browser submit the active form.
      const action = defaultRef.current;
      if (!action || event.defaultPrevented || event.key !== 'Enter' || event.shiftKey || event.isComposing) return;
      const target = event.target as HTMLElement | null;
      if (target?.isContentEditable || target?.closest('form,textarea,select,button,a[href]')) return;
      event.preventDefault();
      action();
    };
    const onResize = () => {
      const view = dialog.ownerDocument.defaultView;
      if (!view) return;
      const rect = dialog.getBoundingClientRect();
      const dx = rect.left < 60 - rect.width ? 60 - rect.width - rect.left : rect.right > view.innerWidth - 60 ? view.innerWidth - 60 - rect.right : 0;
      const dy = rect.top < 0 ? -rect.top : rect.bottom > view.innerHeight - 30 ? view.innerHeight - 30 - rect.bottom : 0;
      if (dx || dy) translateDialog(dialog, offset.current, dx, dy);
    };
    const view = dialog.ownerDocument.defaultView;
    dialog.addEventListener('cancel', onCancel);
    dialog.addEventListener('keydown', onKeyDown);
    view?.addEventListener('resize', onResize);
    return () => {
      dialog.removeEventListener('cancel', onCancel);
      dialog.removeEventListener('keydown', onKeyDown);
      view?.removeEventListener('resize', onResize);
      if (dialog.open) dialog.close();
      const prior = previousFocus.current;
      if (prior?.isConnected && prior !== dialog.ownerDocument.body) {
        try { prior.focus({ preventScroll: true }); } catch { /* host focus policy may reject it */ }
      }
    };
  }, [modal]);

  return <dialog ref={dialogRef} style={style} className={['vibeoffice-dialog', className].filter(Boolean).join(' ')} aria-modal={modal ? true : undefined} aria-labelledby={titleId}>
    <h2 id={titleId} onPointerDown={startDrag} onPointerMove={moveDrag}
      onPointerUp={endDrag} onPointerCancel={endDrag} onLostPointerCapture={endDrag}>{title}</h2>
    {children}
  </dialog>;
}
