import { useEffect, useRef } from 'react';
import { useVibeOffice } from './react-bridge.js';

export interface ToastRequest {
  text: string;
  duration: number;
  action?: { label: string; run: () => void };
}

interface ToastProps {
  request: ToastRequest;
  onDismiss: () => void;
}

export function Toast({ request, onDismiss }: ToastProps) {
  const { translate } = useVibeOffice();
  const notice = useRef<HTMLDivElement>(null);
  useEffect(() => {
    const view = notice.current?.ownerDocument.defaultView;
    if (!view) return;
    const timer = view.setTimeout(onDismiss, request.duration);
    return () => view.clearTimeout(timer);
  }, [onDismiss, request]);

  const runAction = () => {
    // The action may synchronously publish a replacement notice.
    onDismiss();
    request.action?.run();
  };

  return <div ref={notice} className="toast vibeoffice-toast" role="status" aria-live="polite">
    <span>{request.text}</span>
    {request.action && <button className="toast-act" type="button" onClick={runAction}>{translate(request.action.label)}</button>}
  </div>;
}
