import { useEffect, useRef, useState, type KeyboardEvent } from 'react';
import { writeClipboardText } from './clipboard-text.js';
import { OfficeDialog } from './dialog.js';
import { useVibeOffice } from './react-bridge.js';

export interface LinkRequest {
  url: string;
  mail: boolean;
  respond: () => void;
}

interface LinkDialogProps {
  request: LinkRequest;
  onClose: () => void;
}

/** Security interstitial for document links: show and copy the address, never navigate to it. */
export function LinkDialog({ request, onClose }: LinkDialogProps) {
  const { translate } = useVibeOffice();
  const [copied, setCopied] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);
  const finish = () => {
    request.respond();
    onClose();
  };
  useEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  const attempt = useRef(0);
  const copy = async () => {
    const input = inputRef.current;
    if (!input) return;
    const id = ++attempt.current;
    const owner = input.ownerDocument;
    setCopied(false);
    let success = await writeClipboardText(owner.defaultView, request.url);
    if (id !== attempt.current || inputRef.current !== input || !input.isConnected || input.value !== request.url) return;
    if (!success) {
      input.focus();
      input.select();
      try { success = owner.execCommand('copy'); }
      catch { /* Leave the address selected for manual copy. */ }
    }
    setCopied(success);
  };
  const onAddressKey = (event: KeyboardEvent<HTMLInputElement>) => {
    if (event.key !== 'Enter' || event.shiftKey || event.nativeEvent.isComposing) return;
    event.preventDefault();
    void copy();
  };

  return <OfficeDialog title={translate('Hyperlink')} className="vibeoffice-link-dialog" style={{ width: 'min(92vw, 440px)' }} onRequestClose={finish}>
    <div className="vibeoffice-link-dialog__body">
      <p>{translate('This link goes to:')}</p>
      <input ref={inputRef} id="vibeoffice-link-address" aria-label={translate('Address')} type="text" readOnly spellCheck={false} value={request.url} onKeyDown={onAddressKey} />
      <p>{request.mail
        ? translate('To write to this address, copy it and paste it into your e-mail program.')
        : translate("Links in documents can lead to harmful sites. If you trust this one, copy its address and paste it into your browser's address bar.")}</p>
      <p className="vibeoffice-link-dialog__copied" role="status">{copied ? translate('Copied.') : ''}</p>
    </div>
    <div className="vibeoffice-link-dialog__actions">
      <button className="primary" type="button" onClick={() => { void copy(); }}>{translate('Copy Address')}</button>
      <button type="button" onClick={finish}>{translate('Close')}</button>
    </div>
  </OfficeDialog>;
}
