import { useLayoutEffect, useRef, useState, useSyncExternalStore } from 'react';
import { useVibeOffice } from '@vibeoffice/core';

export function FontSettings() {
  const { localFonts, translate } = useVibeOffice();
  const count = useSyncExternalStore(localFonts.subscribe, () => localFonts.list().length, () => 0);
  const supported = localFonts.supported();
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);
  const request = useRef<AbortController | null>(null);
  useLayoutEffect(() => () => request.current?.abort(), [localFonts]);

  async function load() {
    const controller = new AbortController();
    request.current = controller;
    setBusy(true);
    setError('');
    try { await localFonts.load(controller.signal); }
    catch (reason) {
      if (controller.signal.aborted) return;
      const denied = reason instanceof Error && ['NotAllowedError', 'SecurityError'].includes(reason.name);
      setError(denied ? translate('The fonts on this computer could not be listed: permission was not given.')
        : translate('The fonts on this computer could not be listed: {0}', reason instanceof Error ? reason.message : String(reason)));
    } finally {
      if (!controller.signal.aborted) setBusy(false);
    }
  }
  function forget() {
    request.current?.abort();
    setBusy(false);
    setError('');
    localFonts.forget();
  }
  return <div className="suite-fonts">
    <p role="status">{count ? translate('The Font boxes also list the {0} fonts installed on this computer.', count)
      : supported ? translate("The Font boxes list the frequently used Office fonts and the document's own. They can also list the fonts installed on this computer, once you allow it.")
        : translate("The Font boxes list the frequently used Office fonts and the document's own.")}</p>
    <div className="suite-font-actions">
      {supported && <button className="suite-font-load" type="button" disabled={busy} onClick={load}>{count ? translate('Reload fonts on this computer') : translate('Load fonts on this computer')}</button>}
      {count > 0 && <button className="suite-font-forget" type="button" onClick={forget}>{translate('Forget the list')}</button>}
    </div>
    {error && <p role="alert">{error}</p>}
  </div>;
}
