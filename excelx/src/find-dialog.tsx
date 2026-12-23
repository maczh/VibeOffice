import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import './find-dialog.css';
import { useExcelxRuntime } from './editor-host';

type SearchState = { what: string; with: string; within: 'sheet' | 'workbook'; by: 'rows' | 'cols'; lookIn: 'formulas' | 'values' | 'comments'; matchCase: boolean; whole: boolean; more: boolean };
type Result = { index: number; book: string; sheet: string; name: string; cell: string; value: string; formula: string };
type Catalog = { mode: number; state: SearchState; results: Result[]; status: string };
type Action = (action: string, key?: string, value?: string | number | boolean) => boolean;
type Runtime = { grid?: { focus(): void }; dlg?: { reactFindCatalog?(): Catalog | null; reactFindAction?: Action }; bus?: { on(event: string, listener: () => void): () => void }; t?(message: string, ...args: unknown[]): string };
/** Modeless React Find/Replace window; workbook matching and replacement remain in Excelx operations. */
export function ExcelxFindDialog() {
  const runtime = useExcelxRuntime<Runtime>();
  const [catalog, setCatalog] = useState<Catalog | null>(null);
  // Selection snapshots reuse result objects; each Find All creates fresh ones.
  const [selected, setSelected] = useState<Result | null>(null);
  const id = useId().replaceAll(':', '');
  useEffect(() => {
    const refresh = () => {
      const next = runtime?.dlg?.reactFindCatalog?.() || null;
      if (!next?.results.length) setSelected(null);
      setCatalog(next);
    };
    const off = runtime?.bus?.on('excelx-find-dialog', refresh);
    const offBook = runtime?.bus?.on('book', () => runtime.dlg?.reactFindAction?.('book'));
    return () => { offBook?.(); off?.(); if (runtime?.dlg?.reactFindCatalog?.()) runtime.dlg.reactFindAction?.('close'); };
  }, [runtime]);
  const query = useRef<HTMLInputElement>(null);
  const returnToGrid = useRef(false);
  const open = !!catalog;
  useLayoutEffect(() => {
    if (open) query.current?.select();
    else if (returnToGrid.current) {
      returnToGrid.current = false;
      runtime?.grid?.focus();
    }
  }, [open, runtime]);
  if (!catalog) return null;
  const t = (message: string, ...args: unknown[]) => runtime?.t?.(message, ...args) || message;
  const action = runtime?.dlg?.reactFindAction;
  const set = (key: keyof SearchState, value: string | boolean) => action?.('set', key, value);
  const mnemonic = (value: string) => t(value).replace('&', '');
  const labels = [t('Fi&nd').replace('&', ''), t('Re&place').replace('&', '')];
  const tabId = (index: number) => `${id}-find-tab-${index}`;
  const panelId = `${id}-find-panel`;
  const findOnEnter = (event: React.KeyboardEvent<HTMLInputElement>) => {
    if (event.key !== 'Enter' || event.nativeEvent.isComposing || event.defaultPrevented) return;
    if (event.shiftKey && event.currentTarget !== query.current) return;
    event.preventDefault(); event.stopPropagation();
    action?.(event.shiftKey ? 'previous' : 'next');
  };
  const close = () => {
    returnToGrid.current = true;
    if (!action?.('close')) returnToGrid.current = false;
  };
  return <section className="dlg excelx-find-dialog" role="dialog" aria-label={t('Find and Replace')} onKeyDown={(event) => {
    if (event.defaultPrevented || event.nativeEvent.isComposing) return;
    if (event.key === 'Escape') {
      event.preventDefault(); event.stopPropagation(); close();
    }
  }}>
    <div className="dlg-ttl">{t('Find and Replace')}</div>
    <div className="dlg-body">
      <div className="excelx-find-dialog__tabs" role="tablist" aria-label={t('Find and Replace')}>
        {labels.map((label, index) => <button type="button" role="tab" id={tabId(index)} aria-controls={panelId} aria-selected={catalog.mode === index} tabIndex={catalog.mode === index ? 0 : -1} key={label} onClick={() => action?.('tab', undefined, index)} onKeyDown={(event) => {
          const next = event.key === 'ArrowRight' ? (index + 1) % 2
            : event.key === 'ArrowLeft' ? (index - 1 + 2) % 2
              : event.key === 'Home' ? 0
                : event.key === 'End' ? 1 : -1;
          if (next < 0) return;
          event.preventDefault();
          action?.('tab', undefined, next);
          event.currentTarget.parentElement?.querySelectorAll<HTMLButtonElement>('[role="tab"]')[next]?.focus();
        }}>{label}</button>)}
      </div>
      <div id={panelId} aria-labelledby={tabId(catalog.mode)} role="tabpanel" className="excelx-find-dialog__form">
        <label>{mnemonic('Fi&nd what:')}<input ref={query} value={catalog.state.what} onChange={(event) => set('what', event.currentTarget.value)} onKeyDown={findOnEnter} /></label>
        {catalog.mode === 1 && <label>{mnemonic('R&eplace with:')}<input onKeyDown={findOnEnter} value={catalog.state.with} onChange={(event) => set('with', event.currentTarget.value)} /></label>}
        <button type="button" aria-expanded={catalog.state.more} onClick={() => set('more', !catalog.state.more)}>{t(catalog.state.more ? 'Options <<' : 'Op&tions >>').replace('&', '')}</button>
        {catalog.state.more && <div className="excelx-find-dialog__options">
          <label>{mnemonic('Wit&hin:')}<select value={catalog.state.within} onChange={(event) => set('within', event.currentTarget.value)}><option value="sheet">{t('Sheet')}</option><option value="workbook">{t('Workbook')}</option></select></label>
          <label>{mnemonic('&Search:')}<select value={catalog.state.by} onChange={(event) => set('by', event.currentTarget.value)}><option value="rows">{t('By Rows')}</option><option value="cols">{t('By Columns')}</option></select></label>
          <label>{mnemonic('&Look in:')}<select value={catalog.state.lookIn} onChange={(event) => set('lookIn', event.currentTarget.value)}><option value="formulas">{t('Formulas')}</option><option value="values">{t('Values')}</option><option value="comments">{t('Comments')}</option></select></label>
          <label><input type="checkbox" checked={catalog.state.matchCase} onChange={(event) => set('matchCase', event.currentTarget.checked)} />{mnemonic('Match &case')}</label>
          <label><input type="checkbox" checked={catalog.state.whole} onChange={(event) => set('whole', event.currentTarget.checked)} />{mnemonic('Match entire cell c&ontents')}</label>
        </div>}
      </div>
      {catalog.results.length > 0 && <div className="excelx-find-dialog__results"><table className="fr-table"><thead><tr>{['Book|workbook', 'Sheet', 'Name', 'Cell', 'Value', 'Formula'].map((heading) => <th key={heading}>{t(heading)}</th>)}</tr></thead><tbody>{catalog.results.map((result) => <tr key={`${result.book}-${result.sheet}-${result.cell}`} className={selected === result ? 'on' : undefined} aria-selected={selected === result} onClick={() => { if (action?.('select', undefined, result.index)) setSelected(result); }}><td translate="no">{result.book}</td><td translate="no">{result.sheet}</td><td translate="no">{result.name}</td><td translate="no">{result.cell}</td><td translate="no">{result.value}</td><td translate="no">{result.formula}</td></tr>)}</tbody></table></div>}
      <div className="hint" aria-live="polite">{catalog.status}</div>
    </div>
    <div className="dlg-foot">
      {catalog.mode === 1 && <><button type="button" onClick={() => action?.('replaceAll')}>{mnemonic('Replace &All')}</button><button type="button" onClick={() => action?.('replace')}>{mnemonic('&Replace')}</button></>}
      <button type="button" onClick={() => action?.('all')}>{mnemonic('F&ind All')}</button>
      <button type="button" className="primary" onClick={() => action?.('next')}>{mnemonic('&Find Next')}</button>
      <button type="button" onClick={close}>{t('Close')}</button>
    </div>
  </section>;
}
