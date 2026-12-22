import { useVibeOffice } from '@vibeoffice/core';

export function ThemeGallery() {
  const { looks, look, setLook, translate } = useVibeOffice();
  const notes = {
    classic: translate('The classic blue toolbars and menus.'),
    paper: translate('Light and calm: warm paper tones, one teal accent, rounded shapes.'),
    paper2016: translate('Paper with tabs of commands, grouped by task, instead of menus and toolbars.'),
  };
  return <div className="suite-look-list">
    {looks.map(({ id, name }) => {
      const ribbon = id === 'paper2016';
      return <button type="button" className="suite-look-card" key={id} aria-pressed={look === id} onClick={() => setLook(id)}>
        <span className="suite-look-preview" data-look={id} aria-hidden="true">
          <span className={ribbon ? 'suite-look-tabs' : 'suite-look-menu'}>
            <span>{translate('File')}</span><span>{ribbon ? translate('Home') : translate('Edit')}</span>
            <span>{ribbon ? translate('Insert') : translate('View')}</span><span>{ribbon ? translate('View') : translate('Insert')}</span>
          </span>
          {ribbon ? <span className="suite-look-ribbon">
            {[3, 5, 3, 1].map((count, group) => <span key={group}>
              {Array.from({ length: count }, (_, i) => <i key={i} />)}
            </span>)}
          </span> : <span className="suite-look-toolbar"><i /><i /><i /><b /><i /><i /><i /></span>}
          <span className="suite-look-body">
            <span className="suite-look-page"><b /><i /><i /><i /><i /><i /></span>
            <span className="suite-look-pane"><b /><i /><i /><s /><i /></span>
          </span>
          <span className="suite-look-status" />
        </span>
        <b>{translate(name)}</b><small>{notes[id]}</small>
      </button>;
    })}
  </div>;
}
