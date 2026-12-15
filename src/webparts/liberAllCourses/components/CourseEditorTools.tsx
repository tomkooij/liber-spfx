import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { createSubweb, toUrlSegment, WEB_TEMPLATES } from '../../../common/liberApi';

/** Editor Tools van SiteStructureAlleVakken.js: "Vak toevoegen" (alleen op de root, met manageSubwebs). */
const CourseEditorTools: React.FC<{ context: WebPartContext }> = ({ context }) => {
  const [open, setOpen] = React.useState(false);
  const [title, setTitle] = React.useState('');
  const [busy, setBusy] = React.useState<string | undefined>(undefined);
  const [error, setError] = React.useState<string | undefined>(undefined);

  const create = async (): Promise<void> => {
    const t = title.trim();
    if (!t || busy) return;
    if (!window.confirm(`Het vak met de titel "${t}" zal worden aangemaakt. Doorgaan?`)) return;
    setBusy('Vak wordt aangemaakt, dit kan een minuut duren…');
    setError(undefined);
    try {
      await createSubweb(context, t, WEB_TEMPLATES.Vak);
      window.location.reload();
    } catch (err) {
      setBusy(undefined);
      setError(`Vak aanmaken mislukt: ${(err as Error).message}`);
    }
  };

  return (
    <div id="EditorBlock">
      <div id="EditorBlock-Header" className="ms-webpart-chrome-title">
        <span className="js-webpart-titleCell">
          <h2 className="ms-webpart-titleText">Editor Tools</h2>
        </span>
      </div>
      <ul id="EditorBlock-List">
        {busy && <li className="EditorBlock-List-Item liber-empty">{busy}</li>}
        {error && <li className="EditorBlock-List-Item liber-error">{error}</li>}
        <li className="EditorBlock-List-Item">
          <button type="button" className="liber-linkbutton" onClick={() => setOpen(!open)}>
            Vak toevoegen
          </button>
          {open && (
            <div id="CreateWebForm" className="liber-form">
              <span>
                Titel:{' '}
                <input
                  type="text"
                  value={title}
                  onChange={e => setTitle(e.target.value)}
                  onKeyDown={(e: React.KeyboardEvent<HTMLInputElement>): void => {
                    if (e.key === 'Enter') {
                      e.preventDefault();
                      create().catch(() => undefined);
                    }
                  }}
                />
              </span>
              <button type="button" className="liber-linkbutton" style={{ width: 'auto' }} onClick={() => create()}>
                Vak aanmaken
              </button>
              {title.trim() && (
                <span className="liber-source-badge">
                  URL: {context.pageContext.web.serverRelativeUrl.replace(/\/$/, '')}/{toUrlSegment(title)}
                </span>
              )}
            </div>
          )}
        </li>
      </ul>
    </div>
  );
};

export default CourseEditorTools;
