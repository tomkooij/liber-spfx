import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { createSubweb, renameCurrentWeb, toUrlSegment, WEB_TEMPLATES } from '../../../common/liberApi';
import type { SubsitesMode } from './LiberSubsites';

/**
 * Editor Tools van SiteStructure.js (alleen voor gebruikers met manageSubwebs):
 *  - vakpagina: "Domein toevoegen" en "Leerdoel, leerlijn of studiewijzer plaatsen" (naar Vakinhoud)
 *  - domeinpagina: "Domein hernoemen" en "Module toevoegen"
 */
const StructureEditorTools: React.FC<{ context: WebPartContext; mode: SubsitesMode }> = ({ context, mode }) => {
  const web = context.pageContext.web;
  const isVak = mode === 'Domeinen';
  const kind = isVak ? 'Domein' : 'Module';

  const [createOpen, setCreateOpen] = React.useState(false);
  const [renameOpen, setRenameOpen] = React.useState(false);
  const [createTitle, setCreateTitle] = React.useState('');
  const [renameTitle, setRenameTitle] = React.useState(web.title);
  const [busy, setBusy] = React.useState<string | undefined>(undefined);
  const [error, setError] = React.useState<string | undefined>(undefined);

  const doCreate = async (): Promise<void> => {
    const title = createTitle.trim();
    if (!title || busy) return;
    const lidwoord = isVak ? 'Het domein' : 'De module';
    if (!window.confirm(`${lidwoord} met de titel "${title}" zal worden aangemaakt. Doorgaan?`)) return;
    setBusy(`${kind} wordt aangemaakt, dit kan een minuut duren…`);
    setError(undefined);
    try {
      await createSubweb(context, title, WEB_TEMPLATES[kind]);
      window.location.reload();
    } catch (err) {
      setBusy(undefined);
      setError(`${kind} aanmaken mislukt: ${(err as Error).message}`);
    }
  };

  const doRename = async (): Promise<void> => {
    const title = renameTitle.trim();
    if (!title || busy) return;
    if (!window.confirm(`Weet je zeker dat je het domein wilt hernoemen naar "${title}"?`)) return;
    setBusy('Domein wordt hernoemd…');
    setError(undefined);
    try {
      await renameCurrentWeb(context, title);
      window.location.reload();
    } catch (err) {
      setBusy(undefined);
      setError(`Hernoemen mislukt: ${(err as Error).message}`);
    }
  };

  const onEnter = (action: () => Promise<void>): ((e: React.KeyboardEvent<HTMLInputElement>) => void) => (e: React.KeyboardEvent<HTMLInputElement>): void => {
    if (e.key === 'Enter') {
      e.preventDefault();
      action().catch(() => undefined);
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
        {!isVak && (
          <li className="EditorBlock-List-Item">
            <button type="button" className="liber-linkbutton" onClick={() => setRenameOpen(!renameOpen)}>
              Domein hernoemen
            </button>
            {renameOpen && (
              <div id="RenameWebForm" className="liber-form">
                <span>
                  Titel: <input type="text" value={renameTitle} onChange={e => setRenameTitle(e.target.value)} onKeyDown={onEnter(doRename)} />
                </span>
                <button type="button" className="liber-linkbutton" style={{ width: 'auto' }} onClick={() => doRename()}>
                  Hernoemen
                </button>
              </div>
            )}
          </li>
        )}
        <li className="EditorBlock-List-Item">
          <button type="button" className="liber-linkbutton" onClick={() => setCreateOpen(!createOpen)}>
            {kind} toevoegen
          </button>
          {createOpen && (
            <div id="CreateWebForm" className="liber-form">
              <span>
                Titel: <input type="text" value={createTitle} onChange={e => setCreateTitle(e.target.value)} onKeyDown={onEnter(doCreate)} />
              </span>
              <button type="button" className="liber-linkbutton" style={{ width: 'auto' }} onClick={() => doCreate()}>
                {kind} aanmaken
              </button>
              {createTitle.trim() && (
                <span className="liber-source-badge">
                  URL: {web.serverRelativeUrl.replace(/\/$/, '')}/{toUrlSegment(createTitle)}
                </span>
              )}
            </div>
          )}
        </li>
        {isVak && (
          <li className="EditorBlock-List-Item">
            <a href={`${web.absoluteUrl}/Vakinhoud`}>Leerdoel, leerlijn of studiewijzer plaatsen</a>
          </li>
        )}
      </ul>
    </div>
  );
};

export default StructureEditorTools;
