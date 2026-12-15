import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPPermission } from '@microsoft/sp-page-context';
import styles from '../../common/Liber.module.scss';
import { deleteCurrentWeb, getLiberLevel, renameCurrentWeb } from '../../common/liberApi';
import { ChevronIcon } from '../../common/Icons';

/**
 * Vervangt EditorTools.js. Alleen zichtbaar voor gebruikers met editListItems op de module.
 * Hernoemen en verwijderen werken op de subsite waarin het webonderdeel staat. Die twee vragen
 * manageWeb en staan er alleen op een module (niveau 3), zodat een verkeerd geplaatst webonderdeel
 * nooit een vak of domein kan verwijderen.
 */
const LiberEditorTools: React.FC<{ context: WebPartContext }> = ({ context }) => {
  const web = context.pageContext.web;
  const canEdit = web.permissions.hasPermission(SPPermission.editListItems);
  const canManageModule = getLiberLevel(context) === 3 && web.permissions.hasPermission(SPPermission.manageWeb);

  const [open, setOpen] = React.useState(false);
  const [renameOpen, setRenameOpen] = React.useState(false);
  const [newTitle, setNewTitle] = React.useState(web.title);
  const [busy, setBusy] = React.useState<string | undefined>(undefined);
  const [error, setError] = React.useState<string | undefined>(undefined);

  if (!canEdit) {
    return null;
  }

  const webUrl = web.serverRelativeUrl.replace(/\/$/, '');

  const doRename = async (): Promise<void> => {
    const title = newTitle.trim();
    if (!title || busy) return;
    if (!window.confirm(`Weet je zeker dat je de module wilt hernoemen naar "${title}"?`)) return;
    setBusy('Module wordt hernoemd…');
    setError(undefined);
    try {
      await renameCurrentWeb(context, title);
      window.location.reload();
    } catch (err) {
      setBusy(undefined);
      setError(`Hernoemen mislukt: ${(err as Error).message}`);
    }
  };

  const doDelete = async (): Promise<void> => {
    if (busy) return;
    if (!window.confirm(`Weet je zeker dat je de module "${web.title}" wilt verwijderen?`)) return;
    // Extra controle t.o.v. het origineel: dit verwijdert de hele subsite met alle inhoud.
    const typed = window.prompt(`Typ de naam van de module ("${web.title}") om het verwijderen te bevestigen:`);
    if (typed === null || typed.trim() !== web.title) {
      if (typed !== null) window.alert('De naam klopt niet. De module is niet verwijderd.');
      return;
    }
    setBusy('Module wordt verwijderd, de pagina gaat daarna naar het bovenliggende domein.');
    setError(undefined);
    try {
      await deleteCurrentWeb(context);
      window.location.href = webUrl.substring(0, webUrl.lastIndexOf('/'));
    } catch (err) {
      setBusy(undefined);
      setError(`Verwijderen mislukt: ${(err as Error).message}`);
    }
  };

  return (
    <div id="EditorBlock" className={styles.liber}>
      <div id="EditorBlock-Header" className="ms-webpart-chrome-title">
        <button type="button" onClick={() => setOpen(!open)} aria-expanded={open}>
          <span className="js-webpart-titleCell">
            <h2 className="ms-webpart-titleText">Editor Tools</h2>
          </span>
          <ChevronIcon open={open} />
        </button>
      </div>
      {open && (
        <ul id="EditorBlock-List">
          {busy && <li className="EditorBlock-List-Item liber-empty">{busy}</li>}
          {error && <li className="EditorBlock-List-Item liber-error">{error}</li>}
          {canManageModule && (
            <>
              <li className="EditorBlock-List-Item">
                <button type="button" className="liber-linkbutton" onClick={() => setRenameOpen(!renameOpen)}>
                  Module hernoemen
                </button>
                {renameOpen && (
                  <div id="CreateWebForm">
                    <span>
                      Titel:{' '}
                      <input
                        type="text"
                        value={newTitle}
                        onChange={e => setNewTitle(e.target.value)}
                        onKeyDown={e => {
                          if (e.key === 'Enter') {
                            e.preventDefault();
                            doRename().catch(() => undefined);
                          }
                        }}
                      />
                    </span>
                    <button
                      type="button"
                      className="liber-linkbutton"
                      style={{ width: 'auto' }}
                      disabled={!!busy}
                      onClick={() => doRename()}
                    >
                      Hernoemen
                    </button>
                  </div>
                )}
              </li>
              <li className="EditorBlock-List-Item">
                <button type="button" className="liber-linkbutton" disabled={!!busy} onClick={() => doDelete()}>
                  Module verwijderen
                </button>
              </li>
            </>
          )}
          <li className="EditorBlock-List-Item"><a href={`${webUrl}/Documenten`}>Documenten beheren</a></li>
          <li className="EditorBlock-List-Item"><a href={`${webUrl}/Paginas`}>Paginas beheren</a></li>
          <li className="EditorBlock-List-Item"><a href={`${webUrl}/Lists/Handige%20links`}>Links beheren</a></li>
          <li className="EditorBlock-List-Item"><a href={`${webUrl}/Lesplan`}>Lesplannen beheren</a></li>
        </ul>
      )}
    </div>
  );
};

export default LiberEditorTools;
