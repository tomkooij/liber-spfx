import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { CACHE_NAMES, getStudyGuides, naturalCompare, displayName, withCache, type IStudyGuideFile } from '../../../common/liberApi';
import { getFileLinks } from '../../../common/fileLinks';
import { LiberHeader } from '../../../common/LiberHeader';

export interface IFolderNode {
  name: string;
  folders: Map<string, IFolderNode>;
  files: IStudyGuideFile[];
}

/** Bouwt uit de paden ("Leerjaar 1/x.docx") een mappenboom. */
export function buildTree(files: IStudyGuideFile[]): IFolderNode {
  const root: IFolderNode = { name: '', folders: new Map(), files: [] };
  for (const file of files) {
    const parts = file.path.split('/');
    parts.pop(); // bestandsnaam
    let node = root;
    for (const part of parts) {
      let child = node.folders.get(part);
      if (!child) {
        child = { name: part, folders: new Map(), files: [] };
        node.folders.set(part, child);
      }
      node = child;
    }
    node.files.push(file);
  }
  return root;
}

/** Map in de studiewijzerboom; dicht bij het laden, zoals in de Liber-stylesheet (#StudyGuideListSubContainer display:none). */
const Folder: React.FC<{ node: IFolderNode; renderList: (node: IFolderNode) => React.ReactNode }> = ({ node, renderList }) => {
  const [open, setOpen] = React.useState(false);
  return (
    <li id="weblistContent-link">
      <span
        role="button"
        tabIndex={0}
        aria-expanded={open}
        onClick={() => setOpen(!open)}
        onKeyDown={e => {
          if (e.key === 'Enter' || e.key === ' ') {
            e.preventDefault();
            setOpen(!open);
          }
        }}
      >
        {open ? '▾ ' : '▸ '}
        {node.name}
      </span>
      {open && renderList(node)}
    </li>
  );
};

const FolderList: React.FC<{ node: IFolderNode; origin: string; isRoot: boolean }> = ({ node, origin, isRoot }) => {
  const folders = Array.from(node.folders.values()).sort((a, b) => naturalCompare(a.name, b.name));
  const files = [...node.files].sort((a, b) => naturalCompare(a.path, b.path));
  return (
    <ul id={isRoot ? 'StudyGuideListContainer' : 'StudyGuideListSubContainer'} style={isRoot ? undefined : { display: 'block' }}>
      {folders.map(folder => (
        <Folder key={folder.name} node={folder} renderList={n => <FolderList node={n} origin={origin} isRoot={false} />} />
      ))}
      {files.map(file => {
        const leaf = file.path.substring(file.path.lastIndexOf('/') + 1);
        const links = getFileLinks({ fileRef: file.fileRef, fileLeafRef: leaf, fileType: file.fileType, source: 'Documenten' }, origin);
        return (
          <li id="weblistContent-link" key={file.fileRef}>
            <a href={links.browserUrl} target="_blank" rel="noopener noreferrer">
              {displayName(leaf)}
            </a>
          </li>
        );
      })}
    </ul>
  );
};

type State = { status: 'loading' } | { status: 'error'; message: string } | { status: 'done'; files: IStudyGuideFile[] };

/** "Leerdoelen, leerlijnen + studiewijzers" uit de bibliotheek Vakinhoud (alleen op een vakpagina). */
const StudyGuideTree: React.FC<{ context: WebPartContext }> = ({ context }) => {
  const [state, setState] = React.useState<State>({ status: 'loading' });

  React.useEffect(() => {
    let cancelled = false;
    withCache(context, CACHE_NAMES.studyGuides(context), () => getStudyGuides(context), files => {
      if (!cancelled) setState({ status: 'done', files });
    }).catch((err: Error) => !cancelled && setState({ status: 'error', message: err.message }));
    return () => {
      cancelled = true;
    };
  }, [context]);

  const origin = new URL(context.pageContext.web.absoluteUrl).origin;

  return (
    <>
      <div className="liber-studyguide-header">
        <LiberHeader id="StudyGuide-Header" title="Leerdoelen, leerlijnen + studiewijzers" />
      </div>
      <div id="StudyGuideContainer">
        {state.status === 'loading' && <div className="liber-empty">Laden…</div>}
        {state.status === 'error' && <div className="liber-error">Kon studiewijzers niet laden ({state.message})</div>}
        {state.status === 'done' && state.files.length === 0 && <div className="liber-empty">Geen studiewijzers gevonden</div>}
        {state.status === 'done' && state.files.length > 0 && (
          <FolderList node={buildTree(state.files)} origin={origin} isRoot={true} />
        )}
      </div>
    </>
  );
};

export default StudyGuideTree;
