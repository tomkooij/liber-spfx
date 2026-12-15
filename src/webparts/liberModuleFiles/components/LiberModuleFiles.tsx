import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import styles from '../../../common/Liber.module.scss';
import { CACHE_NAMES, getModuleFiles, displayName, withCache, type ILiberFile, type LiberCategory } from '../../../common/liberApi';
import { getFileLinks } from '../../../common/fileLinks';
import { AppIcon, ExternalLinkIcon } from '../../../common/Icons';
import { LiberHeader } from '../../../common/LiberHeader';

export interface ILiberModuleFilesProps {
  context: WebPartContext;
  category: LiberCategory;
  includePages: boolean;
  showSource: boolean;
}

type State =
  | { status: 'loading' }
  | { status: 'error'; message: string }
  | { status: 'done'; files: ILiberFile[] };

const EMPTY_TEXT: Record<LiberCategory, string> = {
  Compendium: 'Geen compendium gevonden',
  Opdrachten: 'Geen opdrachten gevonden',
  Toetsen: 'Geen toetsen gevonden'
};

const LiberModuleFiles: React.FC<ILiberModuleFilesProps> = ({ context, category, includePages, showSource }) => {
  const [state, setState] = React.useState<State>({ status: 'loading' });

  React.useEffect(() => {
    let cancelled = false;
    setState({ status: 'loading' });
    withCache(context, CACHE_NAMES.files(context, category, includePages), () => getModuleFiles(context, category, includePages), files => {
      if (!cancelled) setState({ status: 'done', files });
    }).catch((err: Error) => !cancelled && setState({ status: 'error', message: err.message }));
    return () => {
      cancelled = true;
    };
  }, [context, category, includePages]);

  const origin = new URL(context.pageContext.web.absoluteUrl).origin;
  const itemClass = `Results-${category}-List-Item`;

  return (
    <div id={`Results-${category}`} className={styles.liber}>
      <LiberHeader id={`Results-${category}-Header`} title={category} />
      <ul id={`Results-${category}-List`}>
        {state.status === 'loading' && <li className={`${itemClass} liber-empty`}>Laden…</li>}
        {state.status === 'error' && (
          <li className={`${itemClass} liber-error`}>Kon {category.toLowerCase()} niet laden ({state.message})</li>
        )}
        {state.status === 'done' && state.files.length === 0 && (
          <li className={itemClass}>{EMPTY_TEXT[category]}</li>
        )}
        {state.status === 'done' &&
          state.files.map(file => {
            const links = getFileLinks(file, origin);
            return (
              <li key={file.fileRef} className={itemClass}>
                <a href={links.browserUrl} target="_blank" rel="noopener noreferrer" title="Klik hier om te openen in een nieuw tab">
                  <ExternalLinkIcon />
                </a>
                {links.appUrl && links.appKind && (
                  <a
                    href={links.appUrl}
                    title={links.appKind === 'pdf' ? 'Klik hier om de PDF te openen' : 'Klik hier om te openen in Office app'}
                    {...(links.appNewTab ? { target: '_blank', rel: 'noopener noreferrer' } : {})}
                  >
                    <AppIcon kind={links.appKind} />
                  </a>
                )}
                <span>{displayName(file.fileLeafRef)}</span>
                {showSource && <span className="liber-source-badge">({file.source})</span>}
              </li>
            );
          })}
      </ul>
    </div>
  );
};

export default LiberModuleFiles;
