import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPPermission } from '@microsoft/sp-page-context';
import styles from '../../../common/Liber.module.scss';
import { CACHE_NAMES, getSubwebs, withCache, type ILiberWeb } from '../../../common/liberApi';
import { LiberHeader } from '../../../common/LiberHeader';
import StudyGuideTree from './StudyGuideTree';
import SiteMap from './SiteMap';
import StructureEditorTools from './StructureEditorTools';

export type SubsitesMode = 'Domeinen' | 'Modules';

export interface ILiberSubsitesProps {
  context: WebPartContext;
  /** Domeinen = vakpagina (met studiewijzers en sitemap), Modules = domeinpagina. */
  mode: SubsitesMode;
  showStudyGuides: boolean;
  showSiteMap: boolean;
}

type State = { status: 'loading' } | { status: 'error'; message: string } | { status: 'done'; webs: ILiberWeb[] };

/** Vervangt SiteStructure.js op de vak- en domeinpagina. */
const LiberSubsites: React.FC<ILiberSubsitesProps> = ({ context, mode, showStudyGuides, showSiteMap }) => {
  const [state, setState] = React.useState<State>({ status: 'loading' });
  const canManage = context.pageContext.web.permissions.hasPermission(SPPermission.manageSubwebs);
  const isVak = mode === 'Domeinen';

  React.useEffect(() => {
    let cancelled = false;
    const webUrl = context.pageContext.web.absoluteUrl;
    withCache(context, CACHE_NAMES.webs(webUrl), () => getSubwebs(context, webUrl), webs => {
      if (!cancelled) setState({ status: 'done', webs });
    }).catch((err: Error) => !cancelled && setState({ status: 'error', message: err.message }));
    return () => {
      cancelled = true;
    };
  }, [context]);

  const webs = state.status === 'done' ? state.webs : [];

  return (
    <div className={styles.liber}>
      {canManage && <StructureEditorTools context={context} mode={mode} />}
      {isVak && showStudyGuides && <StudyGuideTree context={context} />}

      <LiberHeader id="ContentBlock-Header" title={mode} />
      <div id="webcontainer">
        <ul id="weblistContainer" className={webs.length > 10 ? 'liber-columns' : undefined}>
          {state.status === 'loading' && <li id="weblistContent-link" className="liber-empty">Laden…</li>}
          {state.status === 'error' && (
            <li id="weblistContent-link" className="liber-error">Kon {mode.toLowerCase()} niet laden ({state.message})</li>
          )}
          {state.status === 'done' && webs.length === 0 && <li id="weblistContent-link">&nbsp;Er is niets gevonden</li>}
          {webs.map(w => (
            <li id="weblistContent-link" key={w.serverRelativeUrl}>
              <a href={w.serverRelativeUrl}>{w.title}</a>
            </li>
          ))}
        </ul>
      </div>

      {isVak && showSiteMap && state.status === 'done' && <SiteMap context={context} domains={webs} />}
    </div>
  );
};

export default LiberSubsites;
