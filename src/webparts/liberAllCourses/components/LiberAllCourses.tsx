import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPPermission } from '@microsoft/sp-page-context';
import styles from '../../../common/Liber.module.scss';
import {
  CACHE_NAMES,
  withCache,
  FOLLOWED_CHANGED_EVENT,
  followSite,
  getFollowedSites,
  getLiberLevel,
  getSubwebs,
  notifyFollowedChanged,
  type ILiberWeb
} from '../../../common/liberApi';
import { LiberHeader } from '../../../common/LiberHeader';
import { CheckIcon, PlusIcon } from '../../../common/FollowIcons';
import CourseEditorTools from './CourseEditorTools';

export interface ILiberAllCoursesProps {
  context: WebPartContext;
  title: string;
  /** Titels die niet getoond worden (hoofdletterongevoelig), standaard "Zoeken". */
  exclude: string[];
}

type State = { status: 'loading' } | { status: 'error'; message: string } | { status: 'done'; webs: ILiberWeb[] };

const normalize = (url: string): string => {
  let u = url.replace(/\/$/, '');
  try {
    u = decodeURI(u);
  } catch {
    /* laat zo */
  }
  return u.toLowerCase();
};

/** Vervangt SiteStructureAlleVakken.js ("Alle vakken" op de rootpagina). */
const LiberAllCourses: React.FC<ILiberAllCoursesProps> = ({ context, title, exclude }) => {
  const [state, setState] = React.useState<State>({ status: 'loading' });
  const [followed, setFollowed] = React.useState<Set<string>>(new Set());
  const [busyUrl, setBusyUrl] = React.useState<string | undefined>(undefined);
  const [error, setError] = React.useState<string | undefined>(undefined);

  const origin = new URL(context.pageContext.site.absoluteUrl).origin;
  const excludeKey = exclude.map(e => e.trim().toLowerCase()).filter(Boolean).join('|');
  const isRoot = getLiberLevel(context) === 0;
  const canManage = isRoot && context.pageContext.web.permissions.hasPermission(SPPermission.manageSubwebs);

  React.useEffect(() => {
    let cancelled = false;
    const skip = new Set(excludeKey.split('|'));
    const siteUrl = context.pageContext.site.absoluteUrl;
    withCache(context, CACHE_NAMES.webs(siteUrl), () => getSubwebs(context, siteUrl), webs => {
      if (!cancelled) setState({ status: 'done', webs: webs.filter(w => !skip.has(w.title.trim().toLowerCase())) });
    }).catch((err: Error) => !cancelled && setState({ status: 'error', message: err.message }));
    return () => {
      cancelled = true;
    };
  }, [context, excludeKey]);

  // Welke vakken worden al gevolgd? Fouten hier zijn niet erg: dan toont elk vak een plusje.
  React.useEffect(() => {
    let cancelled = false;
    let latest = 0;
    const load = (): void => {
      // Alleen het antwoord op de laatste aanvraag telt: een trager, ouder antwoord mag een nieuwere stand niet overschrijven.
      const call = ++latest;
      withCache(context, CACHE_NAMES.followed, () => getFollowedSites(context), sites => {
        if (!cancelled && call === latest) setFollowed(new Set(sites.map(s => normalize(s.uri))));
      }).catch(() => undefined);
    };
    load();
    window.addEventListener(FOLLOWED_CHANGED_EVENT, load);
    return () => {
      cancelled = true;
      window.removeEventListener(FOLLOWED_CHANGED_EVENT, load);
    };
  }, [context]);

  const follow = async (web: ILiberWeb): Promise<void> => {
    if (busyUrl) return;
    const contentUri = origin + web.serverRelativeUrl;
    setBusyUrl(web.serverRelativeUrl);
    setError(undefined);
    try {
      await followSite(context, contentUri);
      setFollowed(prev => new Set(prev).add(normalize(contentUri)));
      notifyFollowedChanged();
    } catch (err) {
      setError(`Kon "${web.title}" niet volgen (${(err as Error).message})`);
    } finally {
      setBusyUrl(undefined);
    }
  };

  return (
    <div className={styles.liber}>
      {canManage && <CourseEditorTools context={context} />}
      {title && <LiberHeader id="AllCourses-Header" title={title} />}
      <div id="webcontainer">
        <ul id="weblistContainer">
          {state.status === 'loading' && <li id="weblistContent-link" className="liber-empty">Laden…</li>}
          {state.status === 'error' && (
            <li id="weblistContent-link" className="liber-error">Kon de vakken niet laden ({state.message})</li>
          )}
          {error && <li id="weblistContent-link" className="liber-error">{error}</li>}
          {state.status === 'done' && state.webs.length === 0 && (
            <li id="weblistContent-link" className="liber-empty">Geen vakken gevonden</li>
          )}
          {state.status === 'done' &&
            state.webs.map(web => {
              const isFollowed = followed.has(normalize(origin + web.serverRelativeUrl));
              return (
                <li id="weblistContent-link" key={web.serverRelativeUrl}>
                  <a href={web.serverRelativeUrl}>{web.title}</a>
                  {isFollowed ? (
                    <span className="listContentFollowingSocial is-followed" title="Staat in Mijn vakken">
                      <CheckIcon />
                    </span>
                  ) : (
                    <button
                      type="button"
                      className="listContentFollowingSocial"
                      title={`Voeg ${web.title} toe aan mijn vakken`}
                      aria-label={`Voeg ${web.title} toe aan mijn vakken`}
                      disabled={busyUrl === web.serverRelativeUrl}
                      onClick={() => follow(web)}
                    >
                      <PlusIcon />
                    </button>
                  )}
                </li>
              );
            })}
        </ul>
      </div>
    </div>
  );
};

export default LiberAllCourses;
