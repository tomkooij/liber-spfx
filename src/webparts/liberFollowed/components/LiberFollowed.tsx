import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import styles from '../../../common/Liber.module.scss';
import {
  CACHE_NAMES,
  withCache,
  FOLLOWED_CHANGED_EVENT,
  getFollowedSites,
  liberDepthOfUrl,
  notifyFollowedChanged,
  stopFollowingSite,
  type ILiberFollowedSite
} from '../../../common/liberApi';
import { LiberHeader } from '../../../common/LiberHeader';
import { CloseIcon } from '../../../common/FollowIcons';

export type FollowedKind = 'Vakken' | 'Modules';

export interface ILiberFollowedProps {
  context: WebPartContext;
  kind: FollowedKind;
  title: string;
}

type State = { status: 'loading' } | { status: 'error'; message: string } | { status: 'done'; sites: ILiberFollowedSite[] };

/** Vervangt FollowedCourses.js ("Mijn vakken") en FollowedModules.js ("Mijn modules") op de rootpagina. */
const LiberFollowed: React.FC<ILiberFollowedProps> = ({ context, kind, title }) => {
  const [state, setState] = React.useState<State>({ status: 'loading' });
  const [busyUri, setBusyUri] = React.useState<string | undefined>(undefined);
  const [error, setError] = React.useState<string | undefined>(undefined);
  const depth = kind === 'Vakken' ? 1 : 3;
  const ids = kind === 'Vakken' ? 'Courses' : 'Modules';

  const load = React.useCallback((): (() => void) => {
    let cancelled = false;
    withCache(context, CACHE_NAMES.followed, () => getFollowedSites(context), all => {
      if (!cancelled) setState({ status: 'done', sites: all.filter(s => liberDepthOfUrl(context, s.uri) === depth) });
    }).catch((err: Error) => !cancelled && setState({ status: 'error', message: err.message }));
    return () => {
      cancelled = true;
    };
  }, [context, depth]);

  React.useEffect(() => {
    let cancel = load();
    const onChanged = (): void => {
      cancel();
      cancel = load();
    };
    window.addEventListener(FOLLOWED_CHANGED_EVENT, onChanged);
    return () => {
      cancel();
      window.removeEventListener(FOLLOWED_CHANGED_EVENT, onChanged);
    };
  }, [load]);

  const unfollow = async (site: ILiberFollowedSite): Promise<void> => {
    if (busyUri) return;
    setBusyUri(site.uri);
    setError(undefined);
    try {
      await stopFollowingSite(context, site.uri);
      setState(prev => (prev.status === 'done' ? { status: 'done', sites: prev.sites.filter(s => s.uri !== site.uri) } : prev));
      notifyFollowedChanged();
    } catch (err) {
      setError(`Kon "${site.name}" niet ontvolgen (${(err as Error).message})`);
    } finally {
      setBusyUri(undefined);
    }
  };

  const itemId = `listContentFollowing${ids}-link`;
  const empty = kind === 'Vakken' ? 'Je volgt nog geen vakken' : 'Je volgt nog geen modules';

  return (
    <div className={styles.liber}>
      {title && <LiberHeader id={`Following${ids}-Header`} title={title} />}
      <div id={`containerFollowing${ids}`}>
        <ul id={`listContainerFollowing${ids}`}>
          {state.status === 'loading' && <li id={itemId} className="liber-empty">Laden…</li>}
          {state.status === 'error' && (
            <li id={itemId} className="liber-error">Kon gevolgde {kind.toLowerCase()} niet laden ({state.message})</li>
          )}
          {error && <li id={itemId} className="liber-error">{error}</li>}
          {state.status === 'done' && state.sites.length === 0 && <li id={itemId} className="liber-empty">{empty}</li>}
          {state.status === 'done' &&
            state.sites.map(site => (
              <li id={itemId} key={site.uri}>
                <a href={site.uri}>{site.name}</a>
                <button
                  type="button"
                  className="listContentFollowingSocial"
                  title={`Stop met volgen: ${site.name}`}
                  aria-label={`Stop met volgen: ${site.name}`}
                  disabled={busyUri === site.uri}
                  onClick={() => unfollow(site)}
                >
                  <CloseIcon />
                </button>
              </li>
            ))}
        </ul>
      </div>
    </div>
  );
};

export default LiberFollowed;
