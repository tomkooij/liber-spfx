import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import styles from '../../common/Liber.module.scss';
import { CACHE_NAMES, getModuleLinks, withCache, type ILiberLink } from '../../common/liberApi';
import { ExternalLinkIcon } from '../../common/Icons';
import { LiberHeader } from '../../common/LiberHeader';

type State =
  | { status: 'loading' }
  | { status: 'error'; message: string }
  | { status: 'done'; links: ILiberLink[] };

/** Vervangt HandigeLinks.js: tegels uit de lijst "Handige links", weergave "Alle koppelingen". */
const LiberLinks: React.FC<{ context: WebPartContext }> = ({ context }) => {
  const [state, setState] = React.useState<State>({ status: 'loading' });

  React.useEffect(() => {
    let cancelled = false;
    withCache(context, CACHE_NAMES.links(context), () => getModuleLinks(context), links => {
      if (!cancelled) setState({ status: 'done', links });
    }).catch((err: Error) => !cancelled && setState({ status: 'error', message: err.message }));
    return () => {
      cancelled = true;
    };
  }, [context]);

  return (
    <div className={styles.liber}>
      <LiberHeader id="Results-Links-Header" title="Links" />
      <div id="Apps">
        {state.status === 'loading' && <div className="liber-empty">Laden…</div>}
        {state.status === 'error' && <div className="liber-error">Kon links niet laden ({state.message})</div>}
        {state.status === 'done' && (
          <div id="HorizontalTiles">
            {state.links.map((link, i) => (
              <div className="tile" key={`${link.url}-${i}`}>
                <a href={link.url} target="_blank" rel="noopener noreferrer" title={link.url}>
                  <div className="tile-content">
                    <div className="detailBox">
                      <ExternalLinkIcon /> {link.description}
                    </div>
                  </div>
                </a>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};

export default LiberLinks;
