import * as React from 'react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { getSubwebs, type ILiberWeb } from '../../../common/liberApi';
import { ChevronIcon } from '../../../common/Icons';

interface IDomainNode {
  web: ILiberWeb;
  modules: ILiberWeb[] | undefined;
  error?: string;
}

/** Voert taken uit met maximaal `limit` tegelijk, om throttling (HTTP 429) te voorkomen. */
async function mapLimited<T, R>(items: T[], limit: number, fn: (item: T) => Promise<R>): Promise<R[]> {
  const results: R[] = new Array(items.length);
  let next = 0;
  const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (next < items.length) {
      const i = next++;
      results[i] = await fn(items[i]);
    }
  });
  await Promise.all(workers);
  return results;
}

/**
 * "Sitemap" op de vakpagina: domeinen met hun modules.
 * Anders dan het origineel (recursief bij het laden) wordt de boom pas opgehaald als je hem openklapt,
 * en alleen twee niveaus diep (domein → module).
 */
const SiteMap: React.FC<{ context: WebPartContext; domains: ILiberWeb[] }> = ({ context, domains }) => {
  const [open, setOpen] = React.useState(false);
  const [nodes, setNodes] = React.useState<IDomainNode[] | undefined>(undefined);
  const loadedFor = React.useRef<ILiberWeb[] | undefined>(undefined);
  const mounted = React.useRef(true);
  React.useEffect(() => () => {
    mounted.current = false;
  }, []);

  React.useEffect(() => {
    // Eén keer laden per lijst met domeinen, bij het eerste openklappen.
    if (!open || loadedFor.current === domains) return;
    loadedFor.current = domains;
    const origin = new URL(context.pageContext.web.absoluteUrl).origin;
    setNodes(domains.map(web => ({ web, modules: undefined })));
    mapLimited(domains, 4, async web => {
      try {
        return { web, modules: await getSubwebs(context, origin + web.serverRelativeUrl) };
      } catch (err) {
        return { web, modules: [], error: (err as Error).message };
      }
    })
      .then(result => {
        if (mounted.current && loadedFor.current === domains) setNodes(result);
      })
      .catch(() => undefined);
  }, [open, domains, context]);

  return (
    <div id="siteMap">
      <div id="siteMap-Header" className="ms-webpart-chrome-title">
        <button type="button" className="liber-header-button" onClick={() => setOpen(!open)} aria-expanded={open}>
          <span className="js-webpart-titleCell">
            <h2 className="ms-webpart-titleText">Sitemap</h2>
          </span>
          <ChevronIcon open={open} />
        </button>
      </div>
      {open && (
        <div id="siteMapDiv">
          <ul id="siteMapHierarchy">
            {(nodes ?? []).map(node => (
              <li id="weblistContent-link" key={node.web.serverRelativeUrl}>
                <a target="_blank" rel="noopener noreferrer" href={node.web.serverRelativeUrl}>
                  {node.web.title}
                </a>
                <ul className="liber-sitemap-sub">
                  {node.modules === undefined && <li className="liber-empty">Laden…</li>}
                  {node.error && <li className="liber-error">{node.error}</li>}
                  {node.modules?.map(m => (
                    <li id="weblistContent-link" key={m.serverRelativeUrl}>
                      <a target="_blank" rel="noopener noreferrer" href={m.serverRelativeUrl}>
                        {m.title}
                      </a>
                    </li>
                  ))}
                </ul>
              </li>
            ))}
          </ul>
        </div>
      )}
    </div>
  );
};

export default SiteMap;
