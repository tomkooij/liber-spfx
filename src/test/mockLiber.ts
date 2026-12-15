import type { WebPartContext } from '@microsoft/sp-webpart-base';
import { SPPermission } from '@microsoft/sp-page-context';

/**
 * Mock-Liber: een nep-SPHttpClient die de REST-aanroepen van de webonderdelen beantwoordt
 * uit een boom in het formaat van liber-data.json. Schrijfacties komen in `requests`
 * en passen de boom aan, maar er gaat niets naar SharePoint.
 */

export interface IMockLink {
  /** Beschrijving (in liber-data.json soms null) */
  t?: string;
  u: string;
  /** Opmerking */
  c?: string;
}

export interface IMockWeb {
  /** Titel */
  t: string;
  /** Pad zoals in liber-data.json: "~" = /sites/liber */
  u: string;
  libs?: Array<{ t: string; files: string[] }>;
  links?: IMockLink[];
  kids?: IMockWeb[];
  /** Deze site heeft geen lijst "Handige links" (404). */
  noLinksList?: boolean;
  /** CAML van de weergave "Alle koppelingen"; undefined = weergave bestaat niet. */
  linksViewQuery?: string;
}

export interface IMockRequest {
  method: 'GET' | 'POST';
  url: string;
  /** X-HTTP-Method (MERGE/DELETE) of undefined */
  httpMethod?: string;
  headers: Record<string, string>;
  body?: unknown;
}

export interface IMockResponse {
  ok: boolean;
  status: number;
  json(): Promise<unknown>;
}

interface IFault {
  match: RegExp;
  status: number;
  times: number;
}

export const ORIGIN = 'https://coornhert.sharepoint.com';
export const SITE = '/sites/liber';

/** "~/Natuurkunde" → "/sites/liber/Natuurkunde" */
export const toServerRelative = (path: string): string => SITE + path.replace(/^~/, '');

function jsonResponse(status: number, body?: unknown): IMockResponse {
  return {
    ok: status >= 200 && status < 300,
    status,
    json: async () => {
      if (body === undefined) throw new SyntaxError('Unexpected end of JSON input');
      return body;
    }
  };
}

const spError = (status: number, message: string): IMockResponse =>
  jsonResponse(status, { 'odata.error': { code: String(status), message: { lang: 'nl-NL', value: message } } });

export class MockLiber {
  public readonly root: IMockWeb;
  public readonly requests: IMockRequest[] = [];
  /** Gevolgde sites, zoals social.following ze teruggeeft */
  public followed: Array<{ Name: string; Uri: string }> = [];
  /** Antwoord van /follow: 0 ok, 1 volgde al, 2 limiet, 3 interne fout */
  public followResult: number | undefined = undefined;
  /** Kunstmatige vertraging per verzoek in ms (voor gelijktijdigheidstests) */
  public delayMs = 0;
  public inFlight = 0;
  public maxInFlight = 0;
  private _faults: IFault[] = [];

  public constructor(vakken: IMockWeb[]) {
    this.root = { t: 'Liber', u: '~', kids: JSON.parse(JSON.stringify(vakken)) };
  }

  /** Laat de volgende `times` verzoeken waarvan de URL op `match` past mislukken met `status`. */
  public fail(match: RegExp, status: number, times: number = Infinity): void {
    this._faults.push({ match, status, times });
  }

  public find(path: string): IMockWeb | undefined {
    const walk = (web: IMockWeb): IMockWeb | undefined => {
      if (web.u.toLowerCase() === path.toLowerCase()) return web;
      for (const kid of web.kids ?? []) {
        const hit = walk(kid);
        if (hit) return hit;
      }
      return undefined;
    };
    return walk(this.root);
  }

  /** Verzoeken die iets zouden wijzigen in SharePoint */
  public get writes(): IMockRequest[] {
    return this.requests.filter(r => r.method === 'POST' && !/\/GetItems\?/i.test(r.url));
  }

  // ---- SPHttpClient-interface ----

  public get(url: string, _config: unknown, options?: { headers?: Record<string, string> }): Promise<IMockResponse> {
    return this._handle({ method: 'GET', url, headers: options?.headers ?? {} });
  }

  public post(
    url: string,
    _config: unknown,
    options?: { headers?: Record<string, string>; body?: string }
  ): Promise<IMockResponse> {
    const headers = options?.headers ?? {};
    return this._handle({
      method: 'POST',
      url,
      headers,
      httpMethod: headers['X-HTTP-Method'],
      body: options?.body ? JSON.parse(options.body) : undefined
    });
  }

  // ---- routering ----

  private async _handle(request: IMockRequest): Promise<IMockResponse> {
    this.requests.push(request);
    this.inFlight++;
    this.maxInFlight = Math.max(this.maxInFlight, this.inFlight);
    try {
      await (this.delayMs > 0 ? new Promise(resolve => setTimeout(resolve, this.delayMs)) : Promise.resolve());
      const fault = this._faults.find(f => f.times > 0 && f.match.test(request.url));
      if (fault) {
        fault.times--;
        return spError(fault.status, `Mockfout ${fault.status}`);
      }
      return this._route(request);
    } finally {
      this.inFlight--;
    }
  }

  private _route(request: IMockRequest): IMockResponse {
    const url = new URL(request.url);
    if (url.origin !== ORIGIN) return spError(400, `Onverwachte host ${url.origin}`);
    const pathname = decodeURIComponent(url.pathname);
    const apiAt = pathname.indexOf('/_api/');
    if (apiAt < 0) return spError(400, 'Geen REST-aanroep');
    const webRel = pathname.substring(0, apiAt);
    const api = pathname.substring(apiAt + '/_api/'.length);
    if (!webRel.toLowerCase().startsWith(SITE)) return spError(404, 'Site bestaat niet');
    const web = this.find('~' + webRel.substring(SITE.length));
    if (!web) return spError(404, 'Website niet gevonden');

    if (request.method === 'GET' && api === 'web/webs') {
      return jsonResponse(200, {
        value: (web.kids ?? []).map(k => ({ Title: k.t, ServerRelativeUrl: toServerRelative(k.u) }))
      });
    }

    const list = /^web\/lists\/getbytitle\('((?:[^']|'')+)'\)\/(.*)$/i.exec(api);
    if (list) {
      return this._list(request, web, list[1].replace(/''/g, "'"), list[2]);
    }

    if (api === 'social.following/my/followed(types=4)' && request.method === 'GET') {
      return jsonResponse(200, { d: { Followed: { results: this.followed } } });
    }
    if (api === 'social.following/follow' && request.method === 'POST') {
      const uri = this._actorUri(request);
      const already = this.followed.some(f => f.Uri.toLowerCase() === uri.toLowerCase());
      const result = this.followResult ?? (already ? 1 : 0);
      if (result === 0) {
        const target = this.find('~' + new URL(uri).pathname.substring(SITE.length));
        this.followed.push({ Name: target?.t ?? uri, Uri: uri });
      }
      return jsonResponse(200, { d: { Follow: result } });
    }
    if (api === 'social.following/stopfollowing' && request.method === 'POST') {
      const uri = this._actorUri(request).toLowerCase();
      this.followed = this.followed.filter(f => f.Uri.toLowerCase() !== uri);
      return jsonResponse(200, { d: { StopFollowing: null } });
    }

    if (api === 'web/webinfos/add' && request.method === 'POST') {
      const p = (request.body as { parameters: { Title: string; Url: string } }).parameters;
      const u = `${web.u}/${p.Url}`;
      if (this.find(u)) {
        return jsonResponse(500, { error: { message: { value: `Er bestaat al een website met de URL ${toServerRelative(u)}.` } } });
      }
      (web.kids = web.kids ?? []).push({ t: p.Title, u, libs: [], links: [], kids: [] });
      return jsonResponse(200, { d: { Title: p.Title, ServerRelativeUrl: toServerRelative(u) } });
    }

    if (api === 'web' && request.method === 'POST' && request.httpMethod === 'MERGE') {
      const body = request.body as { Title?: string };
      if (body.Title) web.t = body.Title;
      return jsonResponse(204);
    }
    if (api === 'web' && request.method === 'POST' && request.httpMethod === 'DELETE') {
      if ((web.kids ?? []).length > 0) return spError(500, 'Een website met subsites kan niet worden verwijderd.');
      const parent = this.find(web.u.substring(0, web.u.lastIndexOf('/')) || '~');
      if (parent?.kids) parent.kids = parent.kids.filter(k => k !== web);
      return jsonResponse(204);
    }

    return spError(400, `Mock kent deze aanroep niet: ${request.method} ${api}`);
  }

  private _list(request: IMockRequest, web: IMockWeb, title: string, rest: string): IMockResponse {
    if (title === 'Handige links') {
      if (web.noLinksList) return spError(404, `Lijst '${title}' bestaat niet`);
      if (/^views\/getbytitle\('Alle koppelingen'\)/i.test(rest)) {
        return web.linksViewQuery === undefined
          ? spError(404, 'Weergave bestaat niet')
          : jsonResponse(200, { ViewQuery: web.linksViewQuery });
      }
      if (/^GetItems/i.test(rest)) {
        // De mock begrijpt één filter: <IsNull> op Comments. Zo is te testen dat de ViewQuery van de weergave meegaat.
        const viewXml: string = (request.body as { query: { ViewXml: string } }).query.ViewXml;
        const onlyWithoutComments = /<IsNull>\s*<FieldRef Name="Comments"\s*\/>/.test(viewXml);
        const links = (web.links ?? []).filter(l => !(onlyWithoutComments && l.c));
        return jsonResponse(200, {
          value: links.map(l => ({ URL: { Url: l.u, Description: l.t ?? '' }, Comments: l.c ?? '' }))
        });
      }
    }

    const lib = (web.libs ?? []).find(l => l.t.toLowerCase() === title.toLowerCase());
    if (!lib) return spError(404, `Lijst '${title}' bestaat niet op site met URL ${toServerRelative(web.u)}`);
    if (!/^GetItems/i.test(rest)) return spError(400, `Mock kent ${rest} niet`);

    const query = (request.body as { query: { ViewXml: string; FolderServerRelativeUrl?: string } }).query;
    const folder = query.FolderServerRelativeUrl?.replace(/\/$/, '');
    const files = lib.files.map(toServerRelative).filter(f => !folder || f.toLowerCase().startsWith(`${folder.toLowerCase()}/`));
    const folders = new Set<string>();
    for (const f of files) folders.add(f.substring(0, f.lastIndexOf('/')));

    // Zoals SharePoint met RecursiveAll geeft de mock ook de mappen terug (FSObjType 1),
    // zodat te testen is dat de webonderdelen die wegfilteren.
    const items = [
      ...Array.from(folders).map(f => ({ FileRef: f, FileLeafRef: f.substring(f.lastIndexOf('/') + 1), File_x0020_Type: null, FSObjType: 1 })),
      ...files.map(f => {
        const leaf = f.substring(f.lastIndexOf('/') + 1);
        return {
          FileRef: f,
          FileLeafRef: leaf,
          File_x0020_Type: leaf.includes('.') ? leaf.substring(leaf.lastIndexOf('.') + 1) : null,
          FSObjType: 0
        };
      })
    ];
    return jsonResponse(200, { value: items });
  }

  private _actorUri(request: IMockRequest): string {
    return (request.body as { actor: { ContentUri: string } }).actor.ContentUri;
  }
}

export type MockRole = 'leerling' | 'docent' | 'beheerder';

/**
 * Nep-WebPartContext voor een pagina in de mock-Liber.
 * leerling: alleen lezen; docent: editListItems; beheerder: ook manageSubwebs en manageWeb.
 */
export function mockContext(mock: MockLiber, path: string, role: MockRole = 'leerling'): WebPartContext {
  const web = mock.find(path);
  if (!web) throw new Error(`Pad ${path} bestaat niet in de mock`);
  const serverRelativeUrl = toServerRelative(path);
  const granted = new Set<SPPermission>();
  if (role !== 'leerling') granted.add(SPPermission.editListItems);
  if (role === 'beheerder') {
    granted.add(SPPermission.manageSubwebs);
    granted.add(SPPermission.manageWeb);
  }
  return {
    spHttpClient: mock,
    pageContext: {
      web: {
        title: web.t,
        absoluteUrl: ORIGIN + serverRelativeUrl,
        serverRelativeUrl,
        permissions: { hasPermission: (p: SPPermission) => granted.has(p) }
      },
      site: { absoluteUrl: ORIGIN + SITE, serverRelativeUrl: SITE }
    }
  } as unknown as WebPartContext;
}
