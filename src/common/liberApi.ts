import { SPHttpClient, type SPHttpClientResponse } from '@microsoft/sp-http';
import type { WebPartContext } from '@microsoft/sp-webpart-base';

/**
 * Gedeelde REST-aanroepen voor de Liber-webonderdelen.
 * Alles werkt relatief aan de huidige subsite (this.context.pageContext.web),
 * zodat dezelfde webonderdelen in elke module van /sites/liber werken.
 */

export type LiberCategory = 'Compendium' | 'Opdrachten' | 'Toetsen';

export interface ILiberFile {
  /** Server-relatieve URL, bv. /sites/liber/Natuurkunde/.../Documenten/Compendium/Licht.docx */
  fileRef: string;
  /** Bestandsnaam inclusief extensie */
  fileLeafRef: string;
  /** Extensie in kleine letters, zonder punt ('' als onbekend) */
  fileType: string;
  /** Uit welke bibliotheek het item komt */
  source: 'Documenten' | 'Paginas';
}

export interface ILiberLink {
  url: string;
  description: string;
}

const NO_METADATA = {
  Accept: 'application/json;odata=nometadata',
  'Content-Type': 'application/json;odata=nometadata',
  'odata-version': ''
};

const VERBOSE = {
  Accept: 'application/json;odata=verbose',
  'Content-Type': 'application/json;odata=verbose',
  'odata-version': ''
};

function escapeODataString(value: string): string {
  return value.replace(/'/g, "''");
}

async function readJson<T>(response: SPHttpClientResponse): Promise<T> {
  if (!response.ok) {
    let detail = '';
    try {
      const body = await response.json();
      // nometadata: { 'odata.error': { message: { value } } }; verbose: { error: { message: { value } } }
      const message = body?.['odata.error']?.message ?? body?.error?.message;
      detail = typeof message === 'string' ? message : message?.value ?? '';
    } catch {
      /* geen JSON-body */
    }
    throw new Error(`HTTP ${response.status}${detail ? `: ${detail}` : ''}`);
  }
  return response.json() as Promise<T>;
}

/**
 * Haalt alle bestanden (geen mappen) op uit een map van een bibliotheek, inclusief submappen.
 * Equivalent van SP.CamlQuery.createAllItemsQuery() + set_folderServerRelativeUrl in de oude scripts.
 * Een niet-bestaande map of bibliotheek geeft een lege lijst.
 */
async function getFilesInFolder(
  context: WebPartContext,
  listTitle: 'Documenten' | 'Paginas',
  category: LiberCategory
): Promise<ILiberFile[]> {
  const webUrl = context.pageContext.web.absoluteUrl;
  const webRel = context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
  const folderUrl = `${webRel}/${listTitle}/${category}`;

  const viewXml =
    '<View Scope="RecursiveAll"><Query><Where>' +
    '<Eq><FieldRef Name="FSObjType"/><Value Type="Integer">0</Value></Eq>' +
    '</Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>';

  const endpoint =
    `${webUrl}/_api/web/lists/getbytitle('${escapeODataString(listTitle)}')/GetItems` +
    `?$select=FileRef,FileLeafRef,File_x0020_Type,FSObjType`;

  const response = await context.spHttpClient.post(endpoint, SPHttpClient.configurations.v1, {
    headers: NO_METADATA,
    body: JSON.stringify({
      query: { ViewXml: viewXml, FolderServerRelativeUrl: folderUrl }
    })
  });

  // 404: bibliotheek bestaat niet in deze module. Lege lijst, net als het oude script.
  if (response.status === 404) {
    return [];
  }

  const data = await readJson<{ value: Array<Record<string, unknown>> }>(response);
  return data.value
    .filter(item => String(item.FSObjType) === '0')
    .map(item => {
      const leaf = String(item.FileLeafRef ?? '');
      const typeFromField = String(item.File_x0020_Type ?? '');
      const typeFromName = leaf.includes('.') ? leaf.substring(leaf.lastIndexOf('.') + 1) : '';
      return {
        fileRef: String(item.FileRef ?? ''),
        fileLeafRef: leaf,
        fileType: (typeFromField || typeFromName).toLowerCase(),
        source: listTitle
      };
    });
}

/**
 * Documenten/{categorie} en (optioneel) Paginas/{categorie}, samengevoegd en
 * natuurlijk gesorteerd op bestandsnaam.
 */
export async function getModuleFiles(
  context: WebPartContext,
  category: LiberCategory,
  includePages: boolean
): Promise<ILiberFile[]> {
  const requests: Array<Promise<ILiberFile[]>> = [getFilesInFolder(context, 'Documenten', category)];
  if (includePages) {
    requests.push(getFilesInFolder(context, 'Paginas', category));
  }
  const results = await Promise.all(requests);
  const all = ([] as ILiberFile[]).concat(...results);
  return all.sort((a, b) => naturalCompare(displayName(a.fileLeafRef), displayName(b.fileLeafRef)));
}

/**
 * Handige links in de volgorde/het filter van de weergave "Alle koppelingen".
 * Valt terug op alle items als die weergave niet bestaat.
 */
export async function getModuleLinks(
  context: WebPartContext,
  listTitle: string = 'Handige links',
  viewTitle: string = 'Alle koppelingen'
): Promise<ILiberLink[]> {
  const webUrl = context.pageContext.web.absoluteUrl;
  const listEndpoint = `${webUrl}/_api/web/lists/getbytitle('${escapeODataString(listTitle)}')`;

  let viewQuery = '';
  const viewResponse = await context.spHttpClient.get(
    `${listEndpoint}/views/getbytitle('${escapeODataString(viewTitle)}')?$select=ViewQuery`,
    SPHttpClient.configurations.v1,
    { headers: NO_METADATA }
  );
  if (viewResponse.status === 404) {
    // Lijst of weergave ontbreekt. Bestaat de lijst wel, dan volgt hieronder gewoon alles.
  } else {
    const view = await readJson<{ ViewQuery: string }>(viewResponse);
    viewQuery = view.ViewQuery ?? '';
  }

  const itemsResponse = await context.spHttpClient.post(
    `${listEndpoint}/GetItems?$select=URL,Comments`,
    SPHttpClient.configurations.v1,
    {
      headers: NO_METADATA,
      body: JSON.stringify({
        query: { ViewXml: `<View><Query>${viewQuery}</Query><RowLimit>500</RowLimit></View>` }
      })
    }
  );
  if (itemsResponse.status === 404) {
    return [];
  }
  const data = await readJson<{ value: Array<{ URL?: { Url?: string; Description?: string } }> }>(itemsResponse);
  return data.value
    .filter(item => item.URL?.Url)
    .map(item => ({
      url: item.URL!.Url!,
      description: item.URL!.Description || item.URL!.Url!
    }));
}

/** Hernoemt de huidige subsite (EditorTools "Module hernoemen"). */
export async function renameCurrentWeb(context: WebPartContext, newTitle: string): Promise<void> {
  const response = await context.spHttpClient.post(
    `${context.pageContext.web.absoluteUrl}/_api/web`,
    SPHttpClient.configurations.v1,
    {
      headers: { ...NO_METADATA, 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
      body: JSON.stringify({ Title: newTitle })
    }
  );
  if (!response.ok) {
    await readJson(response);
  }
}

/** Verwijdert de huidige subsite (EditorTools "Module verwijderen"). */
export async function deleteCurrentWeb(context: WebPartContext): Promise<void> {
  const response = await context.spHttpClient.post(
    `${context.pageContext.web.absoluteUrl}/_api/web`,
    SPHttpClient.configurations.v1,
    {
      headers: { ...NO_METADATA, 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' }
    }
  );
  if (!response.ok) {
    await readJson(response);
  }
}

// ---------- subsites (vak- en domeinpagina) ----------

export interface ILiberWeb {
  title: string;
  serverRelativeUrl: string;
}

export interface IStudyGuideFile {
  /** Pad binnen Vakinhoud, bv. "Leerjaar 1/Studiewijzer periode 2.docx" */
  path: string;
  fileRef: string;
  fileType: string;
}

/** Niveau van een subsite binnen de sitecollectie: 0 = root, 1 = vak, 2 = domein, 3 = module. */
export function getLiberLevel(context: WebPartContext): number {
  const site = context.pageContext.site.serverRelativeUrl.replace(/\/$/, '');
  const web = context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
  const rest = web.substring(site.length).split('/').filter(Boolean);
  return rest.length;
}

/**
 * Directe subsites van een web (zoals get_web().get_webs() in SiteStructure.js), natuurlijk gesorteerd op titel.
 * @param webAbsoluteUrl absolute URL van de web waarvan je de subsites wilt
 */
export async function getSubwebs(context: WebPartContext, webAbsoluteUrl: string): Promise<ILiberWeb[]> {
  const response = await context.spHttpClient.get(
    `${webAbsoluteUrl.replace(/\/$/, '')}/_api/web/webs?$select=Title,ServerRelativeUrl&$top=5000`,
    SPHttpClient.configurations.v1,
    { headers: NO_METADATA }
  );
  const data = await readJson<{ value: Array<{ Title: string; ServerRelativeUrl: string }> }>(response);
  return data.value
    .map(w => ({ title: w.Title, serverRelativeUrl: w.ServerRelativeUrl }))
    .sort((a, b) => naturalCompare(a.title, b.title));
}

/** Alle bestanden in de bibliotheek Vakinhoud (studiewijzers), zonder de oude limiet van 100. */
export async function getStudyGuides(context: WebPartContext): Promise<IStudyGuideFile[]> {
  const webUrl = context.pageContext.web.absoluteUrl;
  const webRel = context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
  // Hoofdletterongevoelig vergelijken: Liber-URL's hebben niet overal dezelfde hoofdletters.
  const prefix = `${webRel}/Vakinhoud/`.toLowerCase();
  const viewXml =
    '<View Scope="RecursiveAll"><Query><Where>' +
    '<Eq><FieldRef Name="FSObjType"/><Value Type="Integer">0</Value></Eq>' +
    '</Where></Query><RowLimit Paged="TRUE">5000</RowLimit></View>';

  const response = await context.spHttpClient.post(
    `${webUrl}/_api/web/lists/getbytitle('Vakinhoud')/GetItems?$select=FileRef,FileLeafRef,File_x0020_Type,FSObjType`,
    SPHttpClient.configurations.v1,
    { headers: NO_METADATA, body: JSON.stringify({ query: { ViewXml: viewXml } }) }
  );
  if (response.status === 404) {
    return []; // dit vak heeft geen Vakinhoud
  }
  const data = await readJson<{ value: Array<Record<string, unknown>> }>(response);
  return data.value
    .filter(item => String(item.FSObjType) === '0')
    .map(item => {
      const fileRef = String(item.FileRef ?? '');
      const leaf = String(item.FileLeafRef ?? '');
      const typeFromName = leaf.includes('.') ? leaf.substring(leaf.lastIndexOf('.') + 1) : '';
      return {
        fileRef,
        path: fileRef.toLowerCase().startsWith(prefix) ? fileRef.substring(prefix.length) : leaf,
        fileType: String(item.File_x0020_Type || typeFromName).toLowerCase()
      };
    });
}

export const WEB_TEMPLATES = {
  Vak: '{D2C23379-BE82-4438-8AE4-C0D19951992A}#Vaksite template',
  Domein: '{B1B86738-007B-4F1C-8ECE-D8FE9A394A25}#Domein template',
  Module: '{1DCEB0EE-6C7B-456C-867F-0DB968EB45A1}#Module template incl links'
} as const;

/**
 * De bestaande masterpagina van Liber (SPEYK.master in de sitecollectie);
 * nodig om nieuwe subsites dezelfde opmaak te geven.
 */
export function getLiberMasterUrl(context: WebPartContext): string {
  return `${context.pageContext.site.serverRelativeUrl.replace(/\/$/, '')}/_catalogs/masterpage/SPEYK.master`;
}

/**
 * Maakt een subsite onder de huidige web, zoals CreateWebsite() in SiteStructure.js:
 * taal 1043, rechten van de bovenliggende site, Liber-sjabloon, daarna de Liber-masterpagina instellen.
 * @returns server-relatieve URL van de nieuwe subsite
 */
export async function createSubweb(
  context: WebPartContext,
  title: string,
  template: (typeof WEB_TEMPLATES)[keyof typeof WEB_TEMPLATES]
): Promise<string> {
  const urlSegment = toUrlSegment(title);
  if (!urlSegment) {
    throw new Error('De titel moet letters of cijfers bevatten.');
  }
  const webUrl = context.pageContext.web.absoluteUrl;

  const createResponse = await context.spHttpClient.post(`${webUrl}/_api/web/webinfos/add`, SPHttpClient.configurations.v1, {
    headers: VERBOSE,
    body: JSON.stringify({
      parameters: {
        __metadata: { type: 'SP.WebInfoCreationInformation' },
        Title: title,
        Url: urlSegment,
        Description: '',
        Language: 1043,
        WebTemplate: template,
        UseUniquePermissions: false
      }
    })
  });
  if (!createResponse.ok) {
    await readJson(createResponse); // gooit een fout met de melding van SharePoint
  }

  const newWebAbsolute = `${webUrl.replace(/\/$/, '')}/${urlSegment}`;
  const master = getLiberMasterUrl(context);
  const masterResponse = await context.spHttpClient.post(`${newWebAbsolute}/_api/web`, SPHttpClient.configurations.v1, {
    headers: { ...NO_METADATA, 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' },
    body: JSON.stringify({ MasterUrl: master, CustomMasterUrl: master })
  });
  if (!masterResponse.ok) {
    throw new Error(`Subsite aangemaakt, maar de masterpagina instellen mislukte (HTTP ${masterResponse.status}).`);
  }
  return `${context.pageContext.web.serverRelativeUrl.replace(/\/$/, '')}/${urlSegment}`;
}

// ---------- volgen (rootpagina) ----------

export interface ILiberFollowedSite {
  name: string;
  /** Absolute URL zoals SharePoint die bij het volgen opslaat */
  uri: string;
}

function socialEndpoint(context: WebPartContext): string {
  return `${context.pageContext.web.absoluteUrl.replace(/\/$/, '')}/_api/social.following`;
}

/** Aantal URL-segmenten onder de sitecollectie: 1 = vak, 2 = domein, 3 = module; -1 = buiten Liber. */
export function liberDepthOfUrl(context: WebPartContext, absoluteUrl: string): number {
  const siteAbs = context.pageContext.site.absoluteUrl.replace(/\/$/, '').toLowerCase();
  let url = absoluteUrl.replace(/\/$/, '');
  try {
    url = decodeURI(url);
  } catch {
    /* laat de URL zoals hij is */
  }
  if (!url.toLowerCase().startsWith(`${siteAbs}/`)) return -1;
  return url.substring(siteAbs.length + 1).split('/').filter(Boolean).length;
}

/** Sites die de gebruiker volgt (social.following/my/followed(types=4)), alleen binnen Liber. */
export async function getFollowedSites(context: WebPartContext): Promise<ILiberFollowedSite[]> {
  const response = await context.spHttpClient.get(`${socialEndpoint(context)}/my/followed(types=4)`, SPHttpClient.configurations.v1, {
    headers: VERBOSE
  });
  type Actor = { Name?: string; Uri?: string; ContentUri?: string };
  const data = await readJson<{ d?: { Followed?: { results?: Actor[] } | Actor[] } }>(response);
  const followed = data.d?.Followed;
  const actors: Actor[] = Array.isArray(followed) ? followed : followed?.results ?? [];
  return actors
    .map(a => ({ name: a.Name ?? '', uri: a.Uri || a.ContentUri || '' }))
    .filter(a => a.uri && liberDepthOfUrl(context, a.uri) > 0)
    .sort((a, b) => naturalCompare(a.name, b.name));
}

function siteActor(contentUri: string): string {
  return JSON.stringify({
    actor: { __metadata: { type: 'SP.Social.SocialActorInfo' }, ActorType: 2, ContentUri: contentUri, Id: null }
  });
}

/** Een site volgen (SocialFollowingManager.follow). */
export async function followSite(context: WebPartContext, contentUri: string): Promise<void> {
  const response = await context.spHttpClient.post(`${socialEndpoint(context)}/follow`, SPHttpClient.configurations.v1, {
    headers: VERBOSE,
    body: siteActor(contentUri)
  });
  const data = await readJson<{ d?: { Follow?: number } }>(response);
  // SocialFollowResultType: 0 = ok, 1 = volgde al, 2 = limiet bereikt, 3 = interne fout
  const result = data.d?.Follow;
  if (result === 2) throw new Error('je volgt al het maximale aantal sites');
  if (result === 3) throw new Error('SharePoint meldt een interne fout');
}

/** Stoppen met volgen (social.following/stopfollowing). */
export async function stopFollowingSite(context: WebPartContext, contentUri: string): Promise<void> {
  const response = await context.spHttpClient.post(`${socialEndpoint(context)}/stopfollowing`, SPHttpClient.configurations.v1, {
    headers: VERBOSE,
    body: siteActor(contentUri)
  });
  if (!response.ok) {
    await readJson(response);
  }
}

/** Andere Liber-webonderdelen op dezelfde pagina laten weten dat de gevolgde sites zijn veranderd. */
export const FOLLOWED_CHANGED_EVENT = 'liber-followed-changed';

export function notifyFollowedChanged(): void {
  window.dispatchEvent(new CustomEvent(FOLLOWED_CHANGED_EVENT));
}

// ---------- hulpfuncties ----------

/** URL-deel van een nieuwe subsite, zoals de oude scripts: alleen A–Z en 0–9 blijven over. */
export function toUrlSegment(title: string): string {
  return title.replace(/[^A-Z0-9]/gi, '');
}

/** Voert taken uit met maximaal `limit` tegelijk, om throttling (HTTP 429) te voorkomen. */
export async function mapLimited<T, R>(items: T[], limit: number, fn: (item: T) => Promise<R>): Promise<R[]> {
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

const collator = new Intl.Collator('nl', { numeric: true, sensitivity: 'base' });

/** Natuurlijke sortering: "C2" na "C1", "10" na "9". */
export function naturalCompare(a: string, b: string): number {
  return collator.compare(a, b);
}

/** Bestandsnaam zonder extensie, zoals de oude scripts die toonden. */
export function displayName(fileLeafRef: string): string {
  const dot = fileLeafRef.lastIndexOf('.');
  return dot > 0 ? fileLeafRef.substring(0, dot) : fileLeafRef;
}
