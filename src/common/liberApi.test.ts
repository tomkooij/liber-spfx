import type { WebPartContext } from '@microsoft/sp-webpart-base';
import {
  displayName,
  followSite,
  getLiberLevel,
  getLiberMasterUrl,
  getStudyGuides,
  liberDepthOfUrl,
  mapLimited,
  naturalCompare,
  toUrlSegment
} from './liberApi';
import { MockLiber, mockContext, ORIGIN } from '../test/mockLiber';
import { LIBER_MINI, PATHS } from '../test/fixtures/liberMini';

describe('naturalCompare', () => {
  const sorted = (items: string[]): string[] => [...items].sort(naturalCompare);

  test('getallen op waarde, niet op teken', () => {
    expect(sorted(['C10', 'C2', 'C1'])).toEqual(['C1', 'C2', 'C10']);
    expect(sorted(['Les 10 Lenzen', 'Les 9 Breking'])).toEqual(['Les 9 Breking', 'Les 10 Lenzen']);
  });

  test('hoofdletters en accenten tellen niet mee', () => {
    expect(naturalCompare('licht', 'Licht')).toBe(0);
    expect(naturalCompare('één', 'een')).toBe(0);
  });

  test('lege string eerst', () => {
    expect(sorted(['b', '', 'a'])).toEqual(['', 'a', 'b']);
  });
});

describe('displayName', () => {
  test.each([
    ['Compendium Licht.pdf', 'Compendium Licht'],
    ['Breking.v2.docx', 'Breking.v2'],
    ['README', 'README'],
    ['.verborgen', '.verborgen']
  ])('%s → %s', (input, expected) => {
    expect(displayName(input)).toBe(expected);
  });
});

describe('toUrlSegment (URL van een nieuwe subsite, zoals het origineel)', () => {
  test.each([
    ['C1 Dynamica', 'C1Dynamica'],
    ['DNA, RNA en eiwitsynthese', 'DNARNAeneiwitsynthese'],
    ['!!!', ''],
    // Accenten vallen weg, net als in de oude scripts (zie TESTPLAN, beslissing B3).
    ['Économie', 'conomie']
  ])('%s → %s', (input, expected) => {
    expect(toUrlSegment(input)).toBe(expected);
  });
});

describe('mapLimited', () => {
  test('houdt de volgorde en nooit meer dan `limit` tegelijk', async () => {
    let running = 0;
    let max = 0;
    const result = await mapLimited([5, 1, 4, 2, 3, 0, 6], 3, async n => {
      running++;
      max = Math.max(max, running);
      await new Promise(resolve => setTimeout(resolve, n));
      running--;
      return n * 10;
    });
    expect(result).toEqual([50, 10, 40, 20, 30, 0, 60]);
    expect(max).toBe(3);
  });

  test('lege lijst', async () => {
    await expect(mapLimited([], 4, async () => 1)).resolves.toEqual([]);
  });
});

describe('niveaus in Liber', () => {
  const mock = new MockLiber(LIBER_MINI);

  test('getLiberLevel: root 0, vak 1, domein 2, module 3', () => {
    expect(getLiberLevel(mockContext(mock, PATHS.root))).toBe(0);
    expect(getLiberLevel(mockContext(mock, PATHS.vak))).toBe(1);
    expect(getLiberLevel(mockContext(mock, PATHS.domein))).toBe(2);
    expect(getLiberLevel(mockContext(mock, PATHS.licht))).toBe(3);
  });

  test('liberDepthOfUrl', () => {
    const ctx = mockContext(mock, PATHS.root);
    expect(liberDepthOfUrl(ctx, `${ORIGIN}/sites/liber/Natuurkunde`)).toBe(1);
    expect(liberDepthOfUrl(ctx, `${ORIGIN}/sites/liber/Natuurkunde/`)).toBe(1);
    expect(liberDepthOfUrl(ctx, `${ORIGIN}/sites/liber/Natuurkunde/Onderbouw/Licht`)).toBe(3);
    expect(liberDepthOfUrl(ctx, `${ORIGIN}/SITES/LIBER/Natuurkunde`)).toBe(1);
    expect(liberDepthOfUrl(ctx, `${ORIGIN}/sites/liber/Biologie%20OB`)).toBe(1);
    expect(liberDepthOfUrl(ctx, `${ORIGIN}/sites/liber`)).toBe(-1);
    expect(liberDepthOfUrl(ctx, `${ORIGIN}/sites/liberatie/Natuurkunde`)).toBe(-1);
    expect(liberDepthOfUrl(ctx, `${ORIGIN}/sites/andere/Natuurkunde`)).toBe(-1);
    expect(liberDepthOfUrl(ctx, 'https://example.org/sites/liber/Natuurkunde')).toBe(-1);
  });
});

/** Context met één vast antwoord op elk verzoek, voor randgevallen die de mock-Liber niet maakt. */
function fixedContext(webPath: string, status: number, body: unknown): WebPartContext {
  const respond = async (): Promise<unknown> => ({ ok: status >= 200 && status < 300, status, json: async () => body });
  return {
    spHttpClient: { get: respond, post: respond },
    pageContext: {
      web: { absoluteUrl: ORIGIN + webPath, serverRelativeUrl: webPath },
      site: { absoluteUrl: `${ORIGIN}/sites/liber`, serverRelativeUrl: '/sites/liber' }
    }
  } as unknown as WebPartContext;
}

describe('foutmeldingen en randgevallen', () => {
  test('fout bij odata=verbose geeft de tekst van SharePoint, niet [object Object]', async () => {
    const ctx = fixedContext('/sites/liber', 500, { error: { code: '-1', message: { lang: 'nl-NL', value: 'Toegang geweigerd' } } });
    await expect(followSite(ctx, `${ORIGIN}/sites/liber/Natuurkunde`)).rejects.toThrow('HTTP 500: Toegang geweigerd');
  });

  test('studiewijzers: mappen blijven, ook als de hoofdletters van de URL afwijken', async () => {
    const ctx = fixedContext('/sites/liber/natuurkunde', 200, {
      value: [{ FileRef: '/sites/liber/Natuurkunde/Vakinhoud/Leerjaar 1/Studiewijzer.docx', FileLeafRef: 'Studiewijzer.docx', FSObjType: 0 }]
    });
    const files = await getStudyGuides(ctx);
    expect(files.map(f => f.path)).toEqual(['Leerjaar 1/Studiewijzer.docx']);
  });

  test('masterpagina volgt de sitecollectie', () => {
    expect(getLiberMasterUrl(fixedContext('/sites/liber/Natuurkunde', 200, {}))).toBe('/sites/liber/_catalogs/masterpage/SPEYK.master');
  });
});
