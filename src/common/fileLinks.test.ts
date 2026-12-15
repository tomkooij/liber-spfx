import { getFileLinks } from './fileLinks';
import type { ILiberFile } from './liberApi';

const ORIGIN = 'https://coornhert.sharepoint.com';
const file = (fileRef: string, source: ILiberFile['source'] = 'Documenten'): ILiberFile => {
  const leaf = fileRef.substring(fileRef.lastIndexOf('/') + 1);
  return { fileRef, fileLeafRef: leaf, fileType: leaf.substring(leaf.lastIndexOf('.') + 1).toLowerCase(), source };
};
const BASE = '/sites/liber/Natuurkunde/Onderbouw/Licht/Documenten/Compendium';

describe('getFileLinks', () => {
  test.each([
    ['docx', 'ms-word', 'word'],
    ['doc', 'ms-word', 'word'],
    ['xlsx', 'ms-excel', 'excel'],
    ['pptx', 'ms-powerpoint', 'powerpoint'],
    ['docm', 'ms-word', 'word'],
    ['xlsm', 'ms-excel', 'excel'],
    ['pptm', 'ms-powerpoint', 'powerpoint']
  ])('%s: browser met ?web=1 en desktop-app via %s', (ext, scheme, kind) => {
    const links = getFileLinks(file(`${BASE}/Les 9.${ext}`), ORIGIN);
    const absolute = `${ORIGIN}${BASE}/Les%209.${ext}`;
    expect(links.browserUrl).toBe(`${absolute}?web=1`);
    expect(links.appUrl).toBe(`${scheme}:ofe|u|${absolute}`);
    expect(links.appKind).toBe(kind);
    expect(links.appNewTab).toBe(false);
  });

  test('pdf: beide links naar het bestand, app-link in nieuw tabblad', () => {
    const links = getFileLinks(file(`${BASE}/Compendium Licht.pdf`), ORIGIN);
    expect(links.browserUrl).toBe(`${ORIGIN}${BASE}/Compendium%20Licht.pdf`);
    expect(links.appUrl).toBe(links.browserUrl);
    expect(links.appKind).toBe('pdf');
    expect(links.appNewTab).toBe(true);
  });

  test('lespagina (.aspx) en overige bestanden: alleen de gewone link', () => {
    for (const ref of ['/sites/liber/X/Paginas/Compendium/Les 1.aspx', `${BASE}/Lichtstralen.png`]) {
      const links = getFileLinks(file(ref, 'Paginas'), ORIGIN);
      expect(links.appUrl).toBeUndefined();
      expect(links.appKind).toBeUndefined();
    }
  });

  test('# en % in een bestandsnaam worden gecodeerd (anders breekt de link af)', () => {
    const links = getFileLinks(file(`${BASE}/Extra #1 100% spiegels.pdf`), ORIGIN);
    expect(links.browserUrl).toBe(`${ORIGIN}${BASE}/Extra%20%231%20100%25%20spiegels.pdf`);
    expect(new URL(links.browserUrl).pathname.endsWith('/Extra%20%231%20100%25%20spiegels.pdf')).toBe(true);
  });

  test('accenten en apostrof blijven een geldige URL', () => {
    const links = getFileLinks(file(`${BASE}/Één l'oeil.docx`), ORIGIN);
    expect(() => new URL(links.browserUrl)).not.toThrow();
    expect(decodeURIComponent(new URL(links.browserUrl).pathname)).toBe(`${BASE}/Één l'oeil.docx`);
  });
});
