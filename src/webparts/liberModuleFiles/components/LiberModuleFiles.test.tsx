import * as React from 'react';
import { render } from '@testing-library/react';
import LiberModuleFiles from './LiberModuleFiles';
import { MockLiber, mockContext } from '../../../test/mockLiber';
import { LIBER_MINI, PATHS } from '../../../test/fixtures/liberMini';
import { itemNames, settle } from '../../../test/render';

const LICHT_COMPENDIUM = [
  'Compendium Licht',
  'Extra #1 100% spiegels',
  'Les 1 Schaduw',
  'Les 9 Breking',
  'Les 10 Lenzen',
  'Lichtstralen',
  'Meetresultaten'
];

async function show(
  path: string,
  category: 'Compendium' | 'Opdrachten' | 'Toetsen',
  includePages = true,
  mock = new MockLiber(LIBER_MINI)
  // eslint-disable-next-line @rushstack/no-new-null -- querySelector geeft null
): Promise<{ list: Element | null; mock: MockLiber; container: HTMLElement }> {
  const { container } = render(
    <LiberModuleFiles context={mockContext(mock, path)} category={category} includePages={includePages} showSource={false} />
  );
  await settle();
  return { list: container.querySelector(`#Results-${category}-List`), mock, container };
}

describe('Liber – Compendium / Opdrachten / Toetsen (modulepagina)', () => {
  test('Compendium van Licht: Documenten + Paginas, submappen mee, natuurlijk gesorteerd, zonder extensie', async () => {
    const { list } = await show(PATHS.licht, 'Compendium');
    expect(itemNames(list)).toEqual(LICHT_COMPENDIUM);
  });

  test('zonder "Paginas meenemen" vallen de lespagina\'s weg', async () => {
    const { list, mock } = await show(PATHS.licht, 'Compendium', false);
    expect(itemNames(list)).toEqual(LICHT_COMPENDIUM.filter(n => n !== 'Les 1 Schaduw'));
    expect(mock.requests.some(r => r.url.includes("getbytitle('Paginas')"))).toBe(false);
  });

  test('Opdrachten en Toetsen tonen alleen hun eigen map', async () => {
    expect(itemNames((await show(PATHS.licht, 'Opdrachten')).list)).toEqual([
      'Antwoorden Licht',
      'Practicum spiegels',
      'Werkboek Licht'
    ]);
    expect(itemNames((await show(PATHS.licht, 'Toetsen')).list)).toEqual(['Oefentoets Breking (met uitwerkingen)']);
  });

  test('vraagt recursief op per map, met een filter op bestanden', async () => {
    const { mock } = await show(PATHS.licht, 'Compendium');
    const docs = mock.requests.find(r => r.url.includes("getbytitle('Documenten')/GetItems"))!;
    const query = (docs.body as { query: { ViewXml: string; FolderServerRelativeUrl: string } }).query;
    expect(query.FolderServerRelativeUrl).toBe('/sites/liber/Natuurkunde/Onderbouw/Licht/Documenten/Compendium');
    expect(query.ViewXml).toContain('Scope="RecursiveAll"');
    expect(query.ViewXml).toContain('<FieldRef Name="FSObjType"/><Value Type="Integer">0</Value>');
  });

  test('links per bestandstype', async () => {
    const { list } = await show(PATHS.licht, 'Compendium');
    const item = (name: string): HTMLElement =>
      Array.from(list!.querySelectorAll('li')).find(li => li.textContent?.includes(name)) as HTMLElement;
    const hrefs = (name: string): string[] => Array.from(item(name).querySelectorAll('a')).map(a => a.getAttribute('href')!);

    expect(hrefs('Les 9 Breking')[0]).toMatch(/\/Les%209%20Breking\.docx\?web=1$/);
    expect(hrefs('Les 9 Breking')[1]).toMatch(/^ms-word:ofe\|u\|https:\/\/coornhert\.sharepoint\.com\//);
    expect(hrefs('Les 10 Lenzen')[1]).toMatch(/^ms-powerpoint:/);
    expect(hrefs('Meetresultaten')[1]).toMatch(/^ms-excel:/);
    expect(hrefs('Compendium Licht')).toHaveLength(2);
    expect(item('Compendium Licht').querySelectorAll('a[target="_blank"]')).toHaveLength(2);
    expect(hrefs('Les 1 Schaduw')).toHaveLength(1);
    expect(hrefs('Lichtstralen')).toHaveLength(1);
    expect(hrefs('Extra #1 100% spiegels')[0]).toContain('Extra%20%231%20100%25%20spiegels.pdf');
  });

  test('lege module: nette tekst per categorie', async () => {
    expect((await show(PATHS.leeg, 'Compendium')).list?.textContent).toBe('Geen compendium gevonden');
    expect((await show(PATHS.leeg, 'Opdrachten')).list?.textContent).toBe('Geen opdrachten gevonden');
    expect((await show(PATHS.leeg, 'Toetsen')).list?.textContent).toBe('Geen toetsen gevonden');
  });

  test('module met alleen Paginas (geen bibliotheek Documenten)', async () => {
    expect(itemNames((await show(PATHS.biologie, 'Compendium')).list)).toEqual(['Transcriptie']);
  });

  test('serverfout: foutmelding in plaats van een lege lijst', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.fail(/getbytitle\('Documenten'\)/, 500);
    const { list } = await show(PATHS.licht, 'Compendium', true, mock);
    expect(list?.textContent).toContain('Kon compendium niet laden (HTTP 500: Mockfout 500)');
  });

  test('alleen lezen: geen enkele schrijfactie', async () => {
    const { mock } = await show(PATHS.licht, 'Compendium');
    expect(mock.writes).toHaveLength(0);
  });
});
