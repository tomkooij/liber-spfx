import * as React from 'react';
import { fireEvent, render, screen } from '@testing-library/react';
import LiberSubsites from './LiberSubsites';
import { MockLiber, mockContext, type MockRole } from '../../../test/mockLiber';
import { LIBER_MINI, PATHS } from '../../../test/fixtures/liberMini';
import { linkTexts, settle, stubDialogs } from '../../../test/render';

const NATUURKUNDE_DOMEINEN = [
  'A Vaardigheden',
  'B1 Trillingen en Golven',
  'B2 Medische beeldvorming',
  'C1 Dynamica',
  'C2 Energie en arbeid',
  'C3 Gravitatie',
  'C10 Extra',
  'D1 Elektriciteit',
  'D2 Elektromagnetisme',
  'E2 Astrofysica',
  'F2 Relativiteit',
  'Onderbouw'
];

async function page(
  path: string,
  mode: 'Domeinen' | 'Modules',
  role: MockRole = 'leerling',
  mock = new MockLiber(LIBER_MINI)
): Promise<{ container: HTMLElement; mock: MockLiber }> {
  const { container } = render(
    <LiberSubsites context={mockContext(mock, path, role)} mode={mode} showStudyGuides={true} showSiteMap={true} />
  );
  await settle();
  return { container, mock };
}

const websRequests = (mock: MockLiber): string[] =>
  mock.requests.filter(r => r.url.endsWith('/_api/web/webs?$select=Title,ServerRelativeUrl&$top=5000')).map(r => r.url);

afterEach(() => jest.restoreAllMocks());

describe('Liber – Domeinen / Modules: vakpagina', () => {
  test('domeinen natuurlijk gesorteerd, in twee kolommen bij meer dan 10', async () => {
    const { container } = await page(PATHS.vak, 'Domeinen');
    expect(container.querySelector('#ContentBlock-Header')?.textContent).toBe('Domeinen');
    const list = container.querySelector('#weblistContainer');
    expect(linkTexts(list)).toEqual(NATUURKUNDE_DOMEINEN);
    expect(list?.className).toBe('liber-columns');
    expect(screen.getByText('Onderbouw').getAttribute('href')).toBe('/sites/liber/Natuurkunde/Onderbouw');
  });

  test('studiewijzers: mappen dicht, natuurlijk gesorteerd, openklappen per map', async () => {
    const { container } = await page(PATHS.vak, 'Domeinen');
    const root = container.querySelector('#StudyGuideListContainer')!;
    const top = Array.from(root.querySelectorAll(':scope > li')).map(li => li.textContent);
    expect(top).toEqual(['▸ Leerjaar 1', '▸ Leerjaar 2', '▸ Leerjaar 10', 'Leerlijn natuurkunde']);

    fireEvent.click(screen.getByText(/Leerjaar 1$/));
    const sub = root.querySelector(':scope > li > #StudyGuideListSubContainer')!;
    expect(Array.from(sub.querySelectorAll(':scope > li')).map(li => li.textContent)).toEqual([
      '▸ Toetsen',
      'Studiewijzer periode 2',
      'Studiewijzer periode 10'
    ]);
    expect(screen.getByText('Studiewijzer periode 2').getAttribute('href')).toMatch(
      /\/Vakinhoud\/Leerjaar%201\/Studiewijzer%20periode%202\.docx\?web=1$/
    );
    expect(screen.getByText(/Leerjaar 1$/).getAttribute('aria-expanded')).toBe('true');
  });

  test('vak zonder Vakinhoud: nette tekst', async () => {
    const { container } = await page('~/Aardrijkskunde', 'Domeinen');
    expect(container.querySelector('#StudyGuideContainer')?.textContent).toBe('Geen studiewijzers gevonden');
  });

  test('fout bij Vakinhoud: alleen dat blok toont een fout, de domeinen staan er wel', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.fail(/Vakinhoud/, 500);
    const { container } = await page(PATHS.vak, 'Domeinen', 'leerling', mock);
    expect(container.querySelector('#StudyGuideContainer .liber-error')?.textContent).toContain('HTTP 500');
    expect(linkTexts(container.querySelector('#weblistContainer'))).toHaveLength(12);
  });

  test('sitemap: niets geladen tot hij openklapt, daarna maximaal 4 tegelijk, één keer', async () => {
    const mock = new MockLiber(LIBER_MINI);
    const { container } = await page(PATHS.vak, 'Domeinen', 'leerling', mock);
    expect(websRequests(mock)).toHaveLength(1);
    expect(container.querySelector('#siteMapHierarchy')).toBeNull();

    mock.delayMs = 5;
    mock.maxInFlight = 0;
    fireEvent.click(screen.getByText('Sitemap'));
    await settle(30);
    expect(websRequests(mock)).toHaveLength(1 + 12);
    expect(mock.maxInFlight).toBeLessThanOrEqual(4);

    const onderbouw = Array.from(container.querySelectorAll('#siteMapHierarchy > li')).find(li =>
      li.querySelector(':scope > a')?.textContent === 'Onderbouw'
    )!;
    expect(linkTexts(onderbouw.querySelector('.liber-sitemap-sub'))).toEqual(['Beweging', 'Elektriciteit', 'Licht']);
    expect(onderbouw.querySelector('a')?.getAttribute('target')).toBe('_blank');

    fireEvent.click(screen.getByText('Sitemap'));
    fireEvent.click(screen.getByText('Sitemap'));
    await settle();
    expect(websRequests(mock)).toHaveLength(1 + 12);
  });

  test('sitemap: een domein dat faalt (429) toont zijn fout, de rest laadt wel', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.fail(/Natuurkunde\/Onderbouw\/_api\/web\/webs/, 429);
    const { container } = await page(PATHS.vak, 'Domeinen', 'leerling', mock);
    fireEvent.click(screen.getByText('Sitemap'));
    await settle(10);
    const items = Array.from(container.querySelectorAll('#siteMapHierarchy > li'));
    const byName = (name: string): Element => items.find(li => li.querySelector(':scope > a')?.textContent === name)!;
    expect(byName('Onderbouw').querySelector('.liber-error')?.textContent).toContain('HTTP 429');
    expect(linkTexts(byName('C1 Dynamica').querySelector('.liber-sitemap-sub'))).toEqual(['C1 Dynamica']);
  });

  test('leerling: geen Editor Tools', async () => {
    await page(PATHS.vak, 'Domeinen', 'leerling');
    expect(screen.queryByText('Editor Tools')).toBeNull();
  });

  test('docent zonder manageSubwebs: geen Editor Tools', async () => {
    await page(PATHS.vak, 'Domeinen', 'docent');
    expect(screen.queryByText('Editor Tools')).toBeNull();
  });

  test('beheerder: Domein toevoegen maakt de subsite met het Domein-sjabloon en zet daarna de Liber-masterpagina', async () => {
    stubDialogs({ confirm: true });
    const { mock } = await page(PATHS.vak, 'Domeinen', 'beheerder');
    expect(screen.getByText('Leerdoel, leerlijn of studiewijzer plaatsen').getAttribute('href')).toBe(
      'https://coornhert.sharepoint.com/sites/liber/Natuurkunde/Vakinhoud'
    );
    fireEvent.click(screen.getByText('Domein toevoegen'));
    const input = document.querySelector('#CreateWebForm input') as HTMLInputElement;
    fireEvent.change(input, { target: { value: 'G1 Kernfysica!' } });
    expect(screen.getByText('URL: /sites/liber/Natuurkunde/G1Kernfysica')).toBeTruthy();
    fireEvent.keyDown(input, { key: 'Enter' });
    await settle();

    expect(mock.writes).toHaveLength(2);
    expect(mock.writes[0]).toMatchObject({
      url: 'https://coornhert.sharepoint.com/sites/liber/Natuurkunde/_api/web/webinfos/add',
      body: {
        parameters: {
          Title: 'G1 Kernfysica!',
          Url: 'G1Kernfysica',
          Language: 1043,
          WebTemplate: '{B1B86738-007B-4F1C-8ECE-D8FE9A394A25}#Domein template',
          UseUniquePermissions: false
        }
      }
    });
    expect(mock.writes[1]).toMatchObject({
      url: 'https://coornhert.sharepoint.com/sites/liber/Natuurkunde/G1Kernfysica/_api/web',
      httpMethod: 'MERGE',
      body: {
        MasterUrl: '/sites/liber/_catalogs/masterpage/SPEYK.master',
        CustomMasterUrl: '/sites/liber/_catalogs/masterpage/SPEYK.master'
      }
    });
  });

  test('beheerder: bestaand domein toevoegen geeft een foutmelding en zet geen masterpagina', async () => {
    stubDialogs({ confirm: true });
    const { mock } = await page(PATHS.vak, 'Domeinen', 'beheerder');
    fireEvent.click(screen.getByText('Domein toevoegen'));
    fireEvent.change(document.querySelector('#CreateWebForm input')!, { target: { value: 'Onderbouw' } });
    fireEvent.click(screen.getByText('Domein aanmaken'));
    await settle();
    expect(mock.writes).toHaveLength(1);
    expect(screen.getByText(/Domein aanmaken mislukt: HTTP 500: Er bestaat al een website/)).toBeTruthy();
  });

  test('beheerder: annuleren of een titel zonder letters verstuurt niets', async () => {
    const dialogs = stubDialogs({ confirm: false });
    const { mock } = await page(PATHS.vak, 'Domeinen', 'beheerder');
    fireEvent.click(screen.getByText('Domein toevoegen'));
    fireEvent.change(document.querySelector('#CreateWebForm input')!, { target: { value: 'Nieuw' } });
    fireEvent.click(screen.getByText('Domein aanmaken'));
    await settle();
    expect(mock.writes).toHaveLength(0);

    dialogs.confirm.mockReturnValue(true);
    fireEvent.change(document.querySelector('#CreateWebForm input')!, { target: { value: '!!!' } });
    fireEvent.click(screen.getByText('Domein aanmaken'));
    await settle();
    expect(mock.writes).toHaveLength(0);
    expect(screen.getByText(/moet letters of cijfers bevatten/)).toBeTruthy();
  });
});

describe('Liber – Domeinen / Modules: domeinpagina', () => {
  test('modules, één kolom, geen studiewijzers en geen sitemap', async () => {
    const { container, mock } = await page(PATHS.domein, 'Modules');
    expect(container.querySelector('#ContentBlock-Header')?.textContent).toBe('Modules');
    const list = container.querySelector('#weblistContainer');
    expect(linkTexts(list)).toEqual(['Beweging', 'Elektriciteit', 'Licht']);
    expect(list?.className).toBe('');
    expect(container.querySelector('#StudyGuideContainer')).toBeNull();
    expect(screen.queryByText('Sitemap')).toBeNull();
    expect(mock.requests).toHaveLength(1);
  });

  test('domein zonder modules', async () => {
    const { container } = await page('~/Natuurkunde/C3Gravitatie', 'Modules');
    expect(container.querySelector('#weblistContainer')?.textContent?.trim()).toBe('Er is niets gevonden');
  });

  test('beheerder: Domein hernoemen', async () => {
    stubDialogs({ confirm: true });
    const { mock } = await page(PATHS.domein, 'Modules', 'beheerder');

    fireEvent.click(screen.getByText('Domein hernoemen'));
    fireEvent.change(screen.getByDisplayValue('Onderbouw'), { target: { value: 'Onderbouw 1-3' } });
    fireEvent.click(screen.getByText('Hernoemen'));
    await settle();
    expect(mock.writes[0]).toMatchObject({
      url: 'https://coornhert.sharepoint.com/sites/liber/Natuurkunde/Onderbouw/_api/web',
      httpMethod: 'MERGE',
      body: { Title: 'Onderbouw 1-3' }
    });
    // Na een geslaagde actie herlaadt de echte pagina; tot dan blijft de rest geblokkeerd.
    fireEvent.click(screen.getByText('Module toevoegen'));
    fireEvent.change(document.querySelector('#CreateWebForm input')!, { target: { value: 'Geluid' } });
    fireEvent.click(screen.getByText('Module aanmaken'));
    await settle();
    expect(mock.writes).toHaveLength(1);
  });

  test('beheerder: Module toevoegen (Module-sjabloon)', async () => {
    stubDialogs({ confirm: true });
    const { mock } = await page(PATHS.domein, 'Modules', 'beheerder');
    fireEvent.click(screen.getByText('Module toevoegen'));
    fireEvent.change(document.querySelector('#CreateWebForm input')!, { target: { value: 'Geluid' } });
    fireEvent.click(screen.getByText('Module aanmaken'));
    await settle();
    expect(mock.writes[0]).toMatchObject({
      body: { parameters: { Url: 'Geluid', WebTemplate: '{1DCEB0EE-6C7B-456C-867F-0DB968EB45A1}#Module template incl links' } }
    });
    expect(mock.writes[1]).toMatchObject({ url: 'https://coornhert.sharepoint.com/sites/liber/Natuurkunde/Onderbouw/Geluid/_api/web' });
  });
});
