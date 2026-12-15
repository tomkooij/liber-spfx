import * as React from 'react';
import { act, render } from '@testing-library/react';
import type { WebPartContext } from '@microsoft/sp-webpart-base';
import LiberAllCourses from '../webparts/liberAllCourses/components/LiberAllCourses';
import LiberFollowed from '../webparts/liberFollowed/components/LiberFollowed';
import LiberModuleFiles from '../webparts/liberModuleFiles/components/LiberModuleFiles';
import { clearLiberCache, renameCurrentWeb, shared, withCache } from '../common/liberApi';
import { MockLiber, mockContext, ORIGIN } from './mockLiber';
import { LIBER_MINI, PATHS } from './fixtures/liberMini';
import { itemNames, linkTexts, settle } from './render';

/** Rootpagina zoals op Liber: drie webonderdelen die elk de gevolgde sites nodig hebben. */
function renderRoot(ctx: WebPartContext): HTMLElement {
  return render(
    <>
      <LiberFollowed context={ctx} kind="Modules" title="Mijn modules" />
      <LiberFollowed context={ctx} kind="Vakken" title="Mijn vakken" />
      <LiberAllCourses context={ctx} title="Alle vakken" exclude={['Zoeken']} />
    </>
  ).container;
}

const followedCalls = (mock: MockLiber): number => mock.requests.filter(r => /my\/followed/.test(r.url)).length;

const asUser = (ctx: WebPartContext, loginName: string): WebPartContext =>
  ({ ...ctx, pageContext: { ...ctx.pageContext, user: { loginName } } }) as unknown as WebPartContext;

afterEach(() => jest.restoreAllMocks());

describe('Gedeelde aanroepen en cache', () => {
  test('rootpagina: de gevolgde sites worden één keer opgevraagd, niet drie keer', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.followed = [{ Name: 'Natuurkunde', Uri: `${ORIGIN}/sites/liber/Natuurkunde` }];
    const container = renderRoot(mockContext(mock, PATHS.root));
    await settle();
    expect(followedCalls(mock)).toBe(1);
    expect(linkTexts(container.querySelector('#listContainerFollowingCourses'))).toEqual(['Natuurkunde']);
  });

  test('tweede bezoek: de lijst staat er meteen, nog voor SharePoint antwoordt', async () => {
    const first = new MockLiber(LIBER_MINI);
    const firstVisit = render(<LiberAllCourses context={mockContext(first, PATHS.root)} title="Alle vakken" exclude={['Zoeken']} />);
    await settle();
    firstVisit.unmount();

    const second = new MockLiber(LIBER_MINI);
    second.delayMs = 50;
    const { container } = render(<LiberAllCourses context={mockContext(second, PATHS.root)} title="Alle vakken" exclude={['Zoeken']} />);
    // Nog geen antwoord van de mock, toch al de vakken
    expect(linkTexts(container.querySelector('#weblistContainer'))).toEqual(['Aardrijkskunde', 'Biologie OB', 'Natuurkunde']);
    await act(() => new Promise(resolve => setTimeout(resolve, 80))); // het vertraagde verzoek afmaken
  });

  test('verandert er iets in SharePoint, dan wordt de bewaarde lijst bijgewerkt', async () => {
    const first = new MockLiber(LIBER_MINI);
    const firstVisit = render(<LiberAllCourses context={mockContext(first, PATHS.root)} title="Alle vakken" exclude={['Zoeken']} />);
    await settle();
    firstVisit.unmount();

    const second = new MockLiber(LIBER_MINI);
    second.root.kids!.push({ t: 'Duits', u: '~/Duits' });
    const { container } = render(<LiberAllCourses context={mockContext(second, PATHS.root)} title="Alle vakken" exclude={['Zoeken']} />);
    await settle();
    expect(linkTexts(container.querySelector('#weblistContainer'))).toEqual(['Aardrijkskunde', 'Biologie OB', 'Duits', 'Natuurkunde']);
  });

  test('verversen mislukt terwijl er een bewaarde lijst is: die blijft staan, geen foutmelding', async () => {
    jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    const first = new MockLiber(LIBER_MINI);
    const firstVisit = render(<LiberModuleFiles context={mockContext(first, PATHS.licht)} category="Compendium" includePages={true} showSource={false} />);
    await settle();
    firstVisit.unmount();

    const second = new MockLiber(LIBER_MINI);
    second.fail(/GetItems/, 503);
    const { container } = render(
      <LiberModuleFiles context={mockContext(second, PATHS.licht)} category="Compendium" includePages={true} showSource={false} />
    );
    await settle();
    expect(itemNames(container.querySelector('#Results-Compendium-List')).length).toBeGreaterThan(0);
    expect(container.textContent).not.toMatch(/HTTP 503|Mockfout/);
  });

  test('zonder bewaarde lijst gaat een fout gewoon door', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.fail(/GetItems/, 503);
    const { container } = render(
      <LiberModuleFiles context={mockContext(mock, PATHS.licht)} category="Compendium" includePages={true} showSource={false} />
    );
    await settle();
    expect(container.textContent).toMatch(/Mockfout 503/);
  });

  test('per gebruiker: een andere gebruiker ziet niet de bewaarde lijst van de vorige', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.followed = [{ Name: 'Natuurkunde', Uri: `${ORIGIN}/sites/liber/Natuurkunde` }];
    const ctx = mockContext(mock, PATHS.root);
    const seen: string[][] = [];
    await withCache(asUser(ctx, 'i:0#.f|membership|a@school.nl'), 'followed', async () => ['van A'], v => seen.push(v));
    await withCache(asUser(ctx, 'i:0#.f|membership|b@school.nl'), 'followed', async () => ['van B'], v => seen.push(v));
    expect(seen).toEqual([['van A'], ['van B']]);
  });

  test('volgen wist de bewaarde gevolgde sites; Editor Tools wissen alles', async () => {
    const mock = new MockLiber(LIBER_MINI);
    const ctx = mockContext(mock, PATHS.licht, 'docent');
    await withCache(ctx, 'followed', async () => ['x'], () => undefined);
    await withCache(ctx, 'webs|y', async () => ['y'], () => undefined);
    clearLiberCache('followed');
    expect(Object.keys(window.localStorage).filter(k => k.startsWith('liber:'))).toHaveLength(1);
    await renameCurrentWeb(ctx, 'Licht en lenzen');
    expect(Object.keys(window.localStorage).filter(k => k.startsWith('liber:'))).toHaveLength(0);
  });

  test('shared: gelijktijdige aanvragen delen één verzoek; daarna weer een nieuw', async () => {
    let calls = 0;
    const load = async (): Promise<number> => ++calls;
    const [a, b] = await Promise.all([shared('k', load), shared('k', load)]);
    expect([a, b, calls]).toEqual([1, 1, 1]);
    expect(await shared('k', load)).toBe(2);
  });

  test('na wissen sluit een nieuwe aanvraag niet aan bij een oud, nog lopend verzoek', async () => {
    let release: (v: string) => void = () => undefined;
    const old = shared('liber:v1:|followed', () => new Promise<string>(resolve => (release = resolve)));
    clearLiberCache('followed');
    const fresh = shared('liber:v1:|followed', async () => 'na volgen');
    release('van voor volgen');
    expect(await old).toBe('van voor volgen');
    expect(await fresh).toBe('na volgen');
  });

  test('kapotte of verlopen cache wordt genegeerd', async () => {
    const ctx = mockContext(new MockLiber(LIBER_MINI), PATHS.root);
    window.localStorage.setItem('liber:v1:|kapot', '{niet: json');
    window.localStorage.setItem('liber:v1:|oud', JSON.stringify({ t: Date.now() - 8 * 24 * 3600 * 1000, v: ['oud'] }));
    const seen: unknown[] = [];
    await withCache(ctx, 'kapot', async () => 'vers', v => seen.push(v));
    await withCache(ctx, 'oud', async () => ['nieuw'], v => seen.push(v));
    expect(seen).toEqual(['vers', ['nieuw']]);
  });
});
