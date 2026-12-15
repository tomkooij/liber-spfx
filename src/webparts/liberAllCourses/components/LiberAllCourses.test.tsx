import * as React from 'react';
import { fireEvent, render, screen } from '@testing-library/react';
import LiberAllCourses from './LiberAllCourses';
import LiberFollowed from '../../liberFollowed/components/LiberFollowed';
import { MockLiber, mockContext, ORIGIN, type MockRole } from '../../../test/mockLiber';
import { LIBER_MINI, PATHS } from '../../../test/fixtures/liberMini';
import { linkTexts, settle, stubDialogs } from '../../../test/render';

async function show(
  role: MockRole = 'leerling',
  mock = new MockLiber(LIBER_MINI),
  path: string = PATHS.root
): Promise<{ container: HTMLElement; mock: MockLiber }> {
  const { container } = render(<LiberAllCourses context={mockContext(mock, path, role)} title="Alle vakken" exclude={['Zoeken']} />);
  await settle();
  return { container, mock };
}

afterEach(() => jest.restoreAllMocks());

describe('Liber – Alle vakken (rootpagina)', () => {
  test('alle vakken behalve Zoeken, gesorteerd', async () => {
    const { container } = await show();
    expect(linkTexts(container.querySelector('#weblistContainer'))).toEqual(['Aardrijkskunde', 'Biologie OB', 'Natuurkunde']);
  });

  test('ook vanaf een subsite: altijd de vakken van de root', async () => {
    const { container } = await show('leerling', new MockLiber(LIBER_MINI), PATHS.licht);
    expect(linkTexts(container.querySelector('#weblistContainer'))).toEqual(['Aardrijkskunde', 'Biologie OB', 'Natuurkunde']);
  });

  test('gevolgd vak: vinkje; overige: plusje', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.followed = [{ Name: 'Natuurkunde', Uri: `${ORIGIN}/sites/liber/natuurkunde/` }];
    await show('leerling', mock);
    expect(screen.getByTitle('Staat in Mijn vakken')).toBeTruthy();
    expect(screen.queryByLabelText('Voeg Natuurkunde toe aan mijn vakken')).toBeNull();
    expect(screen.getByLabelText('Voeg Aardrijkskunde toe aan mijn vakken')).toBeTruthy();
  });

  test('plusje volgt het vak, en Mijn vakken op dezelfde pagina werkt zich meteen bij', async () => {
    const mock = new MockLiber(LIBER_MINI);
    const ctx = mockContext(mock, PATHS.root);
    const { container } = render(
      <>
        <LiberFollowed context={ctx} kind="Vakken" title="Mijn vakken" />
        <LiberAllCourses context={ctx} title="Alle vakken" exclude={['Zoeken']} />
      </>
    );
    await settle();
    expect(container.querySelector('#listContainerFollowingCourses')?.textContent).toBe('Je volgt nog geen vakken');

    fireEvent.click(screen.getByLabelText('Voeg Aardrijkskunde toe aan mijn vakken'));
    await settle();

    expect(mock.writes).toHaveLength(1);
    expect(mock.writes[0]).toMatchObject({
      url: 'https://coornhert.sharepoint.com/sites/liber/_api/social.following/follow',
      body: { actor: { ActorType: 2, ContentUri: `${ORIGIN}/sites/liber/Aardrijkskunde` } }
    });
    expect(linkTexts(container.querySelector('#listContainerFollowingCourses'))).toEqual(['Aardrijkskunde']);
    expect(screen.queryByLabelText('Voeg Aardrijkskunde toe aan mijn vakken')).toBeNull();
  });

  test('limiet bereikt (resultaat 2): begrijpelijke melding, geen vinkje', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.followResult = 2;
    await show('leerling', mock);
    fireEvent.click(screen.getByLabelText('Voeg Aardrijkskunde toe aan mijn vakken'));
    await settle();
    expect(screen.getByText(/Kon "Aardrijkskunde" niet volgen \(je volgt al het maximale aantal sites\)/)).toBeTruthy();
    expect(screen.queryByTitle('Staat in Mijn vakken')).toBeNull();
  });

  test('volgstatus niet op te halen: lijst staat er toch, met plusjes', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.fail(/my\/followed/, 500);
    const { container } = await show('leerling', mock);
    expect(linkTexts(container.querySelector('#weblistContainer'))).toHaveLength(3);
    expect(container.querySelectorAll('button.listContentFollowingSocial')).toHaveLength(3);
  });

  test('Editor Tools alleen voor een beheerder op de root', async () => {
    await show('docent');
    expect(screen.queryByText('Vak toevoegen')).toBeNull();
    await show('beheerder', new MockLiber(LIBER_MINI), PATHS.vak);
    expect(screen.queryByText('Vak toevoegen')).toBeNull();
  });

  test('Vak toevoegen: Vaksite-sjabloon op de root, daarna de Liber-masterpagina', async () => {
    stubDialogs({ confirm: true });
    const { mock } = await show('beheerder');
    fireEvent.click(screen.getByText('Vak toevoegen'));
    fireEvent.change(document.querySelector('#CreateWebForm input')!, { target: { value: 'Wiskunde E' } });
    expect(screen.getByText('URL: /sites/liber/WiskundeE')).toBeTruthy();
    fireEvent.click(screen.getByText('Vak aanmaken'));
    await settle();
    expect(mock.writes[0]).toMatchObject({
      url: 'https://coornhert.sharepoint.com/sites/liber/_api/web/webinfos/add',
      body: { parameters: { Title: 'Wiskunde E', Url: 'WiskundeE', WebTemplate: '{D2C23379-BE82-4438-8AE4-C0D19951992A}#Vaksite template' } }
    });
    expect(mock.writes[1]).toMatchObject({ url: 'https://coornhert.sharepoint.com/sites/liber/WiskundeE/_api/web', httpMethod: 'MERGE' });
  });
});
