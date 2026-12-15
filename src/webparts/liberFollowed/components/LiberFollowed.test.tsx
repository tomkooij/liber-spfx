import * as React from 'react';
import { fireEvent, render, screen } from '@testing-library/react';
import LiberFollowed from './LiberFollowed';
import { MockLiber, mockContext, ORIGIN } from '../../../test/mockLiber';
import { LIBER_MINI, PATHS } from '../../../test/fixtures/liberMini';
import { linkTexts, settle } from '../../../test/render';

function mockWithFollowed(): MockLiber {
  const mock = new MockLiber(LIBER_MINI);
  mock.followed = [
    { Name: 'Natuurkunde', Uri: `${ORIGIN}/sites/liber/Natuurkunde` },
    { Name: 'Biologie OB', Uri: `${ORIGIN}/sites/liber/Biologie%20OB/` },
    { Name: 'Onderbouw', Uri: `${ORIGIN}/sites/liber/Natuurkunde/Onderbouw` },
    { Name: 'Licht', Uri: `${ORIGIN}/sites/liber/Natuurkunde/Onderbouw/Licht` },
    { Name: 'DNA, RNA en eiwitsynthese', Uri: `${ORIGIN}/sites/liber/BiologieOB/Geneticaenerfelijkheid/DNARNAeneiwitsynthese` },
    { Name: 'Teamsite sectie', Uri: `${ORIGIN}/sites/sectie-natuurkunde` },
    { Name: 'Liber zelf', Uri: `${ORIGIN}/sites/liber` }
  ];
  return mock;
}

// eslint-disable-next-line @rushstack/no-new-null -- querySelector geeft null
async function show(kind: 'Vakken' | 'Modules', mock = mockWithFollowed()): Promise<{ list: Element | null; mock: MockLiber }> {
  const { container } = render(<LiberFollowed context={mockContext(mock, PATHS.root)} kind={kind} title={`Mijn ${kind.toLowerCase()}`} />);
  await settle();
  const id = kind === 'Vakken' ? 'Courses' : 'Modules';
  return { list: container.querySelector(`#listContainerFollowing${id}`), mock };
}

describe('Liber – Mijn vakken / Mijn modules (rootpagina)', () => {
  test('Mijn vakken: alleen gevolgde vakken (diepte 1), ook met slash of %20 in de URI', async () => {
    const { list } = await show('Vakken');
    expect(linkTexts(list)).toEqual(['Biologie OB', 'Natuurkunde']);
  });

  test('Mijn modules: alleen modules (diepte 3); domeinen en andere sites niet', async () => {
    const { list } = await show('Modules');
    expect(linkTexts(list)).toEqual(['DNA, RNA en eiwitsynthese', 'Licht']);
    expect(screen.getByText('Licht').getAttribute('href')).toBe(`${ORIGIN}/sites/liber/Natuurkunde/Onderbouw/Licht`);
  });

  test('niets gevolgd', async () => {
    const mock = new MockLiber(LIBER_MINI);
    expect((await show('Vakken', mock)).list?.textContent).toBe('Je volgt nog geen vakken');
    expect((await show('Modules', mock)).list?.textContent).toBe('Je volgt nog geen modules');
  });

  test('kruisje: stopfollowing met de URI van SharePoint, item verdwijnt zonder herladen', async () => {
    const { list, mock } = await show('Modules');
    fireEvent.click(screen.getByLabelText('Stop met volgen: Licht'));
    await settle();
    expect(mock.writes).toHaveLength(1);
    expect(mock.writes[0]).toMatchObject({
      url: 'https://coornhert.sharepoint.com/sites/liber/_api/social.following/stopfollowing',
      body: {
        actor: {
          __metadata: { type: 'SP.Social.SocialActorInfo' },
          ActorType: 2,
          ContentUri: `${ORIGIN}/sites/liber/Natuurkunde/Onderbouw/Licht`,
          Id: null
        }
      }
    });
    expect(linkTexts(list)).toEqual(['DNA, RNA en eiwitsynthese']);
  });

  test('ontvolgen mislukt: item blijft staan, melding erbij', async () => {
    const mock = mockWithFollowed();
    mock.fail(/stopfollowing/, 500);
    const { list } = await show('Modules', mock);
    fireEvent.click(screen.getByLabelText('Stop met volgen: Licht'));
    await settle();
    expect(linkTexts(list)).toEqual(['DNA, RNA en eiwitsynthese', 'Licht']);
    expect(list?.textContent).toContain('Kon "Licht" niet ontvolgen (HTTP 500');
  });

  test('ophalen mislukt: foutmelding', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.fail(/my\/followed/, 401);
    const { list } = await show('Vakken', mock);
    expect(list?.textContent).toContain('Kon gevolgde vakken niet laden (HTTP 401');
  });
});
