import * as React from 'react';
import { fireEvent, render, screen } from '@testing-library/react';
import LiberEditorTools from './LiberEditorTools';
import { MockLiber, mockContext, type MockRole } from '../../test/mockLiber';
import { LIBER_MINI, PATHS } from '../../test/fixtures/liberMini';
import { settle, stubDialogs } from '../../test/render';

function open(role: MockRole = 'beheerder', path: string = PATHS.licht): MockLiber {
  const mock = new MockLiber(LIBER_MINI);
  render(<LiberEditorTools context={mockContext(mock, path, role)} />);
  const header = screen.queryByText('Editor Tools');
  if (header) fireEvent.click(header);
  return mock;
}

afterEach(() => jest.restoreAllMocks());

describe('Liber – Editor Tools (modulepagina)', () => {
  test('leerling ziet niets', () => {
    open('leerling');
    expect(screen.queryByText('Editor Tools')).toBeNull();
  });

  test('docent ziet de beheerlinks van deze module', () => {
    open('docent');
    const href = (text: string): string | null => screen.getByText(text).getAttribute('href');
    expect(href('Documenten beheren')).toBe('/sites/liber/Natuurkunde/Onderbouw/Licht/Documenten');
    expect(href('Paginas beheren')).toBe('/sites/liber/Natuurkunde/Onderbouw/Licht/Paginas');
    expect(href('Links beheren')).toBe('/sites/liber/Natuurkunde/Onderbouw/Licht/Lists/Handige%20links');
    expect(href('Lesplannen beheren')).toBe('/sites/liber/Natuurkunde/Onderbouw/Licht/Lesplan');
  });

  test('docent zonder manageWeb ziet geen hernoemen en verwijderen', () => {
    open('docent');
    expect(screen.getByText('Documenten beheren')).toBeTruthy();
    expect(screen.queryByText('Module hernoemen')).toBeNull();
    expect(screen.queryByText('Module verwijderen')).toBeNull();
  });

  test('op een domein (geen module) staan hernoemen en verwijderen er niet', () => {
    open('beheerder', PATHS.domein);
    expect(screen.getByText('Documenten beheren')).toBeTruthy();
    expect(screen.queryByText('Module hernoemen')).toBeNull();
    expect(screen.queryByText('Module verwijderen')).toBeNull();
  });

  test('tijdens het verwijderen zijn de knoppen uitgeschakeld: één DELETE bij dubbelklikken', async () => {
    stubDialogs({ confirm: true, prompt: 'Licht' });
    const mock = open();
    mock.delayMs = 50;
    fireEvent.click(screen.getByText('Module verwijderen'));
    await settle(1);
    expect((screen.getByText('Module verwijderen') as HTMLButtonElement).disabled).toBe(true);
    fireEvent.click(screen.getByText('Module verwijderen'));
    await new Promise(resolve => setTimeout(resolve, 100));
    await settle();
    expect(mock.writes.filter(w => w.httpMethod === 'DELETE')).toHaveLength(1);
  });

  test('hernoemen stuurt één MERGE met de nieuwe titel naar deze module', async () => {
    stubDialogs({ confirm: true });
    const mock = open();
    fireEvent.click(screen.getByText('Module hernoemen'));
    fireEvent.change(screen.getByDisplayValue('Licht'), { target: { value: '  Licht en kleur ' } });
    fireEvent.click(screen.getByText('Hernoemen'));
    await settle();
    expect(mock.writes).toHaveLength(1);
    expect(mock.writes[0]).toMatchObject({
      url: 'https://coornhert.sharepoint.com/sites/liber/Natuurkunde/Onderbouw/Licht/_api/web',
      httpMethod: 'MERGE',
      body: { Title: 'Licht en kleur' }
    });
    expect(mock.find(PATHS.licht)?.t).toBe('Licht en kleur');
  });

  test('hernoemen annuleren: niets verstuurd', async () => {
    stubDialogs({ confirm: false });
    const mock = open();
    fireEvent.click(screen.getByText('Module hernoemen'));
    fireEvent.click(screen.getByText('Hernoemen'));
    await settle();
    expect(mock.writes).toHaveLength(0);
  });

  test('verwijderen met een verkeerd getypte naam: niets verwijderd, wel een melding', async () => {
    const dialogs = stubDialogs({ confirm: true, prompt: 'licht' });
    const mock = open();
    fireEvent.click(screen.getByText('Module verwijderen'));
    await settle();
    expect(mock.writes).toHaveLength(0);
    expect(dialogs.alert).toHaveBeenCalledWith('De naam klopt niet. De module is niet verwijderd.');
  });

  test('verwijderen geannuleerd bij de naamvraag: geen melding, niets verwijderd', async () => {
    const dialogs = stubDialogs({ confirm: true, prompt: null });
    const mock = open();
    fireEvent.click(screen.getByText('Module verwijderen'));
    await settle();
    expect(mock.writes).toHaveLength(0);
    expect(dialogs.alert).not.toHaveBeenCalled();
  });

  test('verwijderen met de juiste naam: één DELETE op deze module', async () => {
    stubDialogs({ confirm: true, prompt: 'Licht' });
    const mock = open();
    fireEvent.click(screen.getByText('Module verwijderen'));
    await settle();
    expect(mock.writes).toHaveLength(1);
    expect(mock.writes[0]).toMatchObject({
      url: 'https://coornhert.sharepoint.com/sites/liber/Natuurkunde/Onderbouw/Licht/_api/web',
      httpMethod: 'DELETE'
    });
    expect(mock.find(PATHS.licht)).toBeUndefined();
  });

  test('verwijderen mislukt: foutmelding zichtbaar', async () => {
    stubDialogs({ confirm: true, prompt: 'Licht' });
    const mock = new MockLiber(LIBER_MINI);
    mock.fail(/Licht\/_api\/web$/, 403);
    render(<LiberEditorTools context={mockContext(mock, PATHS.licht, 'beheerder')} />);
    fireEvent.click(screen.getByText('Editor Tools'));
    fireEvent.click(screen.getByText('Module verwijderen'));
    await settle();
    expect(screen.getByText(/Verwijderen mislukt: HTTP 403/)).toBeTruthy();
  });
});
