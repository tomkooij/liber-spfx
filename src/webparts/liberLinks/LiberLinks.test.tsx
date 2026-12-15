import * as React from 'react';
import { render } from '@testing-library/react';
import LiberLinks from './LiberLinks';
import { MockLiber, mockContext } from '../../test/mockLiber';
import { LIBER_MINI, PATHS } from '../../test/fixtures/liberMini';
import { settle } from '../../test/render';

async function tiles(path: string, mock = new MockLiber(LIBER_MINI)): Promise<{ container: HTMLElement; tiles: Array<{ text: string; href: string }> }> {
  const { container } = render(<LiberLinks context={mockContext(mock, path)} />);
  await settle();
  return {
    container,
    tiles: Array.from(container.querySelectorAll('#HorizontalTiles .tile a')).map(a => ({
      text: (a.textContent ?? '').trim(),
      href: a.getAttribute('href')!
    }))
  };
}

describe('Liber – Links (modulepagina)', () => {
  test('volgt het filter en de volgorde van de weergave "Alle koppelingen"', async () => {
    const { tiles: result } = await tiles(PATHS.licht);
    expect(result).toEqual([
      { text: 'Demonstratie brandpunt', href: 'https://example.org/brandpunt' },
      // geen beschrijving: de URL zelf als tekst, zoals HandigeLinks.js
      { text: 'https://example.org/zonder-beschrijving', href: 'https://example.org/zonder-beschrijving' }
    ]);
  });

  test('zonder weergave "Alle koppelingen": alle links', async () => {
    const { tiles: result } = await tiles(PATHS.dynamica);
    expect(result.map(t => t.text)).toEqual(['PhET Krachten']);
  });

  test('module zonder lijst "Handige links": leeg, geen fout', async () => {
    const { container, tiles: result } = await tiles(PATHS.leeg);
    expect(result).toHaveLength(0);
    expect(container.querySelector('.liber-error')).toBeNull();
  });

  test('links openen in een nieuw tabblad', async () => {
    const { container } = await tiles(PATHS.licht);
    for (const a of Array.from(container.querySelectorAll('#HorizontalTiles a'))) {
      expect(a.getAttribute('target')).toBe('_blank');
      expect(a.getAttribute('rel')).toContain('noopener');
    }
  });

  test('throttling (429): foutmelding', async () => {
    const mock = new MockLiber(LIBER_MINI);
    mock.fail(/Handige%20links|Handige links/, 429);
    const { container } = await tiles(PATHS.licht, mock);
    expect(container.querySelector('.liber-error')?.textContent).toContain('HTTP 429');
  });
});
