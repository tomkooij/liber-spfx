import { act } from '@testing-library/react';

/** Wacht tot alle openstaande mock-verzoeken (setTimeout 0) en React-updates klaar zijn. */
export async function settle(rounds: number = 5): Promise<void> {
  for (let i = 0; i < rounds; i++) {
    await act(async () => {
      await new Promise(resolve => setTimeout(resolve, 0));
    });
  }
}

/** Tekst van de naam-<span> in elk lijstitem (zonder icoontjes en bronlabel). */
// eslint-disable-next-line @rushstack/no-new-null -- querySelector geeft null
export function itemNames(list: Element | null | undefined): string[] {
  if (!list) return [];
  return Array.from(list.querySelectorAll(':scope > li > span:not(.liber-source-badge)')).map(s => s.textContent ?? '');
}

/** Tekst van de directe links in een lijst. */
// eslint-disable-next-line @rushstack/no-new-null -- querySelector geeft null
export function linkTexts(list: Element | null | undefined): string[] {
  if (!list) return [];
  return Array.from(list.querySelectorAll(':scope > li > a')).map(a => (a.textContent ?? '').trim());
}

/** Zet window.confirm/prompt/alert vast op een antwoord en onderdruk jsdom-meldingen over navigatie. */
// eslint-disable-next-line @rushstack/no-new-null -- window.prompt geeft null bij Annuleren
export function stubDialogs(answers: { confirm?: boolean; prompt?: string | null } = {}): {
  confirm: jest.SpyInstance;
  prompt: jest.SpyInstance;
  alert: jest.SpyInstance;
} {
  jest.spyOn(console, 'error').mockImplementation(() => undefined);
  return {
    confirm: jest.spyOn(window, 'confirm').mockReturnValue(answers.confirm ?? true),
    prompt: jest.spyOn(window, 'prompt').mockReturnValue(answers.prompt === undefined ? null : answers.prompt),
    alert: jest.spyOn(window, 'alert').mockImplementation(() => undefined)
  };
}
