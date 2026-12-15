import type { ILiberFile } from './liberApi';

export type AppKind = 'word' | 'excel' | 'powerpoint' | 'pdf' | undefined;

export interface IFileLinks {
  /** Link om in de browser te openen (altijd in nieuw tabblad, zoals het origineel). */
  browserUrl: string;
  /** Link naar de Office-desktop-app, of de pdf zelf. Undefined: geen tweede icoon. */
  appUrl?: string;
  appKind: AppKind;
  /** Of de app-link in een nieuw tabblad opent (alleen pdf). */
  appNewTab: boolean;
}

const OFFICE: Record<string, { kind: AppKind; scheme: string }> = {
  doc: { kind: 'word', scheme: 'ms-word' },
  docx: { kind: 'word', scheme: 'ms-word' },
  docm: { kind: 'word', scheme: 'ms-word' },
  xls: { kind: 'excel', scheme: 'ms-excel' },
  xlsx: { kind: 'excel', scheme: 'ms-excel' },
  xlsm: { kind: 'excel', scheme: 'ms-excel' },
  ppt: { kind: 'powerpoint', scheme: 'ms-powerpoint' },
  pptx: { kind: 'powerpoint', scheme: 'ms-powerpoint' },
  pptm: { kind: 'powerpoint', scheme: 'ms-powerpoint' }
};

/**
 * Bepaalt de twee links per bestand, zoals loadFiles*.js:
 *  - Office: openen in de browser (?web=1) + ms-word:ofe|u|https://host/pad voor de desktop-app
 *  - pdf: openen in nieuw tabblad (beide links naar het bestand)
 *  - overig (o.a. .aspx-lespagina's): alleen de gewone link
 */
export function getFileLinks(file: ILiberFile, origin: string): IFileLinks {
  // Per padsegment coderen: encodeURI laat '#' en '?' staan, waardoor "Extra #1.pdf" afbreekt.
  const absolute = origin + file.fileRef.split('/').map(encodeURIComponent).join('/');
  const office = OFFICE[file.fileType];
  if (office) {
    return {
      browserUrl: `${absolute}?web=1`,
      appUrl: `${office.scheme}:ofe|u|${absolute}`,
      appKind: office.kind,
      appNewTab: false
    };
  }
  if (file.fileType === 'pdf') {
    return { browserUrl: absolute, appUrl: absolute, appKind: 'pdf', appNewTab: true };
  }
  return { browserUrl: absolute, appKind: undefined, appNewTab: false };
}
