import type { IMockWeb } from '../mockLiber';

/**
 * Kleine mock-Liber in hetzelfde formaat als ../liber-data.json (t = titel, u = pad, libs, links, kids).
 * Echte namen uit de dump van 14-12-2026, aangevuld met lastige gevallen:
 * natuurlijke sortering (Les 9 / Les 10), '#' en '%' in bestandsnamen, Office-typen, Paginas,
 * een module zonder lijst "Handige links", een domein met dezelfde naam als zijn module,
 * een vak met meer dan 10 domeinen en geneste Vakinhoud.
 */
const LICHT = '~/Natuurkunde/Onderbouw/Licht';

export const LIBER_MINI: IMockWeb[] = [
  {
    t: 'Natuurkunde',
    u: '~/Natuurkunde',
    libs: [
      {
        t: 'Vakinhoud',
        files: [
          '~/Natuurkunde/Vakinhoud/Leerlijn natuurkunde.pdf',
          '~/Natuurkunde/Vakinhoud/Leerjaar 10/Oud.docx',
          '~/Natuurkunde/Vakinhoud/Leerjaar 2/Studiewijzer periode 1.docx',
          '~/Natuurkunde/Vakinhoud/Leerjaar 1/Studiewijzer periode 2.docx',
          '~/Natuurkunde/Vakinhoud/Leerjaar 1/Studiewijzer periode 10.docx',
          '~/Natuurkunde/Vakinhoud/Leerjaar 1/Toetsen/PTA klas 1.xlsx'
        ]
      }
    ],
    links: [],
    kids: [
      {
        t: 'A Vaardigheden',
        u: '~/Natuurkunde/AVaardigheden',
        kids: [{ t: 'Testmodule1', u: '~/Natuurkunde/AVaardigheden/Testmodule1', libs: [], noLinksList: true }]
      },
      { t: 'B1 Trillingen en Golven', u: '~/Natuurkunde/B1TrillingenenGolven' },
      { t: 'B2 Medische beeldvorming', u: '~/Natuurkunde/B2Medischebeeldvorming' },
      {
        t: 'C1 Dynamica',
        u: '~/Natuurkunde/C1Dynamica',
        kids: [
          {
            t: 'C1 Dynamica',
            u: '~/Natuurkunde/C1Dynamica/C1Dynamica',
            libs: [{ t: 'Documenten', files: ['~/Natuurkunde/C1Dynamica/C1Dynamica/Documenten/Compendium/Compendium Dynamica.docx'] }],
            // Lijst zonder weergave "Alle koppelingen": dan komen alle links mee.
            links: [{ t: 'PhET Krachten', u: 'https://example.org/phet', c: 'zichtbaar zonder weergave' }]
          }
        ]
      },
      { t: 'C10 Extra', u: '~/Natuurkunde/C10Extra' },
      { t: 'C2 Energie en arbeid', u: '~/Natuurkunde/C2Energieenarbeid' },
      { t: 'C3 Gravitatie', u: '~/Natuurkunde/C3Gravitatie' },
      { t: 'D1 Elektriciteit', u: '~/Natuurkunde/D1Elektriciteit' },
      { t: 'D2 Elektromagnetisme', u: '~/Natuurkunde/D2Elektromagnetisme' },
      { t: 'E2 Astrofysica', u: '~/Natuurkunde/E2Astrofysica' },
      { t: 'F2 Relativiteit', u: '~/Natuurkunde/F2Relativiteit' },
      {
        t: 'Onderbouw',
        u: '~/Natuurkunde/Onderbouw',
        kids: [
          {
            t: 'Licht',
            u: LICHT,
            libs: [
              {
                t: 'Documenten',
                files: [
                  `${LICHT}/Documenten/Opdrachten/Antwoorden Licht.pdf`,
                  `${LICHT}/Documenten/Opdrachten/Werkboek Licht.pdf`,
                  `${LICHT}/Documenten/Toetsen/Oefentoets Breking (met uitwerkingen).pdf`,
                  `${LICHT}/Documenten/Compendium/Compendium Licht.pdf`,
                  `${LICHT}/Documenten/Compendium/Les 10 Lenzen.pptx`,
                  `${LICHT}/Documenten/Compendium/Les 9 Breking.docx`,
                  `${LICHT}/Documenten/Compendium/Hoofdstuk 2/Extra #1 100% spiegels.pdf`,
                  `${LICHT}/Documenten/Compendium/Meetresultaten.xlsx`,
                  `${LICHT}/Documenten/Compendium/Lichtstralen.png`,
                  `${LICHT}/Documenten/Overig/Niet tonen.docx`
                ]
              },
              { t: 'Paginas', files: [`${LICHT}/Paginas/Opdrachten/Practicum spiegels.aspx`, `${LICHT}/Paginas/Compendium/Les 1 Schaduw.aspx`] }
            ],
            links: [
              { t: 'Demonstratie brandpunt', u: 'https://example.org/brandpunt' },
              { u: 'https://example.org/zonder-beschrijving' },
              { t: 'Extra opgaven breking', u: 'https://example.org/breking', c: 'valt weg door het filter van de weergave' }
            ],
            linksViewQuery: '<Where><IsNull><FieldRef Name="Comments" /></IsNull></Where><OrderBy><FieldRef Name="ID" /></OrderBy>'
          },
          { t: 'Beweging', u: '~/Natuurkunde/Onderbouw/Beweging' },
          { t: 'Elektriciteit', u: '~/Natuurkunde/Onderbouw/Elektriciteit' }
        ]
      }
    ]
  },
  {
    t: 'Biologie OB',
    u: '~/BiologieOB',
    kids: [
      {
        t: 'Genetica en erfelijkheid',
        u: '~/BiologieOB/Geneticaenerfelijkheid',
        kids: [
          {
            t: 'DNA, RNA en eiwitsynthese',
            u: '~/BiologieOB/Geneticaenerfelijkheid/DNARNAeneiwitsynthese',
            libs: [{ t: 'Paginas', files: ['~/BiologieOB/Geneticaenerfelijkheid/DNARNAeneiwitsynthese/Paginas/Compendium/Transcriptie.aspx'] }]
          }
        ]
      }
    ]
  },
  { t: 'Aardrijkskunde', u: '~/Aardrijkskunde' },
  { t: 'Zoeken', u: '~/Zoeken' }
];

export const PATHS = {
  root: '~',
  vak: '~/Natuurkunde',
  domein: '~/Natuurkunde/Onderbouw',
  licht: LICHT,
  leeg: '~/Natuurkunde/AVaardigheden/Testmodule1',
  dynamica: '~/Natuurkunde/C1Dynamica/C1Dynamica',
  biologie: '~/BiologieOB/Geneticaenerfelijkheid/DNARNAeneiwitsynthese'
} as const;
