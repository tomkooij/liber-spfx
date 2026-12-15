/// <reference types="node" />
import * as fs from 'fs';
import * as path from 'path';
import { getModuleFiles, getSubwebs, naturalCompare, displayName, type LiberCategory } from '../common/liberApi';
import { getFileLinks } from '../common/fileLinks';
import { MockLiber, mockContext, toServerRelative, ORIGIN, type IMockWeb } from './mockLiber';

/**
 * Draait de echte Liber-dump (../liber-data.json + ../liber-paginas.json, naast deze repo)
 * door de mock-Liber. Die bestanden staan niet in de repo; zonder dump wordt deze test overgeslagen
 * (bijvoorbeeld op GitHub Actions).
 */
const ROOT = path.resolve(__dirname, '..', '..', '..');
const DATA = path.join(ROOT, 'liber-data.json');
const PAGINAS = path.join(ROOT, 'liber-paginas.json');
const describeIfDump = fs.existsSync(DATA) && fs.existsSync(PAGINAS) ? describe : describe.skip;

const CATEGORIES: LiberCategory[] = ['Compendium', 'Opdrachten', 'Toetsen'];

function loadDump(): IMockWeb[] {
  const vakken = JSON.parse(fs.readFileSync(DATA, 'utf-8')) as IMockWeb[];
  const paginas = JSON.parse(fs.readFileSync(PAGINAS, 'utf-8')) as Record<string, Array<[string, string]>>;
  const walk = (web: IMockWeb): void => {
    const pages = paginas[web.u];
    if (pages?.length) (web.libs = web.libs ?? []).push({ t: 'Paginas', files: pages.map(p => p[0]) });
    for (const link of web.links ?? []) {
      // in de dump is een lege beschrijving/opmerking null
      if (link.t === null) delete link.t;
      if (link.c === null) delete link.c;
    }
    (web.kids ?? []).forEach(walk);
  };
  vakken.forEach(walk);
  return vakken;
}

function modulesOf(vakken: IMockWeb[]): IMockWeb[] {
  const result: IMockWeb[] = [];
  const walk = (web: IMockWeb, depth: number): void => {
    if (depth === 3) result.push(web);
    (web.kids ?? []).forEach(k => walk(k, depth + 1));
  };
  vakken.forEach(v => walk(v, 1));
  return result;
}

describeIfDump('volledige Liber-dump door de mock', () => {
  const vakken = fs.existsSync(DATA) && fs.existsSync(PAGINAS) ? loadDump() : [];
  const mock = new MockLiber(vakken);
  const modules = modulesOf(vakken);

  test('de dump bevat de verwachte omvang', () => {
    expect(vakken.length).toBe(37);
    expect(modules.length).toBeGreaterThan(1200);
  });

  test('elke module: precies de bestanden uit Documenten/{categorie} en Paginas/{categorie}, gesorteerd', async () => {
    const problems: string[] = [];
    let total = 0;
    for (const module of modules) {
      const ctx = mockContext(mock, module.u);
      for (const category of CATEGORIES) {
        const expected = (module.libs ?? [])
          .filter(l => l.t === 'Documenten' || l.t === 'Paginas')
          .reduce<string[]>((all, l) => all.concat(l.files.filter(f => f.startsWith(`${module.u}/${l.t}/${category}/`))), [])
          .map(toServerRelative)
          .sort();
        const files = await getModuleFiles(ctx, category, true);
        total += files.length;
        const got = files.map(f => f.fileRef).sort();
        if (JSON.stringify(got) !== JSON.stringify(expected)) {
          problems.push(`${module.u} ${category}: verwacht ${expected.length}, kreeg ${got.length}`);
        }
        const names = files.map(f => displayName(f.fileLeafRef));
        for (let i = 1; i < names.length; i++) {
          if (naturalCompare(names[i - 1], names[i]) > 0) problems.push(`${module.u} ${category}: sortering bij "${names[i]}"`);
        }
      }
    }
    expect(problems).toEqual([]);
    expect(total).toBeGreaterThan(1000);
  }, 120000);

  test('elk bestand in de dump geeft een geldige link die terugleidt naar het bestand', () => {
    const problems: string[] = [];
    const walk = (web: IMockWeb): void => {
      for (const lib of web.libs ?? []) {
        for (const f of lib.files) {
          const fileRef = toServerRelative(f);
          const leaf = fileRef.substring(fileRef.lastIndexOf('/') + 1);
          const links = getFileLinks(
            { fileRef, fileLeafRef: leaf, fileType: leaf.substring(leaf.lastIndexOf('.') + 1).toLowerCase(), source: 'Documenten' },
            ORIGIN
          );
          try {
            const url = new URL(links.browserUrl);
            if (decodeURIComponent(url.pathname) !== fileRef) problems.push(`${f}: wijst naar ${url.pathname}`);
          } catch {
            problems.push(`${f}: ongeldige URL ${links.browserUrl}`);
          }
        }
      }
      (web.kids ?? []).forEach(walk);
    };
    vakken.forEach(walk);
    expect(problems).toEqual([]);
  });

  test('subsites van elk vak en domein komen overeen met de dump', async () => {
    const problems: string[] = [];
    const walk = async (web: IMockWeb, depth: number): Promise<void> => {
      if (depth >= 3) return;
      const got = (await getSubwebs(mockContext(mock, web.u), ORIGIN + toServerRelative(web.u))).map(w => w.serverRelativeUrl);
      const expected = (web.kids ?? []).map(k => toServerRelative(k.u));
      if (JSON.stringify([...got].sort()) !== JSON.stringify([...expected].sort())) problems.push(web.u);
      for (const kid of web.kids ?? []) await walk(kid, depth + 1);
    };
    for (const vak of vakken) await walk(vak, 1);
    expect(problems).toEqual([]);
  }, 120000);
});
