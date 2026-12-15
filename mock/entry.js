/**
 * Mock-Liber in de browser: de echte webonderdelen (gecompileerd in lib/) tegen de nep-SPHttpClient
 * uit src/test/mockLiber.ts. Er gaat niets naar SharePoint. Starten met `npm run mock`, zie README.
 */
import * as React from 'react';
import { createRoot } from 'react-dom/client';
import { MockLiber, mockContext, ORIGIN, SITE } from '../lib/test/mockLiber.js';
import LiberLinks from '../lib/webparts/liberLinks/LiberLinks.js';
import LiberEditorTools from '../lib/webparts/liberEditorTools/LiberEditorTools.js';
import LiberModuleFiles from '../lib/webparts/liberModuleFiles/components/LiberModuleFiles.js';
import LiberSubsites from '../lib/webparts/liberSubsites/components/LiberSubsites.js';
import LiberFollowed from '../lib/webparts/liberFollowed/components/LiberFollowed.js';
import LiberAllCourses from '../lib/webparts/liberAllCourses/components/LiberAllCourses.js';
import { LIBER_MINI } from '../lib/test/fixtures/liberMini.js';

const h = React.createElement;
const STORE = 'liber-mock-state';

async function loadVakken() {
  const saved = sessionStorage.getItem(STORE);
  if (saved) return JSON.parse(saved);
  // De echte dump (../liber-data.json naast de repo) als die er is, anders de kleine fixture uit de tests.
  const [data, pag] = await Promise.all([fetch('liber-data.json'), fetch('liber-paginas.json')]);
  if (!data.ok) return { vakken: JSON.parse(JSON.stringify(LIBER_MINI)), followed: null, source: 'fixture liberMini' };
  const vakken = await data.json();
  const paginas = pag.ok ? await pag.json() : {};
  const walk = web => {
    const pages = paginas[web.u];
    if (pages && pages.length) (web.libs = web.libs || []).push({ t: 'Paginas', files: pages.map(p => p[0]) });
    for (const l of web.links || []) {
      if (l.t === null) delete l.t;
      if (l.c === null) delete l.c;
    }
    (web.kids || []).forEach(walk);
  };
  vakken.forEach(walk);
  return { vakken, followed: null, source: 'dump liber-data.json' };
}

function readHash() {
  const p = new URLSearchParams(location.hash.substring(1));
  return { path: p.get('path') || '~', role: p.get('role') || 'leerling' };
}

function setHash(path, role) {
  location.hash = new URLSearchParams({ path, role }).toString();
}

(async () => {
  const state = await loadVakken();
  const mock = new MockLiber(state.vakken);
  mock.delayMs = 120; // laat de laadtoestand even zien
  mock.followed = state.followed || [
    { Name: 'Natuurkunde', Uri: `${ORIGIN}${SITE}/Natuurkunde` },
    { Name: 'Licht', Uri: `${ORIGIN}${SITE}/Natuurkunde/Onderbouw/Licht` }
  ];
  // Mock-wijzigingen (Editor Tools, volgen) bewaren over een reload heen
  window.addEventListener('beforeunload', () => {
    sessionStorage.setItem(STORE, JSON.stringify({ vakken: mock.root.kids, followed: mock.followed, source: state.source }));
  });
  window.__mock = mock;

  // Links naar de echte SharePoint-site omleiden naar deze testpagina
  document.addEventListener('click', e => {
    const a = e.target.closest && e.target.closest('a[href]');
    if (!a) return;
    const url = new URL(a.href, location.href);
    if (url.origin !== ORIGIN) return;
    e.preventDefault();
    let rel = decodeURIComponent(url.pathname).replace(/\/SitePages\/.*$/i, '').replace(/\/$/, '');
    if (mock.find('~' + rel.substring(SITE.length))) {
      setHash('~' + rel.substring(SITE.length), readHash().role);
    } else {
      alert('In de echte Liber opent dit:\n' + url.href);
    }
  });
  const container = document.getElementById('app');
  const root = createRoot(container);

  function render() {
    const { path, role } = readHash();
    const web = mock.find(path);
    if (!web) {
      root.render(h('p', null, `Pad ${path} bestaat niet in de mock.`));
      return;
    }
    const depth = path === '~' ? 0 : path.split('/').length - 1;
    const level = ['Root', 'Vak', 'Domein', 'Module'][depth] || 'Dieper';
    const ctx = mockContext(mock, path, role);
    const key = path + '|' + role + '|' + Date.now();

    // Kruimelpad
    const crumbs = [];
    const parts = path.split('/');
    for (let i = 0; i < parts.length; i++) {
      const p = parts.slice(0, i + 1).join('/');
      const w = mock.find(p);
      crumbs.push(
        h('a', { key: p, href: '#', onClick: e => { e.preventDefault(); setHash(p, role); } }, w ? w.t : p),
        i < parts.length - 1 ? ' › ' : null
      );
    }
    const kids = (web.kids || []).map(k =>
      h('option', { key: k.u, value: k.u }, k.t)
    );

    let parts2;
    if (depth === 0) {
      parts2 = [
        ['LiberFollowed (Vakken)', h(LiberFollowed, { context: ctx, kind: 'Vakken', title: 'Mijn vakken' })],
        ['LiberFollowed (Modules)', h(LiberFollowed, { context: ctx, kind: 'Modules', title: 'Mijn modules' })],
        ['LiberAllCourses', h(LiberAllCourses, { context: ctx, title: 'Alle vakken', exclude: ['Zoeken'] })]
      ];
    } else if (depth === 1 || depth === 2) {
      parts2 = [
        [`LiberSubsites (${depth === 1 ? 'Domeinen' : 'Modules'})`,
          h(LiberSubsites, { context: ctx, mode: depth === 1 ? 'Domeinen' : 'Modules', showStudyGuides: depth === 1, showSiteMap: depth === 1 })],
        ['LiberEditorTools', h(LiberEditorTools, { context: ctx })]
      ];
    } else {
      parts2 = [
        ['LiberModuleFiles (Compendium)', h(LiberModuleFiles, { context: ctx, category: 'Compendium', includePages: true, showSource: false })],
        ['LiberModuleFiles (Opdrachten)', h(LiberModuleFiles, { context: ctx, category: 'Opdrachten', includePages: true, showSource: false })],
        ['LiberModuleFiles (Toetsen)', h(LiberModuleFiles, { context: ctx, category: 'Toetsen', includePages: true, showSource: false })],
        ['LiberLinks', h(LiberLinks, { context: ctx })],
        ['LiberEditorTools', h(LiberEditorTools, { context: ctx })]
      ];
    }

    root.render(
      h('div', { key },
        h('div', { className: 'bar' },
          h('div', null, h('b', null, `${level}: `), crumbs),
          h('div', null,
            'Rol: ',
            h('select', { value: role, onChange: e => setHash(path, e.target.value) },
              ['leerling', 'docent', 'beheerder'].map(r => h('option', { key: r, value: r }, r))),
            kids.length ? h('span', null, '  Naar: ',
              h('select', { value: '', onChange: e => setHash(e.target.value, role) },
                [h('option', { key: '', value: '' }, `— ${kids.length} subsites —`), ...kids])) : null,
            '  ',
            h('span', { className: 'src' }, state.source),
            '  ',
            h('button', { onClick: () => { sessionStorage.removeItem(STORE); location.reload(); } }, 'Mock herstellen')
          )
        ),
        h('div', { className: depth === 3 ? 'grid module' : 'grid' },
          parts2.map(([name, el]) => h('section', { key: name, className: 'zone' }, h('div', { className: 'zlabel' }, name), el))
        )
      )
    );
  }

  window.addEventListener('hashchange', render);
  if (!location.hash) setHash('~', 'leerling');
  render();
})();
