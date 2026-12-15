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
const NAMES = 'liber-mock-names';
let showNames = !!sessionStorage.getItem(NAMES);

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
  // Vertraging per verzoek; ?delay=1000 doet zo traag als SharePoint (laat bv. het effect van de cache zien)
  mock.delayMs = Number(new URLSearchParams(location.search).get('delay')) || 120;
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
    // Volledige SharePoint-links én paden zonder host ("/sites/liber/Engels", zoals "Alle vakken" ze maakt)
    const sameHostPath = url.origin === location.origin && url.pathname.toLowerCase().startsWith(SITE);
    if (url.origin !== ORIGIN && !sameHostPath) return;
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
        i < parts.length - 1 ? h('span', { key: p + '>', className: 'chev' }, '›') : null
      );
    }
    const kids = (web.kids || []).map(k =>
      h('option', { key: k.u, value: k.u }, k.t)
    );

    // Zelfde webonderdelen en instellingen als scripts/liber-webparts.json per niveau plaatst,
    // in de opbouw van de echte Introductiepagina.aspx (wikipagina, layoutsTable).
    const wp = (name, el) => h('div', { key: name, className: 'wpcell' }, showNames ? h('div', { className: 'zlabel' }, name) : null, el);
    const subsites = mode => wp(`Liber – Domeinen / Modules (${mode})`,
      h(LiberSubsites, { context: ctx, mode, showStudyGuides: true, showSiteMap: true }));
    const files = category => wp(`Liber – ${category}`,
      h(LiberModuleFiles, { context: ctx, category, includePages: true, showSource: false }));
    let rows;
    if (depth === 0) {
      // Root: drie kolommen van 33% (Mijn modules | Mijn vakken | Alle vakken)
      rows = [[
        wp('Liber – Mijn modules', h(LiberFollowed, { context: ctx, kind: 'Modules', title: 'Mijn modules' })),
        wp('Liber – Mijn vakken', h(LiberFollowed, { context: ctx, kind: 'Vakken', title: 'Mijn vakken' })),
        wp('Liber – Alle vakken', h(LiberAllCourses, { context: ctx, title: 'Alle vakken', exclude: ['Zoeken'] }))
      ].map(el => [el])];
    } else if (depth === 1) {
      rows = [[[subsites('Domeinen')]]];
    } else if (depth === 2) {
      rows = [[[subsites('Modules')]]];
    } else {
      // Module: één kolom; Editor Tools bovenaan (onzichtbaar zonder rechten), Links onder de tabel
      rows = [[[
        wp('Liber – Editor Tools', h(LiberEditorTools, { context: ctx })),
        files('Compendium'),
        files('Opdrachten'),
        files('Toetsen'),
        wp('Liber – Links', h(LiberLinks, { context: ctx }))
      ]]];
    }
    const width = rows[0].length === 3 ? '33%' : '100%';

    root.render(
      h('div', { key },
        // Testbalk op de plek van de Microsoft 365-balk
        h('div', { className: 'bar' },
          h('div', null,
            h('b', null, `Mock-Liber · ${level}`), '  Rol: ',
            h('select', { value: role, onChange: e => setHash(path, e.target.value) },
              ['leerling', 'docent', 'beheerder'].map(r => h('option', { key: r, value: r }, r))),
            kids.length ? h('span', null, '  Naar: ',
              h('select', { value: '', onChange: e => setHash(e.target.value, role) },
                [h('option', { key: '', value: '' }, `— ${kids.length} subsites —`), ...kids])) : null),
          h('div', null,
            h('label', null, h('input', { type: 'checkbox', checked: showNames, onChange: e => { showNames = e.target.checked; sessionStorage.setItem(NAMES, showNames ? '1' : ''); render(); } }), ' namen webonderdelen'),
            '  ',
            h('span', { className: 'src' }, state.source),
            '  ',
            h('button', { onClick: () => { sessionStorage.removeItem(STORE); location.reload(); } }, 'Mock herstellen'))
        ),
        // Na te doen kop van de Liber-masterpagina
        h('div', { className: 'ribbon' }, h('span', null, 'BLADEREN'), h('span', null, 'PAGINA')),
        h('div', { className: 'titlearea' },
          h('div', null,
            h('div', { className: 'pagetitle' }, h('span', { className: 'burger' }, '☰'), web.t),
            h('div', { className: 'crumbs' }, crumbs)),
          h('div', { className: 'helplinks' }, h('div', null, '? Help'), h('div', null, '▭ Feedback'), h('div', null, '⌕ Zoeken')),
          h('div', { className: 'logo' }, 'LIBER', h('small', null, 'COORNHERT'))
        ),
        h('div', { id: 'contentBox', className: 'ms-rtestate-field' },
          h('table', { id: 'layoutsTable' }, h('tbody', null,
            rows.map((row, i) => h('tr', { key: i },
              row.map((cell, j) => h('td', { key: j, style: { width, padding: width === '33%' ? 1 : 0 } },
                h('div', { className: 'ms-rte-layoutszone-inner' }, cell)))))
          ))
        )
      )
    );
  }

  window.addEventListener('hashchange', render);
  if (!location.hash) setHash('~', 'leerling');
  render();
})();
