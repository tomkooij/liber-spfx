/**
 * Bundelt mock/entry.js met webpack en serveert de mock-Liber op http://127.0.0.1:8765 (alleen lokaal).
 * Vereist een gecompileerde lib/ (npm run mock doet eerst `heft build`).
 * De echte dump (../liber-data.json en ../liber-paginas.json, naast de repo) wordt gebruikt als die er is;
 * die bestanden staan bewust niet in de repo. Met MOCK_FIXTURE=1 altijd de kleine fixture uit de tests.
 */
const fs = require('fs');
const http = require('http');
const path = require('path');
const webpack = require('webpack');

const ROOT = path.resolve(__dirname, '..');
const OUT = path.join(ROOT, 'temp', 'mock');
const PORT = Number(process.env.PORT) || 8765;

const STYLE_SHIM = path.join(OUT, 'styles-shim.js');
fs.mkdirSync(OUT, { recursive: true });
// De componenten gebruiken alleen styles.liber; de rest van de stylesheet is :global.
fs.writeFileSync(STYLE_SHIM, "export default { liber: 'liber' };\n");
const css = fs.readFileSync(path.join(ROOT, 'lib', 'common', 'Liber.module.scss.css'), 'utf-8').replace(/:global /g, '');
fs.writeFileSync(path.join(OUT, 'liber.css'), css);

const config = {
  mode: 'development',
  devtool: false,
  entry: path.join(__dirname, 'entry.js'),
  output: { path: OUT, filename: 'bundle.js' },
  resolve: {
    alias: {
      // Zelfde stand-ins als in Jest (config/jest.config.json)
      '@microsoft/sp-http$': path.join(ROOT, 'lib', 'test', 'stubs', 'spHttp.js'),
      '@microsoft/sp-page-context$': path.join(ROOT, 'lib', 'test', 'stubs', 'spPageContext.js')
    }
  },
  plugins: [
    new webpack.NormalModuleReplacementPlugin(/Liber\.module\.scss$/, STYLE_SHIM)
  ]
};

const USE_DUMP = !process.env.MOCK_FIXTURE;
const FILES = {
  '/': path.join(__dirname, 'index.html'),
  '/index.html': path.join(__dirname, 'index.html'),
  '/bundle.js': path.join(OUT, 'bundle.js'),
  '/liber.css': path.join(OUT, 'liber.css'),
  '/masterpage.css': path.join(__dirname, 'masterpage.css'),
  ...(USE_DUMP && {
    '/liber-data.json': path.join(ROOT, '..', 'liber-data.json'),
    '/liber-paginas.json': path.join(ROOT, '..', 'liber-paginas.json')
  })
};
const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.json': 'application/json' };

webpack(config, (err, stats) => {
  if (err || stats.hasErrors()) {
    console.error(err || stats.toString({ all: false, errors: true }));
    process.exit(1);
  }
  const dump = FILES['/liber-data.json'] && fs.existsSync(FILES['/liber-data.json']) ? 'echte dump (../liber-data.json)' : 'fixture liberMini';
  http
    .createServer((req, res) => {
      const file = FILES[new URL(req.url, 'http://x').pathname];
      if (!file || !fs.existsSync(file)) {
        res.writeHead(404).end();
        return;
      }
      res.writeHead(200, { 'Content-Type': `${TYPES[path.extname(file)]}; charset=utf-8`, 'Cache-Control': 'no-store' });
      fs.createReadStream(file).pipe(res);
    })
    .listen(PORT, '127.0.0.1', () => {
      console.log(`Mock-Liber met ${dump}: http://127.0.0.1:${PORT}/`);
    });
});
