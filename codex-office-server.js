'use strict';

const http = require('node:http');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { createCodexCollector } = require('./codex-activity');

function startCodexOffice() {
  const port = Number(process.env.PORT || 4778);
  const root = process.env.CODEX_SESSIONS_DIR || path.join(process.env.CODEX_HOME || path.join(os.homedir(), '.codex'), 'sessions');
  const collect = createCodexCollector(root);
  const html = fs.readFileSync(path.join(__dirname, 'office.html'), 'utf8')
    .replaceAll(/^<link [^\n]*https:\/\/fonts\.googleapis\.com[^\n]*>\n/gm, '')
    .replace('</head>', '<link rel="stylesheet" href="/codex-office.css">\n</head>')
    .replace('<body>', '<body data-codex-office>')
    .replace('</body>', '<script src="/codex-office.js"></script>\n</body>');
  const assets = new Map([
    ['/', ['text/html', html]],
    ['/index.html', ['text/html', html]],
    ['/codex-office.js', ['text/javascript', fs.readFileSync(path.join(__dirname, 'codex-office.js'))]],
    ['/codex-office.css', ['text/css', fs.readFileSync(path.join(__dirname, 'codex-office.css'))]],
  ]);
  const clients = new Set();
  let state = { collector: 'starting', tasks: [] };
  let frame;
  const pack = snapshot => `event: snapshot\ndata: ${JSON.stringify(snapshot)}\n\n`;
  const headers = {
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
    'Referrer-Policy': 'no-referrer',
    'Content-Security-Policy': "default-src 'none'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; form-action 'none'",
  };

  function send(message) {
    for (const client of clients) {
      if (client.writableNeedDrain) client.destroy();
      else client.write(message);
    }
  }

  const server = http.createServer((req, res) => {
    const address = server.address();
    const host = req.headers.host;
    if (![`127.0.0.1:${address.port}`, `localhost:${address.port}`].includes(host)) {
      res.writeHead(403, headers).end();
      return;
    }
    if (req.method !== 'GET') {
      res.writeHead(405, { ...headers, Allow: 'GET' }).end();
      return;
    }
    const url = req.url.split('?')[0];
    if (url === '/events') {
      if ((req.headers.origin && req.headers.origin !== `http://${host}`) ||
          ['cross-site', 'same-site'].includes(req.headers['sec-fetch-site'])) {
        res.writeHead(403, headers).end();
        return;
      }
      res.writeHead(200, { ...headers, 'Content-Type': 'text/event-stream; charset=utf-8' });
      res.write(`retry: 2000\n\n${frame || pack(state)}`);
      clients.add(res);
      res.on('close', () => clients.delete(res));
      return;
    }
    const asset = assets.get(url);
    if (!asset) {
      res.writeHead(404, headers).end();
      return;
    }
    res.writeHead(200, { ...headers, 'Content-Type': `${asset[0]}; charset=utf-8` }).end(asset[1]);
  });

  async function scan() {
    try {
      state = { collector: 'ready', tasks: await collect() };
    } catch (error) {
      state = { ...state, collector: 'unavailable' };
      if (frame !== pack(state)) console.error('Codex 기록을 읽지 못했어요.', error.code || error.name);
    }
    const updated = pack(state);
    if (frame !== updated) {
      frame = updated;
      send(frame);
    }
    setTimeout(scan, 2000);
  }

  server.on('error', error => {
    console.error(error.code === 'EADDRINUSE'
      ? `포트 ${port}이 이미 사용 중이에요. 기존 AI 사무실을 확인해 주세요.`
      : `AI 사무실을 시작하지 못했어요. (${error.code || error.name})`);
    process.exitCode = 1;
  });
  server.listen(port, '127.0.0.1', () => {
    console.log(`Codex AI 사무실을 열었어요. http://127.0.0.1:${server.address().port}`);
    scan();
    setInterval(() => send(': ping\n\n'), 15000);
  });
}

module.exports = { startCodexOffice };
