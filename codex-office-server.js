'use strict';

const http = require('node:http');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { randomBytes, timingSafeEqual } = require('node:crypto');
const { createOfficeWork, WorkError } = require('./office-work');
const { readCodexBarUsage } = require('./office-usage');
const { createThreadTitles } = require('./office-thread-titles');
const { createCodexCollector } = require('./codex-activity');

function startCodexOffice() {
  const port = Number(process.env.PORT || 4778);
  const codexHome = process.env.CODEX_HOME || path.join(os.homedir(), '.codex');
  const root = process.env.CODEX_SESSIONS_DIR || path.join(codexHome, 'sessions');
  const titles = createThreadTitles(path.dirname(root));
  const work = createOfficeWork({
    home: process.env.CODEX_OFFICE_HOME || path.join(codexHome, 'office'),
    executable: process.env.CODEX_OFFICE_CODEX_BIN || 'codex',
    threadTitle: titles.get,
  });
  const token = randomBytes(32).toString('hex');
  const collect = createCodexCollector(root, { syncActiveThreads: work.syncActiveThreads, selectProject: work.selectProject, threadTitle: titles.get });
  const html = fs.readFileSync(path.join(__dirname, 'office.html'), 'utf8')
    .replaceAll(/^<link [^\n]*https:\/\/fonts\.googleapis\.com[^\n]*>\n/gm, '')
    .replace('</head>', '<link rel="stylesheet" href="/codex-office.css">\n</head>')
    .replace('</head>', `<meta name="office-control-token" content="${token}">\n</head>`)
    .replace('<body>', '<body data-codex-office>')
    .replace('</body>', '<script src="/codex-office.js"></script>\n<script src="/vendor/markdown-it.min.js"></script>\n<script src="/office-work-ui.js"></script>\n</body>');
  const assets = new Map([
    ['/', ['text/html', html]],
    ['/index.html', ['text/html', html]],
    ['/codex-office.js', ['text/javascript', fs.readFileSync(path.join(__dirname, 'codex-office.js'))]],
    ['/vendor/markdown-it.min.js', ['text/javascript', fs.readFileSync(path.join(__dirname, 'vendor', 'markdown-it.min.js'))]],
    ['/office-work-ui.js', ['text/javascript', fs.readFileSync(path.join(__dirname, 'office-work-ui.js'))]],
    ['/codex-office.css', ['text/css', fs.readFileSync(path.join(__dirname, 'codex-office.css'))]],
  ]);
  const clients = new Set();
  let state = { collector: 'starting', tasks: [], usage: { status: 'loading' } };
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

  function json(res, status, data) {
    res.writeHead(status, { ...headers, 'Content-Type': 'application/json; charset=utf-8' }).end(JSON.stringify(data));
  }

  async function handleControl(req, res, url, host) {
    const provided = req.headers['x-office-control'];
    if (typeof provided !== 'string' || !/^[0-9a-f]{64}$/.test(provided) ||
        !timingSafeEqual(Buffer.from(provided), Buffer.from(token)) ||
        (req.headers.origin && req.headers.origin !== `http://${host}`) ||
        (req.headers['sec-fetch-site'] && req.headers['sec-fetch-site'] !== 'same-origin')) {
      json(res, 403, { message: '이 Mac의 사무실 페이지에서만 이용할 수 있어요.' });
      return;
    }
    if (url === '/office-control/state' && req.method === 'GET') {
      json(res, 200, work.snapshot());
      return;
    }
    if (url !== '/office-control/action' || req.method !== 'POST' || req.headers.origin !== `http://${host}` ||
        req.headers['content-type'] !== 'application/json') {
      json(res, 405, { message: '지원하지 않는 요청이에요.' });
      return;
    }
    try {
      const chunks = [];
      let size = 0;
      for await (const chunk of req) {
        size += chunk.length;
        if (size > 128 * 1024) {
          json(res, 413, { message: '입력 내용이 너무 길어요.' });
          return;
        }
        chunks.push(chunk);
      }
      const data = JSON.parse(Buffer.concat(chunks).toString('utf8'));
      json(res, 200, await work.action(data));
    } catch (error) {
      if (error instanceof WorkError) json(res, error.status, { message: error.message });
      else if (error instanceof SyntaxError) json(res, 400, { message: '요청 형식을 확인해 주세요.' });
      else json(res, 503, { message: 'Codex가 요청을 처리하지 못했어요. 작업 상태를 확인해 주세요.' });
    }
  }

  const server = http.createServer((req, res) => {
    const address = server.address();
    const host = req.headers.host;
    if (![`127.0.0.1:${address.port}`, `localhost:${address.port}`].includes(host)) {
      res.writeHead(403, headers).end();
      return;
    }
    const url = req.url.split('?')[0];
    if (url.startsWith('/office-control/')) {
      void handleControl(req, res, url, host);
      return;
    }
    if (req.method !== 'GET') {
      res.writeHead(405, { ...headers, Allow: 'GET' }).end();
      return;
    }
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
      await titles.refresh();
    } catch (error) {
      console.error('Codex 채팅 제목을 읽지 못했어요.', error.code || error.name);
    }
    try {
      const tasks = await collect();
      state = { ...state, collector: 'ready', tasks };
    } catch (error) {
      state = { ...state, collector: 'unavailable' };
      if (frame !== pack(state)) console.error('Codex 기록을 읽지 못했어요.', error.code || error.name);
    }
    publish();
    setTimeout(scan, 2000);
  }

  function publish() {
    const updated = pack(state);
    if (frame !== updated) {
      frame = updated;
      send(frame);
    }
  }

  async function refreshUsage() {
    try {
      const usage = await readCodexBarUsage(process.env.CODEX_OFFICE_CODEXBAR_BIN);
      state = { ...state, usage };
    } catch (error) {
      const status = error.code === 'ENOENT' ? 'missing' : 'unavailable';
      state = { ...state, usage: { status } };
    }
    publish();
    setTimeout(refreshUsage, 5 * 60 * 1000);
  }

  for (const signal of ['SIGINT', 'SIGTERM']) {
    process.once(signal, () => {
      work.stop();
      titles.close();
      process.exit(0);
    });
  }

  server.on('error', error => {
    console.error(error.code === 'EADDRINUSE'
      ? `포트 ${port}이 이미 사용 중이에요. 기존 AI 사무실을 확인해 주세요.`
      : `AI 사무실을 시작하지 못했어요. (${error.code || error.name})`);
    process.exitCode = 1;
  });
  server.listen(port, '127.0.0.1', () => {
    console.log(`Codex AI 사무실을 열었어요. http://127.0.0.1:${server.address().port}`);
    void titles.prepareFallback().catch(error => console.error('Codex 제목 저장소를 열지 못했어요.', error.code || error.name)).finally(scan);
    void refreshUsage();
    setInterval(() => send(': ping\n\n'), 15000);
  });
}

module.exports = { startCodexOffice };
