'use strict';

const fs = require('node:fs');
const path = require('node:path');
const { createHash, randomUUID } = require('node:crypto');
const { openAppServer } = require('./office-app-server');

const MAX_PROMPT = 20000;
const MAX_ANSWER = 4000;

class WorkError extends Error {
  constructor(message, status = 400) {
    super(message);
    this.status = status;
  }
}

function readJson(file, fallback) {
  try {
    return JSON.parse(fs.readFileSync(file, 'utf8'));
  } catch (error) {
    if (error.code === 'ENOENT') return fallback;
    throw error;
  }
}

function projectId(cwd) {
  return createHash('sha256').update(cwd).digest('hex').slice(0, 20);
}

function capturePermissions(value) {
  if (!value || Object.keys(value).some(key => !['network', 'fileSystem'].includes(key))) return null;
  const { network, fileSystem } = value;
  if (network && (network.enabled !== true || Object.keys(network).length !== 1)) return null;
  if (fileSystem && Object.keys(fileSystem).some(key => !['entries', 'globScanMaxDepth', 'read', 'write'].includes(key))) return null;
  return network || fileSystem ? value : null;
}

function requestView(method, params, items) {
  const item = items.get(params.itemId);
  const reason = typeof params.reason === 'string' ? params.reason : '';
  switch (method) {
    case 'item/tool/requestUserInput':
      if (!Array.isArray(params.questions) || !params.questions.length) break;
      return {
        kind: 'question', questions: params.questions.map(question => ({
          id: question.id, question: question.question, header: question.header,
          secret: Boolean(question.isSecret),
          freeText: Boolean(question.isOther || !question.options?.length),
          choices: (question.options || []).map(({ label, description }) => ({ label, description })),
        })),
      };
    case 'item/commandExecution/requestApproval': {
      const decisions = Array.isArray(params.availableDecisions) ? params.availableDecisions : ['accept', 'decline'];
      const network = params.networkApprovalContext;
      const target = network ? [network.protocol, network.host].filter(Boolean).join(' · ') : params.command || item?.command;
      if (!target || (params.additionalPermissions && !capturePermissions(params.additionalPermissions))) break;
      const details = [target];
      if (!network && (params.cwd || item?.cwd)) details.push(params.cwd || item.cwd);
      if (params.additionalPermissions) details.push(JSON.stringify(params.additionalPermissions, null, 2));
      return { kind: 'approval', title: network ? '네트워크 접근' : '명령 실행', reason, details,
        allow: decisions.includes('accept'), deny: decisions.includes('decline') };
    }
    case 'item/fileChange/requestApproval': {
      const details = item?.changes?.map(change => change.path).filter(Boolean) || [];
      if (params.grantRoot) details.push(params.grantRoot);
      if (details.length) return { kind: 'approval', title: '파일 변경', reason, details, allow: true, deny: true };
      break;
    }
    case 'item/permissions/requestApproval': {
      const permissions = capturePermissions(params.permissions);
      if (permissions) return { kind: 'approval', title: '권한 요청', reason,
        details: [params.cwd, JSON.stringify(permissions, null, 2)].filter(Boolean), allow: true, deny: true };
      break;
    }
  }
  return { kind: 'unsupported', title: '사무실에서 처리할 수 없는 요청', method };
}

function makeDecision(request, data) {
  if (request.view.kind === 'question') {
    if (!data.answers || typeof data.answers !== 'object') throw new WorkError('질문에 답해 주세요.');
    return { answers: Object.fromEntries(request.view.questions.map(question => {
      const answer = Object.hasOwn(data.answers, question.id) ? data.answers[question.id] : null;
      if (typeof answer !== 'string' || !answer.trim() || answer.length > MAX_ANSWER ||
          (!question.freeText && !question.choices.some(option => option.label === answer))) {
        throw new WorkError('질문마다 유효한 답을 입력해 주세요.');
      }
      return [question.id, { answers: [answer] }];
    })) };
  }
  if (request.view.kind !== 'approval') throw new WorkError('이 요청은 작업 화면에서 처리할 수 없어요.', 409);
  const allow = data.decision === 'accept' && request.view.allow;
  const deny = data.decision === 'decline' && request.view.deny;
  if (!allow && !deny) throw new WorkError('사용할 수 없는 승인 동작이에요.', 409);
  if (request.method === 'item/permissions/requestApproval') {
    return { permissions: allow ? request.params.permissions : {}, scope: 'turn' };
  }
  return { decision: data.decision };
}

function createOfficeWork({ home, executable, threadTitle = () => undefined }) {
  const stores = path.join(home, 'threads.json');
  const config = path.join(home, 'projects.json');
  const projects = new Map();
  const jobs = new Map();
  const requests = new Map();
  const submissions = new Map();
  const items = new Map();
  let app;
  let connection = 'offline';
  let init;
  let setupMessage;
  let activeThreads;

  function syncActiveThreads(ids) {
    activeThreads = ids;
    for (const id of ids) {
      const job = jobs.get(id);
      if (job) job.appearedOnDisk = true;
    }
  }

  function isVisible(job) {
    return Boolean(job && (!activeThreads || activeThreads.has(job.id) ||
      (!job.appearedOnDisk && job.firstTurnGraceUntil > Date.now())));
  }

  try {
    const paths = readJson(config, []);
    for (const folder of paths) {
      if (typeof folder !== 'string' || !path.isAbsolute(folder)) continue;
      const cwd = fs.realpathSync(folder);
      if (fs.statSync(cwd).isDirectory()) projects.set(projectId(cwd), { id: projectId(cwd), name: path.basename(cwd), cwd, registeredPath: path.resolve(folder) });
    }
    for (const saved of readJson(stores, [])) {
      if (typeof saved.id === 'string' && projects.has(saved.projectId)) {
        jobs.set(saved.id, { ...saved, status: 'saved', messages: [], loaded: false, turn: null });
      }
    }
  } catch (error) {
    setupMessage = '프로젝트 설정이나 저장된 작업을 읽지 못했어요.';
    console.error('AI 사무실 설정 오류:', error.code || error.name);
  }

  const projectDirectories = [...projects.values()].sort((a, b) => b.cwd.length - a.cwd.length);
  function selectProject(cwd) {
    if (!cwd) return undefined;
    const project = projectDirectories.find(item => [item.cwd, item.registeredPath].some(directory => {
      const relative = path.relative(directory, cwd);
      return relative !== '..' && !relative.startsWith('..' + path.sep) && !path.isAbsolute(relative);
    }));
    return project && { id: project.id, name: project.name };
  }

  function persist() {
    fs.mkdirSync(home, { recursive: true, mode: 0o700 });
    const temporary = path.join(home, `threads-${randomUUID()}.tmp`);
    const data = [...jobs.values()].map(({ id, projectId: project, updatedAt }) => ({ id, projectId: project, updatedAt }));
    fs.writeFileSync(temporary, JSON.stringify(data), { mode: 0o600, flag: 'wx' });
    fs.renameSync(temporary, stores);
  }

  function snapshot() {
    return {
      connection, setupMessage, projects: [...projects.values()].map(({ id, name }) => ({ id, name })),
      jobs: [...jobs.values()].filter(isVisible).sort((a, b) => b.updatedAt - a.updatedAt).map(({ id, projectId, status, messages, updatedAt, waitingForApproval }) =>
        ({ id, projectId, status, messages, updatedAt, waitingForApproval: Boolean(waitingForApproval), title: threadTitle(id) })),
      requests: [...requests].filter(([, entry]) => isVisible(jobs.get(entry.params.threadId))).map(([id, entry]) => ({ ...entry.view, id, threadId: entry.params.threadId, sending: entry.sending })),
    };
  }

  function dropRequests(job, turn) {
    for (const [id, request] of requests) {
      if (request.params.threadId === job.id && request.params.turnId === turn) requests.delete(id);
    }
    for (const [id, entry] of items) {
      if (entry.threadId === job.id && entry.turnId === turn) items.delete(id);
    }
  }

  function receive(packet) {
    const p = packet.params || {};
    if (packet.method === 'serverRequest/resolved') {
      for (const [id, request] of requests) {
        if (request.wireId === p.requestId && request.params.threadId === p.threadId) requests.delete(id);
      }
      return;
    }
    const job = jobs.get(p.threadId);
    if (!job) return;
    if (packet.method === 'thread/status/changed') {
      job.waitingForApproval = p.status?.type === 'active' && p.status.activeFlags?.includes('waitingOnApproval');
      return;
    }
    if ('id' in packet) {
      if (!job.turn || (p.turnId && job.turn !== p.turnId)) return;
      p.turnId ??= job.turn;
      for (const entry of requests.values()) if (entry.wireId === packet.id) return;
      requests.set(randomUUID(), {
        wireId: packet.id, params: p, method: packet.method, view: requestView(packet.method, p, items), sending: false,
      });
      return;
    }
    if (packet.method === 'turn/started' && p.turn?.id) {
      job.status = 'working';
      job.turn = p.turn.id;
      job.updatedAt = Date.now();
      return;
    }
    const turn = p.turnId || p.turn?.id;
    if (!turn || turn !== job.turn) return;
    if (packet.method === 'turn/completed') {
      dropRequests(job, turn);
      job.status = { completed: 'completed', interrupted: 'interrupted', failed: 'failed' }[p.turn.status] || 'failed';
      job.turn = null;
      job.waitingForApproval = false;
    } else if (packet.method === 'item/started' && ['fileChange', 'commandExecution'].includes(p.item?.type)) {
      items.set(p.item.id, { ...p.item, threadId: p.threadId, turnId: turn });
    } else if (packet.method === 'item/agentMessage/delta' && typeof p.delta === 'string') {
      const previous = job.messages.find(message => message.id === p.itemId);
      if (previous) previous.text += p.delta;
      else job.messages.push({ id: p.itemId, role: 'assistant', text: p.delta });
    } else if (packet.method === 'item/completed' && p.item?.type === 'agentMessage' && typeof p.item.text === 'string') {
      const previous = job.messages.find(message => message.id === p.item.id);
      if (previous) previous.text = p.item.text;
      else job.messages.push({ id: p.item.id, role: 'assistant', text: p.item.text });
    } else return;
    job.updatedAt = Date.now();
  }

  async function connect() {
    if (connection === 'ready') return app;
    if (init) return init;
    connection = 'starting';
    const client = openAppServer(executable, receive, () => {
      connection = 'offline';
      requests.clear();
      items.clear();
      for (const job of jobs.values()) {
        if (job.turn || ['starting', 'working', 'stopping'].includes(job.status)) job.status = 'disconnected';
        job.turn = null;
        job.waitingForApproval = false;
        job.resumed = false;
      }
    });
    app = client;
    init = (async () => {
      try {
        await client.call('initialize', { clientInfo: { name: 'cxr542_office', title: 'Codex AI 사무실', version: '1.0.0' },
          capabilities: { experimentalApi: true } });
        client.send({ method: 'initialized' });
        connection = 'ready';
        return client;
      } catch (error) {
        client.stop();
        throw error;
      } finally {
        init = null;
      }
    })();
    return init;
  }

  async function load(job) {
    const client = await connect();
    if (!job.loaded || job.status === 'disconnected') {
      const history = await client.call('thread/turns/list', { threadId: job.id, limit: 30, itemsView: 'full', sortDirection: 'desc' });
      const turns = history.data || [];
      job.messages = [...turns].reverse().flatMap(turn => (turn.items || []).flatMap(item => {
        if (item.type === 'agentMessage') return [{ id: item.id, role: 'assistant', text: item.text }];
        if (item.type !== 'userMessage') return [];
        return [{ id: item.id, role: 'user', text: item.content.filter(value => value.type === 'text').map(value => value.text).join('\n') }];
      }));
      if (job.status === 'saved' || job.status === 'disconnected') {
        job.status = { completed: 'completed', failed: 'failed', interrupted: 'interrupted' }[turns[0]?.status] || 'disconnected';
      }
      job.loaded = true;
    }
  }

  async function startTurn(job, prompt, client) {
    if (['starting', 'working', 'stopping'].includes(job.status)) throw new WorkError('이 작업은 아직 실행 중이에요.', 409);
    job.status = 'starting';
    job.updatedAt = Date.now();
    job.messages.push({ id: randomUUID(), role: 'user', text: prompt });
    try {
      if (!job.resumed) {
        await client.call('thread/resume', { threadId: job.id, excludeTurns: true });
        job.resumed = true;
      }
      await client.call('turn/start', { threadId: job.id, input: [{ type: 'text', text: prompt }] });
    } catch (error) {
      if (job.status !== 'disconnected') job.status = 'failed';
      throw error;
    }
  }

  async function apply(data) {
    const stored = jobs.get(data.threadId);
    const job = isVisible(stored) ? stored : undefined;
    if (data.action === 'respond') {
      const request = requests.get(data.requestId);
      if (!request || request.sending || connection !== 'ready' || job?.id !== request.params.threadId ||
          job.turn !== request.params.turnId) throw new WorkError('이미 처리되었거나 종료된 요청이에요.', 409);
      const result = makeDecision(request, data);
      request.sending = true;
      app.send({ id: request.wireId, result });
      return { id: job.id };
    }
    if (data.action === 'interrupt') {
      if (!job?.turn || connection !== 'ready' || job.status === 'stopping') throw new WorkError('중단할 실행이 없어요.', 409);
      job.status = 'stopping';
      try {
        await app.call('turn/interrupt', { threadId: job.id, turnId: job.turn });
      } catch (error) {
        if (job.status === 'stopping') job.status = 'working';
        throw error;
      }
      return { id: job.id };
    }
    if (data.action === 'open') {
      if (!job) throw new WorkError('이 사무실에 등록된 작업이 아니에요.', 404);
      await load(job);
      return { id: job.id };
    }
    if (!['start', 'followup'].includes(data.action)) throw new WorkError('지원하지 않는 동작이에요.');
    if (typeof data.prompt !== 'string' || !data.prompt.trim() || data.prompt.length > MAX_PROMPT) throw new WorkError('작업 내용을 입력해 주세요.');
    if (data.action === 'followup' && !job) throw new WorkError('이 사무실에 등록된 작업이 아니에요.', 404);
    if (job && data.action === 'followup') {
      await load(job);
      const client = await connect();
      if (!isVisible(job)) throw new WorkError('Codex에서 이 채팅을 보관하거나 삭제했어요.', 409);
      await startTurn(job, data.prompt, client);
      return { id: job.id };
    }
    const project = projects.get(data.projectId);
    if (!project) throw new WorkError('등록된 프로젝트를 선택해 주세요.');
    const client = await connect();
    const { thread } = await client.call('thread/start', { cwd: project.cwd });
    const created = {
      id: thread.id, projectId: project.id, status: 'saved', messages: [], loaded: true,
      resumed: true, turn: null, updatedAt: Date.now(), firstTurnGraceUntil: Date.now() + 30_000,
    };
    jobs.set(created.id, created);
    try {
      persist();
    } catch (error) {
      jobs.delete(created.id);
      throw error;
    }
    await startTurn(created, data.prompt, client);
    return { id: created.id };
  }

  function action(data) {
    if (!data || typeof data.key !== 'string' || !/^[a-f\d-]{36}$/i.test(data.key)) throw new WorkError('요청 식별자가 필요해요.');
    if (data.action !== 'start' && data.action !== 'followup') return apply(data);
    if (submissions.has(data.key)) return submissions.get(data.key);
    const result = apply(data);
    submissions.set(data.key, result);
    result.then(prune, prune);
    function prune() {
      setTimeout(() => submissions.delete(data.key), 10 * 60_000).unref();
    }
    return result;
  }
  return { snapshot, action, syncActiveThreads, selectProject, stop: () => app?.stop() };
}

module.exports = { createOfficeWork, WorkError };
