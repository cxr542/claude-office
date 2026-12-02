'use strict';

const statusText = {
  working: '작업 중', approval: '승인 대기', waiting: '내 응답 필요', completed: '완료', aborted: '중단', failed: '실패', unknown: '마지막 활동',
};
const activityText = {
  started: '작업 시작', completed: '작업 완료', aborted: '작업 중단', question: '사용자 응답 요청', answer: '응답 확인',
  edit: '파일 수정', read: '파일 읽기', command: '명령 실행', 'command-failed': '명령 실패',
  web: '웹 검색', tool: '도구 사용', plan: '계획 변경',
};
const activityRoom = { read: 'library', edit: 'dev', command: 'server', 'command-failed': 'server', web: 'web', tool: 'web', plan: 'meeting' };
const localTime = new Intl.DateTimeFormat('ko-KR', {
  month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23',
});
const reduceMotion = matchMedia('(prefers-reduced-motion: reduce)');
let pauseMotion = false;
let tasks = [];
let managedTasks = [];
let registeredProjects = [];
let chosenProject = null;
let chosen = null;
let connection = '연결 중';

function officeNode(tag, text, className) {
  const node = document.createElement(tag);
  if (text) node.textContent = text;
  if (className) node.className = className;
  return node;
}

const title = officeNode('h1', 'Codex AI 사무실', 'codex-office-name');
const projectHeading = officeNode('h2', '프로젝트');
const sessionHeading = officeNode('h2', '세션');
const sessionList = officeNode('ul', '', 'office-sessions');
const journal = $('#alog');
const projectList = officeNode('ul');
projectList.id = 'stack';
$('#stack').replaceWith(projectList);
const currentProject = $('#mproj');
const currentSession = $('#msess');
const motionButton = officeNode('button', '움직임 일시정지', 'office-motion');
const officeStatus = officeNode('p', '연결 중', 'office-connection');
officeStatus.setAttribute('role', 'status');
$('#rail').prepend(title, projectHeading);
projectList.after(sessionHeading, sessionList);
$('#tools').prepend(motionButton);
$('#right').setAttribute('aria-label', '업무 일지');
$('#rail').setAttribute('aria-label', '프로젝트와 세션');
live.replaceWith(officeStatus);
$('#cv').setAttribute('aria-hidden', 'true');
$('#ov').setAttribute('aria-hidden', 'true');
$('#bname').textContent = 'Codex AI 사무실';
document.title = 'Codex AI 사무실';
for (const id of ['sessBtn', 'setupBtn', 'privBtn', 'usage', 'crew', 'ground', 'base', 'roof']) {
  document.getElementById(id).hidden = true;
}
for (const sign of signs) {
  if (sign.id === 'dev') sign.el.querySelector('span').textContent = 'Codex 자리';
}

function compareTasks(a, b) {
  const priority = ['waiting', 'approval'].indexOf(b.status) - ['waiting', 'approval'].indexOf(a.status);
  return priority || b.updatedAt - a.updatedAt || a.id.localeCompare(b.id);
}

function displayTime(at) {
  return at ? localTime.format(at) : '시각 미확인';
}

const taskKey = task => `${task.source}:${task.id}`;

function renderButtons(container, rows, activeKey, onSelect) {
  const existing = new Map(Array.from(container.children, row => [row.dataset.key, row]));
  const focusKey = document.activeElement?.closest('[data-key]')?.dataset.key;
  let previous = null;
  for (const row of rows) {
    let item = existing.get(row.key);
    if (!item) {
      item = officeNode('li');
      item.dataset.key = row.key;
      const button = officeNode('button');
      button.type = 'button';
      const badge = officeNode('span', '', 'office-session-badge');
      badge.hidden = true;
      button.append(officeNode('strong'), badge, officeNode('small'));
      item.append(button);
    }
    existing.delete(row.key);
    const button = item.firstElementChild;
    button.onclick = () => onSelect(row.key);
    if (row.tooltip && button.title !== row.tooltip) button.title = row.tooltip;
    if (button.firstElementChild.textContent !== row.title) button.firstElementChild.textContent = row.title;
    const badge = button.querySelector('.office-session-badge');
    badge.hidden = !row.badge;
    if (badge.textContent !== (row.badge || '')) badge.textContent = row.badge || '';
    if (button.lastElementChild.textContent !== row.detail) button.lastElementChild.textContent = row.detail;
    button.setAttribute('aria-current', row.key === activeKey ? 'true' : 'false');
    item.classList.toggle('needs-answer', row.waiting);
    item.classList.toggle('needs-approval', Boolean(row.badge));
    const next = previous ? previous.nextElementSibling : container.firstElementChild;
    if (next !== item) container.insertBefore(item, next);
    if (row.key === focusKey && !document.activeElement?.closest('[data-key]')) button.focus({ preventScroll: true });
    previous = item;
  }
  for (const item of existing.values()) item.remove();
}

function renderActors(projectTasks) {
  if (!scene) scene = { workers: new Map(), me: null };
  const present = new Set();
  const spots = new Map();
  for (const task of projectTasks) {
    const key = taskKey(task);
    present.add(key);
    const room = connection === '실시간 연결' && task.status === 'working'
      ? activityRoom[task.activity?.at(-1)?.type] || 'desk'
      : ['waiting', 'approval'].includes(task.status) ? 'boss' : 'desk';
    const index = spots.get(room) || 0;
    spots.set(room, index + 1);
    const target = spotFor(room, room === 'desk' || room === 'boss' ? null : index, 'codex');
    if (room === 'desk' || room === 'boss') {
      target.x += (index % 4) * .55;
      target.y += Math.floor(index / 4) * .48;
    }
    let worker = scene.workers.get(key);
    if (!worker) {
      const actor = new Actor('codex', target.x, target.y);
      actor.setName('Codex', task.id.slice(-4));
      worker = { actor, target: null, agents: new Map() };
      scene.workers.set(key, worker);
    }
    const { actor } = worker;
    actor.badge = ['waiting', 'approval'].includes(task.status) ? 'ask' : '';
    actor.mood = task.status === 'working' && connection === '실시간 연결' ? 'work' : '';
    if (officeMotionPaused) {
      if (actor.walking) actor.walk([]);
      actor.x = target.x;
      actor.y = target.y;
    } else if (worker.target && (worker.target.x !== target.x || worker.target.y !== target.y)) {
      actor.goto(target);
    }
    worker.target = target;
  }
  for (const [key, worker] of scene.workers) {
    if (!present.has(key)) {
      removeWorker(worker);
      scene.workers.delete(key);
    }
  }
}

let journalSignature;
function drawJournal(task) {
  const signature = JSON.stringify(task ? [taskKey(task), task.activity, task.url] : null);
  if (signature === journalSignature) return;
  journalSignature = signature;
  const elements = [];
  if (task?.url) {
    try {
      const url = new URL(task.url);
      if (url.protocol === 'https:') {
        const link = officeNode('a', 'Codex에서 열기 ↗', 'office-task-link');
        link.href = url.href;
        link.target = '_blank';
        link.rel = 'noopener noreferrer';
        elements.push(link);
      }
    } catch (error) {
      if (!(error instanceof TypeError)) throw error;
    }
  }
  if (task?.activity?.length) {
    const history = officeNode('ol', '', 'office-history');
    for (const entry of [...task.activity].reverse()) {
      const row = officeNode('li');
      const time = officeNode('time', displayTime(entry.at));
      time.dateTime = new Date(entry.at).toISOString();
      row.append(officeNode('span', activityText[entry.type] || '작업 활동'), time);
      history.append(row);
    }
    elements.push(history);
  } else if (!elements.length) {
    elements.push(officeNode('p', task ? '최근 24시간의 활동 기록이 없어요.' : '세션을 선택하면 업무 일지가 열려요.', 'none'));
  }
  journal.replaceChildren(...elements);
  journal.scrollTop = 0;
}

function renderOffice() {
  const byId = new Map(tasks.map(task => [taskKey(task), task]));
  for (const task of managedTasks) {
    const key = taskKey(task);
    const log = byId.get(key);
    byId.set(key, { ...task, title: task.title || log?.title, activity: log?.activity || [] });
  }
  const sorted = [...byId.values()].sort(compareTasks);
  const members = new Map(registeredProjects.map(project => [project.id, []]));
  for (const item of sorted) members.get(item.project.id)?.push(item);
  const projects = [...registeredProjects].sort((a, b) => {
    const first = members.get(a.id)[0];
    const second = members.get(b.id)[0];
    if (first && second) return compareTasks(first, second);
    return Number(Boolean(second)) - Number(Boolean(first));
  });
  const project = projects.find(item => item.id === chosenProject) || projects[0];
  const projectTasks = project ? members.get(project.id) : [];
  const task = projectTasks.find(item => taskKey(item) === chosen) || projectTasks[0];
  const selectTask = key => { chosen = key; chosenProject = project.id; renderOffice(); };

  renderButtons(projectList, projects.map(item => {
    const entries = members.get(item.id);
    const approvals = entries.filter(entry => entry.status === 'approval').length;
    const questions = entries.filter(entry => entry.status === 'waiting').length;
    const detail = [approvals && `승인 대기 ${approvals}개`, questions && `내 응답 필요 ${questions}개`, `세션 ${entries.length}개`];
    return { key: item.id, title: item.name, detail: detail.filter(Boolean).join(' · '), waiting: approvals + questions > 0 };
  }), project?.id, key => {
    chosenProject = key;
    chosen = null;
    renderOffice();
  });
  renderButtons(sessionList, projectTasks.map(item => ({
    key: taskKey(item),
    title: item.title || `제목 없는 채팅 · ${item.id.slice(-8)}`,
    tooltip: item.title,
    badge: item.status === 'approval' ? '승인 대기' : undefined,
    detail: [item.source === 'cloud' ? 'Cloud' : '로컬', item.status !== 'approval' && (statusText[item.status] || statusText.unknown), displayTime(item.updatedAt)].filter(Boolean).join(' · '),
    waiting: item.status === 'waiting',
  })), task && taskKey(task), selectTask);

  const show = (node, text) => { if (node.textContent !== text) node.textContent = text; };
  show($('#tfl'), project ? `${projects.indexOf(project) + 1}층` : '–');
  show($('#tname'), project?.name || 'Codex AI 사무실');
  show($('#tsub'), task ? statusText[task.status] || statusText.unknown : project ? '세션 없음' : '등록된 프로젝트 없음');
  show(officeStatus, connection);
  officeStatus.classList.toggle('connected', connection === '실시간 연결');
  show(currentProject, project?.name || '–');
  show(currentSession, task ? task.title || `제목 없는 채팅 · ${task.id.slice(-8)}` : '–');
  const empty = $('#empty');
  show(empty, !task && connection === '실시간 연결' ? '최근 24시간의 Codex 작업이 없어요.' : '');
  renderActors(projectTasks);
  drawJournal(task);
}

function applyOfficeMotion() {
  officeMotionPaused = reduceMotion.matches || pauseMotion;
  document.body.classList.toggle('office-motion-paused', officeMotionPaused);
  motionButton.disabled = reduceMotion.matches;
  motionButton.textContent = reduceMotion.matches ? '모션 줄이기 적용 중' : pauseMotion ? '움직임 다시 시작' : '움직임 일시정지';
  renderOffice();
}

motionButton.addEventListener('click', () => {
  pauseMotion = !pauseMotion;
  applyOfficeMotion();
});
reduceMotion.addEventListener('change', applyOfficeMotion);
applyOfficeMotion();

let lastUsage;
function showUsage(usage) {
  const signature = JSON.stringify(usage);
  if (signature === lastUsage) return;
  lastUsage = signature;
  document.dispatchEvent(new CustomEvent('office-usage', { detail: usage }));
}

document.addEventListener('DOMContentLoaded', () => {
  const stream = new EventSource('/events');
  stream.addEventListener('snapshot', event => {
    const snapshot = JSON.parse(event.data);
    tasks = snapshot.tasks;
    showUsage(snapshot.usage || { status: 'unavailable' });
    connection = { starting: '연결 중', ready: '실시간 연결', unavailable: 'Codex 기록을 읽을 수 없어요' }[snapshot.collector];
    renderOffice();
  });
  stream.onerror = () => {
    showUsage({ status: 'offline' });
    connection = '연결 끊김';
    renderOffice();
  };
});

function isOfficeApproval(request) {
  return request.kind === 'approval' || (request.kind === 'unsupported' && request.method?.endsWith('/requestApproval'));
}

function getOfficeApprovalThreads(snapshot) {
  const threads = new Set(snapshot.jobs.filter(job => job.waitingForApproval).map(job => job.id));
  for (const request of snapshot.requests) if (isOfficeApproval(request)) threads.add(request.threadId);
  return threads;
}

function updateOfficeManagedJobs(snapshot) {
  registeredProjects = snapshot.projects;
  const waiting = new Set(snapshot.requests.map(request => request.threadId));
  const approvals = getOfficeApprovalThreads(snapshot);
  const projects = new Map(snapshot.projects.map(project => [project.id, project]));
  const status = { starting: 'working', working: 'working', stopping: 'working',
    completed: 'completed', interrupted: 'aborted', failed: 'failed' };
  managedTasks = snapshot.jobs.flatMap(job => {
    const project = projects.get(job.projectId);
    if (!project) return [];
    const state = approvals.has(job.id) ? 'approval' : waiting.has(job.id) ? 'waiting' : status[job.status] || 'unknown';
    return [{ source: 'local', id: job.id, title: job.title, project, updatedAt: job.updatedAt, status: state }];
  });
  renderOffice();
}
