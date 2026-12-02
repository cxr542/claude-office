'use strict';

const replyMarkdown = window.markdownit({ html: false, breaks: true });
replyMarkdown.renderer.rules.image = (tokens, index) => replyMarkdown.utils.escapeHtml(tokens[index].content);
replyMarkdown.renderer.rules.link_open = (tokens, index, options, env, renderer) => {
  const token = tokens[index];
  const href = token.attrGet('href');
  if (/^https?:\/\//i.test(href)) {
    token.attrSet('target', '_blank');
    token.attrSet('rel', 'noopener noreferrer');
  } else {
    const hrefIndex = token.attrIndex('href');
    if (hrefIndex >= 0) token.attrs.splice(hrefIndex, 1);
  }
  return renderer.renderToken(tokens, index, options);
};

const controlToken = document.querySelector('meta[name="office-control-token"]').content;
const workPanel = officeNode('section', '', 'work-panel');
workPanel.setAttribute('aria-label', 'Codex 작업 도구');
workPanel.innerHTML = `
  <header class="work-header">
    <div class="work-launch">
      <button id="work-open" type="button" aria-haspopup="dialog" aria-controls="work-dialog">작업 열기</button>
      <span id="work-pending" role="status"></span>
    </div>
    <section class="work-usage" aria-label="Codex 남은 사용량">
      <div class="work-usage-heading"><strong>남은 사용량</strong><span>CodexBar</span></div>
      <dl>
        <div><dt>주간</dt><dd id="work-usage-weekly">—</dd></div>
      </dl>
      <p id="work-usage-status">조회 중</p>
    </section>
  </header>
  <dialog id="work-dialog" aria-labelledby="work-title">
    <header class="work-dialog-heading">
      <h2 id="work-title">Codex 작업</h2>
      <button id="work-close" type="button" autofocus>닫기</button>
    </header>
    <p id="work-notice" role="status"></p>
    <div class="work-grid">
    <section aria-labelledby="work-requests-title">
      <h3 id="work-requests-title">내가 처리할 일</h3>
      <div id="work-requests"></div>
    </section>
    <section aria-labelledby="work-start-title">
      <h3 id="work-start-title">새 작업</h3>
      <form id="work-start">
        <div id="work-project-choice" hidden>
          <label for="work-project">프로젝트</label>
          <select id="work-project"></select>
        </div>
        <dl class="work-execution">
          <div id="work-fixed-project" hidden><dt>프로젝트</dt><dd></dd></div>
          <div><dt>실행 위치</dt><dd>이 Mac</dd></div>
        </dl>
        <label for="work-prompt">요청할 내용</label>
        <textarea id="work-prompt" rows="3" maxlength="20000" aria-describedby="work-keys" required></textarea>
        <small id="work-keys">Enter로 보내기 · Shift+Enter로 줄바꿈</small>
        <button type="submit">작업 요청</button>
      </form>
    </section>
    <section aria-labelledby="work-in-progress-title">
      <h3 id="work-in-progress-title">사무실 채팅</h3>
      <p id="work-history-hint">사무실에서 시작한 Codex 채팅이 여기에 표시돼요.</p>
      <label id="work-history-label" for="work-history">채팅 선택</label>
      <select id="work-history" aria-labelledby="work-history-label"></select>
      <div id="work-detail" hidden>
        <p id="work-state" role="status"></p>
        <div id="work-messages" role="region" aria-label="요청과 Codex 응답" tabindex="0"></div>
        <button id="work-stop" type="button" hidden>작업 중단</button>
        <form id="work-follow" hidden>
          <label for="work-follow-prompt">후속 요청</label>
          <textarea id="work-follow-prompt" rows="2" maxlength="20000" aria-describedby="work-keys" required></textarea>
          <button type="submit">후속 요청 보내기</button>
        </form>
      </div>
    </section>
    </div>
  </dialog>
`;
$('#app').before(workPanel);
const workDialog = $('#work-dialog');
$('#work-open').onclick = () => workDialog.showModal();
$('#work-close').onclick = () => workDialog.close();
const projectSelect = $('#work-project');
const historySelect = $('#work-history');
const notice = $('#work-notice');
const requestList = $('#work-requests');
const messages = $('#work-messages');
const followPrompt = $('#work-follow-prompt');
const labels = {
  saved: '저장된 작업', starting: '시작 중', working: '작업 중', stopping: '중단 중',
  completed: '완료', failed: '실패', interrupted: '중단', disconnected: '연결 종료',
};
let selectedWork = null;
let workState = { connection: 'offline', projects: [], jobs: [], requests: [] };
let lostConnection = false;
let sending = false;
let refreshing = false;

function setOptions(select, options, placeholder) {
  const previous = select.value;
  const signature = JSON.stringify(options);
  if (select.dataset.options === signature) return;
  select.dataset.options = signature;
  select.replaceChildren(new Option(placeholder, ''), ...options.map(({ id, label }) => new Option(label, id)));
  select.value = options.some(option => option.id === previous) ? previous : '';
}

async function control(path, data) {
  const headers = { 'X-Office-Control': controlToken };
  if (data) headers['Content-Type'] = 'application/json';
  const response = await fetch(path, {
    headers, signal: AbortSignal.timeout(data ? 45000 : 6000),
    ...(data ? { method: 'POST', body: JSON.stringify({ ...data, key: crypto.randomUUID() }) } : {}),
  });
  const body = await response.json();
  if (!response.ok) throw new Error(body.message || '응답을 받지 못했어요.');
  return body;
}

async function refreshWork() {
  if (refreshing) return;
  refreshing = true;
  try {
    workState = await control('/office-control/state');
    if (lostConnection && notice.textContent === '사무실에 연결할 수 없어요.') notice.textContent = '';
    lostConnection = false;
  } catch {
    notice.textContent = '사무실에 연결할 수 없어요.';
    lostConnection = true;
  } finally {
    refreshing = false;
    renderWork();
  }
}

async function submitWork(data, onSuccess) {
  sending = true;
  notice.textContent = '';
  renderWork();
  try {
    const result = await control('/office-control/action', data);
    onSuccess?.(result);
  } catch (error) {
    notice.textContent = error.message;
  } finally {
    sending = false;
    await refreshWork();
    renderWork();
  }
}

function showWork(id) {
  if (selectedWork !== id) followPrompt.value = '';
  selectedWork = id;
  renderWork();
}

function requestCard(request) {
  const card = officeNode('article', '', 'work-request');
  card.dataset.id = request.id;
  const job = workState.jobs.find(item => item.id === request.threadId);
  const project = workState.projects.find(item => item.id === job?.projectId);
  const button = officeNode('button', project?.name || '작업으로 이동', 'work-link');
  button.type = 'button';
  button.onclick = () => showWork(request.threadId);
  card.append(button, officeNode('h4', request.kind === 'question' ? '질문' : request.title));
  if (request.reason) card.append(officeNode('p', request.reason));
  if (request.details?.length) card.append(officeNode('pre', request.details.join('\n')));
  if (request.kind === 'unsupported') {
    card.append(officeNode('p', request.method));
    const stop = officeNode('button', '이 작업 중단');
    stop.type = 'button';
    stop.onclick = () => submitWork({ action: 'interrupt', threadId: request.threadId });
    card.append(stop);
    return card;
  }
  const form = officeNode('form');
  const fields = officeNode('fieldset');
  fields.append(officeNode('legend', request.kind === 'approval' ? '승인 결정' : '질문 답변', 'work-visually-hidden'));
  const send = data => submitWork({ action: 'respond', threadId: request.threadId, requestId: request.id, ...data });
  if (request.kind === 'approval') {
    const actions = officeNode('div', '', 'work-actions');
    for (const [allowed, decision, label] of [[request.allow, 'accept', '이번만 승인'], [request.deny, 'decline', '거절']]) {
      if (!allowed) continue;
      const action = officeNode('button', label);
      action.type = 'button';
      action.onclick = () => send({ decision });
      actions.append(action);
    }
    if (actions.children.length) fields.append(actions);
    else fields.append(officeNode('p', '이번만 승인하거나 거절할 수 없는 요청이에요. 작업 상세에서 중단할 수 있어요.'));
  } else {
    const inputs = new Map();
    for (const question of request.questions) {
      const group = officeNode('fieldset');
      group.append(officeNode('legend', question.question));
      const selector = question.choices.length ? document.createElement('select') : null;
      const alternative = question.freeText && !question.secret ? '직접 입력' : '보안 입력';
      const input = question.freeText || question.secret ? document.createElement('input') : null;
      if (selector) {
        selector.setAttribute('aria-label', `${question.header || question.question} 선택`);
        selector.required = true;
        selector.append(new Option('선택하세요', ''), ...question.choices.map((option, index) =>
          new Option(option.description ? `${option.label} · ${option.description}` : option.label, String(index))));
        if (question.freeText) selector.append(new Option(alternative, 'other'));
        group.append(selector);
      }
      if (input) {
        input.type = question.secret ? 'password' : 'text';
        input.maxLength = 4000;
        input.autocomplete = 'off';
        const label = officeNode('label', `${question.header || question.question} ${alternative}`);
        label.append(input);
        function visibility() {
          label.hidden = Boolean(selector && selector.value !== 'other');
          input.required = !label.hidden;
        }
        selector?.addEventListener('change', visibility);
        visibility();
        group.append(label);
      }
      inputs.set(question.id, () => selector && selector.value !== 'other'
        ? question.choices[Number(selector.value)].label : input.value);
      fields.append(group);
    }
    const submit = officeNode('button', '답변 보내기');
    submit.type = 'submit';
    fields.append(submit);
    form.addEventListener('submit', event => {
      event.preventDefault();
      if (fields.disabled) return;
      void send({ answers: Object.fromEntries([...inputs].map(([id, read]) => [id, read()])) }).then(() => {
        for (const input of form.querySelectorAll('input[type=password]')) input.value = '';
      });
    });
  }
  form.append(fields);
  card.append(form);
  return card;
}

function renderWork() {
  const cannotAct = sending || lostConnection;
  const [project] = workState.projects;
  const fixed = workState.projects.length === 1;
  const choice = $('#work-project-choice');
  choice.hidden = workState.projects.length < 2;
  projectSelect.disabled = choice.hidden;
  projectSelect.required = !choice.hidden;
  if (!choice.hidden) setOptions(projectSelect, workState.projects.map(item => ({ id: item.id, label: item.name })), '프로젝트 선택');
  const fixedProject = $('#work-fixed-project');
  fixedProject.hidden = !fixed;
  fixedProject.querySelector('dd').textContent = fixed ? project.name : '';
  $('#work-start').querySelector('button').disabled = cannotAct || !project;
  $('#work-history-hint').textContent = workState.setupMessage || (project
    ? '사무실에서 시작한 Codex 채팅이 여기에 표시돼요.' : '~/.codex/office/projects.json에 프로젝트 폴더를 등록해 주세요.');
  const job = workState.jobs.find(item => item.id === selectedWork);
  setOptions(historySelect, workState.jobs.map(item => {
    const project = workState.projects.find(entry => entry.id === item.projectId);
    const title = item.title || item.messages.find(message => message.role === 'user')?.text.trim().slice(0, 42);
    return { id: item.id, label: [project?.name, title || item.id.slice(-8), labels[item.status]].filter(Boolean).join(' · ') };
  }), '채팅 선택');
  historySelect.value = job?.id || '';
  $('#work-detail').hidden = !job;
  if (job) {
    const stateLabel = labels[job.status] || '상태 확인 중';
    if ($('#work-state').textContent !== stateLabel) $('#work-state').textContent = stateLabel;
    const signature = JSON.stringify(job.messages);
    if (messages.dataset.messages !== signature) {
      const previousScroll = messages.scrollTop;
      const follow = messages.scrollHeight - previousScroll - messages.clientHeight < 24;
      messages.dataset.messages = signature;
      messages.replaceChildren(...job.messages.map(message => {
        const row = officeNode('article');
        const isReply = message.role === 'assistant';
        const body = officeNode('div', '', isReply ? 'work-reply' : 'work-request-text');
        if (isReply) body.innerHTML = replyMarkdown.render(message.text || '');
        else body.textContent = message.text;
        row.append(officeNode('strong', isReply ? 'Codex' : '내 요청', 'work-message-author'), body);
        return row;
      }));
      messages.scrollTop = follow ? messages.scrollHeight : previousScroll;
    }
    const active = ['starting', 'working', 'stopping'].includes(job.status);
    $('#work-stop').hidden = !active;
    $('#work-stop').disabled = cannotAct || job.status !== 'working' || workState.connection !== 'ready';
    $('#work-follow').hidden = active;
    $('#work-follow').querySelector('button').disabled = cannotAct;
  }
  const pending = $('#work-pending');
  const approvals = getOfficeApprovalThreads(workState).size;
  const other = workState.requests.filter(request => !isOfficeApproval(request)).length;
  const pendingText = lostConnection ? '' : [
    approvals && `승인 대기 ${approvals}개 세션`,
    other && `처리할 일 ${other}건`,
  ].filter(Boolean).join(' · ');
  if (pending.textContent !== pendingText) pending.textContent = pendingText;
  const requestIds = new Set(workState.requests.map(request => request.id));
  for (const card of requestList.querySelectorAll('[data-id]')) if (!requestIds.has(card.dataset.id)) card.remove();
  requestList.querySelector('.work-empty')?.remove();
  for (const request of workState.requests) {
    let card = [...requestList.children].find(item => item.dataset.id === request.id);
    if (!card) {
      card = requestCard(request);
      requestList.append(card);
    }
    const fields = card.querySelector('fieldset');
    if (fields) fields.disabled = cannotAct || request.sending || workState.connection !== 'ready';
    else if (request.kind === 'unsupported') card.lastElementChild.disabled = cannotAct || workState.connection !== 'ready';
  }
  if (!workState.requests.length) {
    const message = lostConnection ? '연결이 끊겼어요.' : approvals
      ? 'Codex에서 승인 응답을 기다리고 있어요.' : '대기 중인 질문과 승인이 없어요.';
    requestList.append(officeNode('p', message, 'work-empty'));
  }
  updateOfficeManagedJobs(workState);
}

for (const input of [$('#work-prompt'), followPrompt]) {
  input.addEventListener('keydown', event => {
    if (event.key !== 'Enter' || event.shiftKey || event.isComposing || event.keyCode === 229) return;
    event.preventDefault();
    if (!event.repeat && input.value.trim() && !input.form.querySelector('button[type="submit"]').disabled) {
      input.form.requestSubmit();
    }
  });
}

$('#work-start').addEventListener('submit', event => {
  event.preventDefault();
  if (sending || lostConnection) return;
  const prompt = $('#work-prompt');
  const projectId = workState.projects.length === 1 ? workState.projects[0].id : projectSelect.value;
  void submitWork({ action: 'start', projectId, prompt: prompt.value }, result => {
    prompt.value = '';
    showWork(result.id);
  });
});
historySelect.addEventListener('change', () => {
  showWork(historySelect.value);
  const job = workState.jobs.find(item => item.id === selectedWork);
  if (job?.status === 'saved' || job?.status === 'disconnected') void submitWork({ action: 'open', threadId: selectedWork });
});
$('#work-follow').addEventListener('submit', event => {
  event.preventDefault();
  if (sending || lostConnection) return;
  void submitWork({ action: 'followup', threadId: selectedWork, prompt: followPrompt.value }, () => { followPrompt.value = ''; });
});
$('#work-stop').onclick = () => submitWork({ action: 'interrupt', threadId: selectedWork });
void refreshWork();
setInterval(refreshWork, 1000);

const usageResetTime = new Intl.DateTimeFormat('ko-KR', {
  month: 'numeric', day: 'numeric', hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
});

document.addEventListener('office-usage', event => {
  const usage = event.detail || {};
  const status = $('#work-usage-status');
  status.textContent = {
    loading: '조회 중', missing: 'CodexBar 연결 없음',
    unavailable: '현재 사용량을 읽을 수 없어요.', offline: '사무실 연결 끊김',
  }[usage.status] || '';
  status.hidden = !status.textContent;

  const limit = usage.weekly;
  const value = $('#work-usage-weekly');
  if (!limit) {
    value.replaceChildren(officeNode('span', '—', 'work-usage-empty'));
    return;
  }
  const number = officeNode('span', String(limit.remaining), 'work-usage-value');
  number.append(officeNode('small', '%'));
  const meter = officeNode('meter', '', 'work-usage-meter');
  meter.max = 100;
  meter.value = limit.remaining;
  meter.low = 20;
  meter.optimum = 100;
  meter.setAttribute('aria-hidden', 'true');
  value.replaceChildren(number, meter);
  if (limit.resetsAt) {
    const reset = officeNode('time', `${usageResetTime.format(limit.resetsAt)} 초기화`);
    reset.dateTime = new Date(limit.resetsAt).toISOString();
    value.append(reset);
  }
});
