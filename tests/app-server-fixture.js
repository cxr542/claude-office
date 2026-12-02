#!/usr/bin/env node
'use strict';

const readline = require('node:readline');
const stream = readline.createInterface({ input: process.stdin });
const thread = '12345678-1234-1234-1234-123456789abc';
let count = 0;
let turn;
const send = packet => process.stdout.write(JSON.stringify(packet) + '\n');
const note = (method, params) => send({ method, params: { threadId: thread, turnId: turn, ...params } });
const ask = (id, method, params) => send({ id, method, params: { threadId: thread, turnId: turn, ...params } });
function approval(id, kind) {
  const item = kind === 'fileChange'
    ? { id, type: kind, changes: [{ path: '/fixture/file.txt' }] }
    : { id, type: kind, command: 'echo fixture', cwd: '/fixture' };
  note('item/started', { item });
  if (kind === 'commandExecution') note('thread/status/changed', { status: { type: 'active', activeFlags: ['waitingOnApproval'] } });
  ask(id, `item/${kind}/requestApproval`, { itemId: id, reason: '테스트 승인', availableDecisions: ['accept', 'acceptForSession', 'decline'] });
}

stream.on('line', line => {
  const message = JSON.parse(line);
  const { id, method, result } = message;
  if (!method && result) {
    note('serverRequest/resolved', { requestId: id });
    if (id === 'question') {
      if (result.answers.question.answers[0] !== '내 답변') process.exit(2);
      approval('command', 'commandExecution');
    } else if (id === 'command') {
      if (result.decision !== 'accept') process.exit(2);
      note('thread/status/changed', { status: { type: 'active', activeFlags: [] } });
      approval('file', 'fileChange');
    } else if (id === 'file') {
      if (result.decision !== 'decline') process.exit(2);
      ask('paths', 'item/permissions/requestApproval', { cwd: '/fixture', permissions: { network: { enabled: true } } });
    } else if (id === 'paths') {
      if (result.scope !== 'turn' || result.permissions.network?.enabled !== true) process.exit(2);
      note('item/agentMessage/delta', { itemId: 'assistant', delta: '테스트 결과' });
      note('item/completed', { item: { id: 'assistant', type: 'agentMessage', text: '테스트 결과' } });
      note('turn/completed', { turn: { id: turn, status: 'completed' } });
    }
    return;
  }
  switch (method) {
    case 'initialize':
      send({ id, result: {} });
      break;
    case 'thread/start':
    case 'thread/resume':
      send({ id, result: { thread: { id: thread } } });
      break;
    case 'thread/turns/list':
      send({ id, result: { data: [{ status: 'completed', items: [{ id: 'assistant', type: 'agentMessage', text: '복원된 결과' }] }] } });
      break;
    case 'turn/start':
      turn = `turn-${++count}`;
      note('turn/started', { turn: { id: turn, status: 'inProgress' } });
      send({ id, result: { turn: { id: turn } } });
      if (message.params.input[0].text === '연결 종료') {
        ask('unsupported', 'unsupported/request', {});
        setImmediate(() => process.exit(0));
      } else {
        ask('question', 'item/tool/requestUserInput', { questions: [{ id: 'question', question: '답을 입력하세요', isOther: true, options: [{ label: '선택지' }] }] });
      }
      break;
    case 'turn/interrupt':
      send({ id, result: {} });
      note('turn/completed', { turn: { id: turn, status: 'interrupted' } });
      break;
  }
});
