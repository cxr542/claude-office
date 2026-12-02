'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const { mkdtemp, mkdir, writeFile, readFile, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const { randomUUID } = require('node:crypto');
const path = require('node:path');
const { setTimeout: wait } = require('node:timers/promises');
const { createOfficeWork } = require('../office-work');

async function until(read) {
  const deadline = Date.now() + 4000;
  while (Date.now() < deadline) {
    const value = read();
    if (value) return value;
    await wait(10);
  }
  throw new Error('기대한 App Server 상태가 전달되지 않았어요.');
}

test('handles questions and one-time approvals on the owning connection, then restores completed output', async t => {
  const home = await mkdtemp(path.join(tmpdir(), 'office-work-test-'));
  const cwd = path.join(home, 'project');
  await mkdir(cwd);
  await writeFile(path.join(home, 'projects.json'), JSON.stringify([cwd]));
  const options = { home, executable: path.join(__dirname, 'app-server-fixture.js') };
  const work = createOfficeWork(options);
  t.after(async () => {
    work.stop();
    await rm(home, { recursive: true });
  });
  const data = { key: randomUUID(), action: 'start', projectId: work.snapshot().projects[0].id, prompt: '처음 보낸 요청' };
  const [first, second] = await Promise.all([work.action(data), work.action(data)]);
  assert.deepEqual(first, second);
  const threadId = first.id;
  const act = (action, rest = {}) => work.action({ key: randomUUID(), threadId, action, ...rest });
  const pending = kind => until(() => work.snapshot().requests.find(request => request.kind === kind));
  const question = await pending('question');
  await assert.rejects(act('respond', { requestId: question.id, threadId: 'existing-external-thread', answers: { question: '내 답변' } }), { status: 409 });
  await act('respond', { requestId: question.id, answers: { question: '내 답변' } });
  await assert.rejects(act('respond', { requestId: question.id, answers: { question: '내 답변' } }), { status: 409 });
  const command = await pending('approval');
  assert.match(command.details[0], /echo fixture/);
  await assert.rejects(act('respond', { requestId: command.id, decision: 'acceptForSession' }), { status: 409 });
  await act('respond', { requestId: command.id, decision: 'accept' });
  const file = await until(() => work.snapshot().requests.find(request => request.title === '파일 변경'));
  assert.deepEqual(file.details, ['/fixture/file.txt']);
  await act('respond', { requestId: file.id, decision: 'decline' });
  const permissions = await until(() => work.snapshot().requests.find(request => request.title === '권한 요청'));
  await act('respond', { requestId: permissions.id, decision: 'accept' });
  await until(() => work.snapshot().jobs[0].status === 'completed');
  assert.deepEqual(work.snapshot().jobs[0].messages.map(message => message.text), ['처음 보낸 요청', '테스트 결과']);
  assert.deepEqual(work.snapshot().requests, []);
  assert.doesNotMatch(await readFile(path.join(home, 'threads.json'), 'utf8'), /처음 보낸 요청|내 답변|테스트 결과/);
  await act('followup', { prompt: '연결 종료' });
  await until(() => work.snapshot().connection === 'offline');
  assert.equal(work.snapshot().jobs[0].status, 'disconnected');
  assert.deepEqual(work.snapshot().requests, []);
  const restored = createOfficeWork(options);
  t.after(() => restored.stop());
  await restored.action({ action: 'open', threadId, key: randomUUID() });
  assert.equal(restored.snapshot().jobs[0].messages[0].text, '복원된 결과');
});
