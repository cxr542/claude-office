'use strict';

const assert = require('node:assert/strict');
const { mkdtemp, mkdir, writeFile, appendFile, utimes, rm } = require('node:fs/promises');
const { tmpdir } = require('node:os');
const path = require('node:path');
const { test } = require('node:test');
const { createCodexCollector } = require('./codex-activity');

const id = '12345678-1234-1234-1234-123456789abc';
const day = 24 * 60 * 60 * 1000;

async function fixture(t) {
  const root = await mkdtemp(path.join(tmpdir(), 'codex-office-test-'));
  t.after(() => rm(root, { recursive: true }));
  const folder = path.join(root, '2025', '01', '02');
  await mkdir(folder, { recursive: true });
  const file = path.join(folder, `rollout-2025-01-02T00-00-00-${id}.jsonl`);
  const now = Date.now();
  const entry = (type, payload, at = now) => JSON.stringify({ type, payload, timestamp: new Date(at).toISOString() });
  const event = (type, fields = {}, at = now) => entry('event_msg', { type, turn_id: 'turn', ...fields }, at);
  const question = call_id => entry('response_item', { type: 'function_call', name: 'request_user_input', call_id, arguments: 'PII-question' });
  const answer = (call_id, turn_id = 'turn') => entry('retained_context', { type: 'verified_answer', call_id, turn_id, questions: ['PII-answer'] });
  const meta = entry('session_meta', { id, cwd: '/PII-home/샘플 프로젝트', base_instructions: 'PII-instructions' });
  const append = (...lines) => appendFile(file, lines.join('\n') + '\n');
  await writeFile(file, meta + '\n');
  return { root, file, now, entry, event, question, answer, append, collect: createCodexCollector(root) };
}

test('follows exact answers, completion and interruption in the session log', async t => {
  const { collect, append, event, question, answer, now } = await fixture(t);
  await append(event('task_started'), question('one'), question('two'), question('two'), answer('one'));
  let [task] = await collect(now);
  assert.equal(task.status, 'waiting');
  assert.deepEqual(task.activity.map(entry => entry.type), ['started', 'question', 'question', 'answer']);

  await append(answer('two', 'old-turn'));
  [task] = await collect(now);
  assert.equal(task.status, 'waiting');

  await append(answer('two'));
  [task] = await collect(now);
  assert.equal(task.status, 'working');

  await append(question('three'), event('task_complete', { last_agent_message: 'PII-output' }));
  [task] = await collect(now);
  assert.equal(task.status, 'completed');
  assert.equal(task.activity.at(-1).type, 'completed');

  await append(event('task_started'), question('four'), event('turn_aborted'));
  [task] = await collect(now);
  assert.equal(task.status, 'aborted');
});

test('recovers an appended split line and reconstructs a recent journal without exposing log text', async t => {
  const { root, file, now, collect, append, event } = await fixture(t);
  await append(event('task_started', {}, now - day - 1), '{invalid', event('task_started'));
  const line = event('item_completed', {
    item: { type: 'CommandExecution', command: 'PII-command', aggregated_output: 'PII-output', parsed_cmd: [{ type: 'read', path: 'PII-file' }] },
  });
  await appendFile(file, line.slice(0, 32));
  assert.deepEqual((await collect(now))[0].activity.map(entry => entry.type), ['started']);
  await appendFile(file, line.slice(32) + '\n');
  const [task] = await collect(now);
  assert.equal(task.project.name, '샘플 프로젝트');
  assert.deepEqual(task.activity, [{ type: 'started', at: now }, { type: 'read', at: now }]);
  assert.doesNotMatch(JSON.stringify(task), /PII-/);
  assert.deepEqual(await createCodexCollector(root)(now), [task]);
});

test('expires working state without a terminal event and omits expired sessions', async t => {
  const { collect, append, event, now, file } = await fixture(t);
  await append(event('task_started'));
  assert.equal((await collect(now + 299_999))[0].status, 'working');
  assert.equal((await collect(now + 300_000))[0].status, 'unknown');
  await utimes(file, new Date(now), new Date(now));
  assert.deepEqual(await collect(now + day + 1), []);
});
