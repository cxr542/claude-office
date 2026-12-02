'use strict';

const { spawn } = require('node:child_process');
const { createInterface } = require('node:readline');

function openAppServer(executable, receive, close) {
  const child = spawn(executable, ['app-server', '--listen', 'stdio://'], { stdio: ['pipe', 'pipe', 'ignore'] });
  const calls = new Map();
  let sequence = 0;
  let ended = false;
  function disconnected() {
    if (ended) return;
    ended = true;
    for (const { reject, timer } of calls.values()) {
      clearTimeout(timer);
      reject(new Error('Codex 연결이 끊겼어요.'));
    }
    calls.clear();
    close();
  }
  child.on('error', disconnected);
  child.on('close', disconnected);
  child.stdin.on('error', disconnected);
  const lines = createInterface({ input: child.stdout });
  lines.on('line', line => {
    let packet;
    try {
      packet = JSON.parse(line);
    } catch (error) {
      if (!(error instanceof SyntaxError)) throw error;
      return;
    }
    if (typeof packet?.method === 'string') {
      receive(packet);
      return;
    }
    const call = calls.get(packet?.id);
    if (!call) return;
    calls.delete(packet.id);
    clearTimeout(call.timer);
    if (packet.error) call.reject(new Error('Codex가 요청을 처리하지 못했어요.'));
    else call.resolve(packet.result);
  });

  function send(packet) {
    if (ended || !child.stdin.writable) throw new Error('Codex 연결이 끊겼어요.');
    child.stdin.write(JSON.stringify(packet) + '\n');
  }

  function call(method, params) {
    const id = ++sequence;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        calls.delete(id);
        reject(new Error('Codex 응답 시간을 초과했어요.'));
        child.kill();
      }, 30_000);
      calls.set(id, { resolve, reject, timer });
      try {
        send({ id, method, params });
      } catch (error) {
        clearTimeout(timer);
        calls.delete(id);
        reject(error);
      }
    });
  }

  return { call, send, stop: () => child.kill() };
}

module.exports = { openAppServer };
