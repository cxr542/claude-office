'use strict';

const { execFile } = require('node:child_process');
const { promisify } = require('node:util');
const run = promisify(execFile);

async function readCodexBarUsage(executable = 'codexbar') {
  const { stdout } = await run(executable, [
    'usage', '--provider', 'codex', '--source', 'oauth', '--format', 'json', '--no-credits',
  ], { timeout: 20000, maxBuffer: 1024 * 1024 });
  const data = JSON.parse(stdout);
  const row = (Array.isArray(data) ? data : [data]).find(item => item?.provider === 'codex');
  const windows = [row?.usage?.primary, row?.usage?.secondary, row?.usage?.tertiary];
  function limit(minutes) {
    const window = windows.find(item => item?.windowMinutes === minutes && Number.isFinite(item.usedPercent) &&
      item.usedPercent >= 0 && item.usedPercent <= 100);
    return window ? { remaining: Math.round(100 - window.usedPercent), resetsAt: Date.parse(window.resetsAt) || null } : null;
  }

  const fiveHour = limit(300);
  const weekly = limit(10080);
  return { status: fiveHour || weekly ? 'ready' : 'unavailable', fiveHour, weekly };
}

module.exports = { readCodexBarUsage };
