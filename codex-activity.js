'use strict';

const { lstat, open, readdir } = require('node:fs/promises');
const { constants } = require('node:fs');
const { createHash } = require('node:crypto');
const path = require('node:path');

const DAY = 24 * 60 * 60 * 1000;
const ACTIVE_FOR = 5 * 60 * 1000;
const MAX_LINE_BYTES = 8 * 1024 * 1024;
const TOOL_ACTIVITIES = new Map([
  ['apply_patch', 'edit'],
  ['write_stdin', 'command'],
  ['web', 'web'],
  ['web_search', 'web'],
  ['update_plan', 'plan'],
]);
const TOOL_RESULTS = new Map([
  ['FileChange', 'edit'],
  ['WebSearch', 'web'],
  ['McpToolCall', 'tool'],
  ['Plan', 'plan'],
  ['ImageView', 'read'],
]);

function decodeLine(buffer) {
  try {
    return JSON.parse(buffer.toString('utf8'));
  } catch (error) {
    if (error instanceof SyntaxError) return null;
    throw error;
  }
}

function recordActivity(session, at, type, cutoff) {
  session.updatedAt = Math.max(session.updatedAt, at);
  if (at >= cutoff) session.activity.push({ at, type });
}

function consumeLine(session, line, cutoff) {
  const entry = decodeLine(line);
  const payload = entry?.payload;
  if (!payload || typeof payload !== 'object') return;

  if (entry.type === 'session_meta') {
    session.id = typeof payload.id === 'string' && /^[\da-f-]{36}$/i.test(payload.id) ? payload.id : session.id;
    if (typeof payload.cwd === 'string' && path.isAbsolute(payload.cwd)) session.cwd = payload.cwd;
    session.child = Boolean(payload.parent_thread_id || (typeof payload.source === 'object' && payload.source?.subagent));
    return;
  }
  if (!session.cwd && entry.type === 'turn_context' && typeof payload.cwd === 'string' && path.isAbsolute(payload.cwd)) {
    session.cwd = payload.cwd;
  }

  if (typeof entry.timestamp !== 'string') return;
  const at = Date.parse(entry.timestamp);
  if (!Number.isFinite(at)) return;
  const record = type => recordActivity(session, at, type, cutoff);
  switch (entry.type) {
    case 'event_msg':
      switch (payload.type) {
        case 'task_started':
          session.turn = payload.turn_id;
          session.phase = 'working';
          session.questions.clear();
          record('started');
          return;
        case 'task_complete':
        case 'turn_aborted':
          if (session.turn && payload.turn_id && session.turn !== payload.turn_id) return;
          session.turn = payload.turn_id;
          session.phase = payload.type === 'task_complete' ? 'completed' : 'aborted';
          session.questions.clear();
          record(session.phase);
          return;
        case 'item_completed': {
          const item = payload.item;
          if (item?.type === 'CommandExecution') {
            const isRead = Array.isArray(item.parsed_cmd) && item.parsed_cmd.some(command => ['read', 'list_files', 'search'].includes(command?.type));
            if (typeof item.exit_code === 'number' && item.exit_code !== 0) record('command-failed');
            else if (isRead) record('read');
            else record('command');
          } else if (TOOL_RESULTS.has(item?.type)) {
            record(TOOL_RESULTS.get(item.type));
          } else if (['AgentMessage', 'Reasoning', 'UserMessage'].includes(item?.type)) {
            session.updatedAt = Math.max(session.updatedAt, at);
          }
          return;
        }
        default:
          return;
      }
    case 'response_item':
      if (['function_call', 'custom_tool_call'].includes(payload.type)) {
        if (payload.name === 'request_user_input' && typeof payload.call_id === 'string' && session.phase === 'working') {
          if (!session.questions.has(payload.call_id)) {
            session.questions.add(payload.call_id);
            record('question');
          }
        } else if (['exec_command', 'shell', 'local_shell'].includes(payload.name)) {
          session.updatedAt = Math.max(session.updatedAt, at);
        } else if (TOOL_ACTIVITIES.has(payload.name)) {
          record(TOOL_ACTIVITIES.get(payload.name));
        }
      }
      return;
    case 'retained_context':
      if (payload.type === 'verified_answer' &&
          (!session.turn || !payload.turn_id || payload.turn_id === session.turn) &&
          session.questions.delete(payload.call_id)) record('answer');
      return;
    default:
      return;
  }
}

function newFile(stats, id) {
  return {
    inode: stats.ino, device: stats.dev, offset: 0, partial: Buffer.alloc(0), oversized: false,
    session: { id, cwd: null, child: false, turn: null, phase: 'unknown', questions: new Set(), updatedAt: 0, activity: [] },
  };
}

function consumeChunk(file, chunk, cutoff) {
  let from = 0;
  for (let newline = chunk.indexOf(10, from); newline !== -1; newline = chunk.indexOf(10, from)) {
    if (!file.oversized && file.partial.length + newline - from <= MAX_LINE_BYTES) {
      const end = chunk.subarray(from, newline);
      consumeLine(file.session, file.partial.length ? Buffer.concat([file.partial, end]) : end, cutoff);
    }
    file.partial = Buffer.alloc(0);
    file.oversized = false;
    from = newline + 1;
  }
  if (from === chunk.length || file.oversized) return;
  if (file.partial.length + chunk.length - from > MAX_LINE_BYTES) {
    file.oversized = true;
    file.partial = Buffer.alloc(0);
  } else {
    file.partial = Buffer.concat([file.partial, chunk.subarray(from)]);
  }
}

function projectOf(cwd) {
  return cwd
    ? { id: createHash('sha256').update(cwd).digest('hex').slice(0, 20), name: path.basename(cwd) || '루트 폴더' }
    : { id: 'unknown', name: '프로젝트 미확인' };
}

function taskOf(session, now, project, title) {
  let status = session.phase;
  if (status === 'working') {
    if (session.questions.size) status = 'waiting';
    else if (now - session.updatedAt >= ACTIVE_FOR) status = 'unknown';
  }
  return {
    source: 'local', id: session.id, project, title,
    status, updatedAt: session.updatedAt, activity: session.activity,
  };
}

async function sessionFiles(folder, depth = 0) {
  let entries;
  try {
    entries = await readdir(folder, { withFileTypes: true });
  } catch (error) {
    if (error.code === 'ENOENT') return depth === 0 ? null : [];
    throw error;
  }

  if (depth === 3) {
    return entries.filter(entry => entry.isFile() && /\.jsonl(?:\.zst)?$/.test(entry.name))
      .map(entry => path.join(folder, entry.name));
  }
  const pattern = depth === 0 ? /^\d{4}$/ : /^\d{2}$/;
  const folders = entries.filter(entry => entry.isDirectory() && pattern.test(entry.name));
  return (await Promise.all(folders.map(entry => sessionFiles(path.join(folder, entry.name), depth + 1)))).flat();
}

function createCodexCollector(root, { syncActiveThreads, selectProject = projectOf, threadTitle = () => undefined } = {}) {
  const files = new Map();

  async function readFile(filepath, id, cutoff) {
    // Refuse a session file swapped for a symbolic link between discovery and open.
    const handle = await open(filepath, constants.O_RDONLY | constants.O_NOFOLLOW);
    try {
      const stats = await handle.stat();
      if (stats.mtimeMs < cutoff || !stats.isFile()) return;
      let file = files.get(filepath);
      if (!file || file.inode !== stats.ino || file.device !== stats.dev || file.offset > stats.size) {
        file = newFile(stats, id);
        files.set(filepath, file);
      }
      const length = stats.size - file.offset;
      if (!length) return;
      const buffer = Buffer.allocUnsafe(Math.min(length, 64 * 1024));
      while (file.offset < stats.size) {
        const { bytesRead } = await handle.read(buffer, 0, Math.min(buffer.length, stats.size - file.offset), file.offset);
        if (!bytesRead) break;
        consumeChunk(file, buffer.subarray(0, bytesRead), cutoff);
        file.offset += bytesRead;
      }
    } finally {
      await handle.close();
    }
  }

  return async function collect(now = Date.now()) {
    const cutoff = now - DAY;
    const seen = new Set();
    const activeIds = new Set();
    const paths = await sessionFiles(root);
    for (const filepath of paths || []) {
      const id = path.basename(filepath).match(/^rollout-.*?([\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12})\.jsonl(?:\.zst)?$/i)?.[1];
      if (!id) continue;
      try {
        const stats = await lstat(filepath);
        if (!stats.isFile()) continue;
        activeIds.add(id);
        if (!filepath.endsWith('.jsonl') || stats.mtimeMs < cutoff) continue;
        await readFile(filepath, id, cutoff);
        seen.add(filepath);
      } catch (error) {
        if (!['ENOENT', 'ELOOP'].includes(error.code)) throw error;
      }
    }

    const tasks = new Map();
    for (const [filepath, { session }] of files) {
      if (!seen.has(filepath)) {
        files.delete(filepath);
        continue;
      }
      session.activity = session.activity.filter(entry => entry.at >= cutoff);
      if (session.child || session.updatedAt < cutoff) continue;
      const project = selectProject(session.cwd);
      if (!project) continue;
      const previous = tasks.get(session.id);
      if (!previous || previous.updatedAt < session.updatedAt) tasks.set(session.id, taskOf(session, now, project, threadTitle(session.id)));
    }
    if (paths) syncActiveThreads?.(activeIds);
    return [...tasks.values()].sort((a, b) => b.updatedAt - a.updatedAt || a.id.localeCompare(b.id));
  };
}

module.exports = { createCodexCollector };
