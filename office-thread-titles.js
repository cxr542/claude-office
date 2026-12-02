'use strict';

const { readFile, readdir, stat } = require('node:fs/promises');
const path = require('node:path');

function titleText(value) {
  return typeof value === 'string' ? value.trim().replace(/\s+/g, ' ') : '';
}

function createThreadTitles(home) {
  const index = path.join(home, 'session_index.jsonl');
  let indexed = new Map();
  let version;
  let database;
  let lookup;

  async function refresh() {
    try {
      const info = await stat(index);
      const key = `${info.ino}:${info.mtimeMs}:${info.size}`;
      if (key === version) return;
      const next = new Map();
      for (const line of (await readFile(index, 'utf8')).split('\n')) {
        if (!line) continue;
        try {
          const row = JSON.parse(line);
          if (typeof row?.id === 'string') next.set(row.id, titleText(row.thread_name));
        } catch (error) {
          if (!(error instanceof SyntaxError)) throw error;
        }
      }
      indexed = next;
      version = key;
    } catch (error) {
      if (error.code !== 'ENOENT') throw error;
      indexed = new Map();
      version = undefined;
    }
  }

  async function prepareFallback() {
    try {
      const filename = (await readdir(home))
        .filter(file => /^state_\d+\.sqlite$/.test(file))
        .sort((a, b) => Number(b.match(/\d+/)[0]) - Number(a.match(/\d+/)[0]))[0];
      if (!filename) return;
      const SQLite = process.getBuiltinModule?.('node:sqlite');
      if (!SQLite) return;
      database = new SQLite.DatabaseSync(path.join(home, filename), { readOnly: true });
      lookup = database.prepare("SELECT COALESCE(NULLIF(name, ''), title) AS title FROM threads WHERE id = ?");
    } catch (error) {
      database?.close();
      database = undefined;
      if (!['ERR_SQLITE_ERROR', 'ENOENT', 'EACCES', 'EPERM'].includes(error.code)) throw error;
    }
  }

  function get(id) {
    const title = indexed.get(id);
    if (title) return title;
    try {
      return titleText(lookup?.get(id)?.title) || undefined;
    } catch (error) {
      if (error.code !== 'ERR_SQLITE_ERROR') throw error;
      return undefined;
    }
  }

  return { refresh, prepareFallback, get, close: () => database?.close() };
}

module.exports = { createThreadTitles };
