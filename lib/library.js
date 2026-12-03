/**
 * library.js — 从 EndNote 库（.Data/sdb/sdb.eni）取快照并解析成索引。
 *
 * 只读：通过 esentutl 做热拷贝（EndNote 打开时文件被独占），再用 node:sqlite 读取。
 */
import { mkdir, readFile, rename, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { callWord } from './word.js';

export function dataRoot(config) {
  if (config.dataDir) return path.resolve(config.dataDir);
  const home = process.env.DSH_HOME || path.join(os.homedir(), '.dsh');
  return path.join(home, 'storages', 'dsh-endnote-cwyw');
}

export function indexPath(config) {
  return path.join(dataRoot(config), 'index.json');
}

function clean(value) {
  return String(value ?? '').replace(/\s+/g, ' ').trim();
}

function listOf(value, separators = [';', '\r', '\n']) {
  let text = String(value ?? '');
  for (const separator of separators) text = text.split(separator).join('\n');
  return text.split('\n').map((item) => item.trim()).filter(Boolean);
}

export async function resolveLibraryPath(config) {
  if (config.library?.dataPath) return config.library.dataPath;
  const result = await callWord(config, 'discover', {}, 60000);
  if (!result.ok) throw new Error(result.error || '列举 EndNote 库失败');
  const paths = result.paths ?? [];
  if (paths.length === 0) {
    throw new Error('没有找到 EndNote 库：请在配置里填 library.dataPath（形如 C:\\Users\\…\\My EndNote Library.Data）');
  }
  return paths[0];
}

export async function refreshLibrary(config) {
  const dataPath = await resolveLibraryPath(config);
  const result = await callWord(config, 'readDb', { dataPath }, 60000);
  if (!result.ok) throw new Error(result.error || '读取 EndNote 库失败');
  const buffer = Buffer.from(result.data, 'base64');
  const root = dataRoot(config);
  await mkdir(root, { recursive: true });
  const raw = path.join(root, 'library.eni');
  await writeFile(`${raw}.tmp`, buffer);
  await rename(`${raw}.tmp`, raw);
  const index = parseLibrary(raw, { dataPath, bytes: buffer.length });
  await writeIndex(config, index);
  return index;
}

export function parseLibrary(file, { dataPath = '', bytes = 0 } = {}) {
  const db = new DatabaseSync(file, { readOnly: true });
  try {
    let libraryId = '';
    try {
      const misc = db.prepare('SELECT value FROM misc WHERE code = 14').get();
      if (misc?.value) libraryId = Buffer.from(misc.value).toString('utf8');
    } catch {
      libraryId = '';
    }

    const attachments = new Map();
    try {
      for (const row of db.prepare('SELECT refs_id, file_path FROM file_res').all()) {
        const relative = String(row.file_path ?? '').replace(/\//g, '\\').replace(/^\\+/, '');
        if (relative) attachments.set(Number(row.refs_id), path.win32.join(dataPath, relative));
      }
    } catch {
      /* 老库可能没有 file_res */
    }

    const rows = db.prepare('SELECT * FROM refs').all();
    const records = [];
    for (const row of rows) {
      if (Number(row.trash_state ?? 0) !== 0) continue;
      const recId = Number(row.id);
      const yearText = String(row.year ?? '').trim().slice(0, 4);
      const year = /^\d{4}$/.test(yearText) ? Number(yearText) : null;
      records.push({
        id: `en:${recId}`,
        source: 'endnote',
        recId,
        libraryId,
        title: clean(row.title),
        authors: listOf(row.author, ['\r', '\n']),
        year,
        journal: clean(row.secondary_title),
        volume: clean(row.volume),
        issue: clean(row.number),
        pages: clean(row.pages),
        doi: clean(row.electronic_resource_number),
        abstract: clean(row.abstract),
        keywords: listOf(row.keywords, [';', '\r', '\n']),
        url: clean(row.url),
        isbn: clean(row.isbn),
        publisher: clean(row.publisher),
        place: clean(row.place_published),
        edition: clean(row.edition),
        notes: clean(row.notes),
        type: Number(row.reference_type ?? 0) === 0 ? 'Journal Article' : 'Other',
        attachment: attachments.get(recId) ?? '',
        read: Number(row.read_status ?? 0),
      });
    }
    return {
      generatedAt: new Date().toISOString(),
      dataPath,
      bytes,
      libraryId,
      count: records.length,
      records,
    };
  } finally {
    db.close();
  }
}

export async function writeIndex(config, index) {
  const target = indexPath(config);
  await mkdir(path.dirname(target), { recursive: true });
  await writeFile(`${target}.tmp`, JSON.stringify(index));
  await rename(`${target}.tmp`, target);
}

export async function loadIndex(config) {
  try {
    const text = await readFile(indexPath(config), 'utf8');
    return JSON.parse(text);
  } catch (error) {
    if (error?.code === 'ENOENT') return null;
    throw error;
  }
}

export function tokenize(query) {
  return String(query ?? '')
    .toLowerCase()
    .split(/[\s,;，；]+/)
    .map((token) => token.trim())
    .filter(Boolean);
}

export function scoreRecord(record, tokens) {
  const all = [
    record.title,
    (record.authors ?? []).join(' '),
    record.journal,
    (record.keywords ?? []).join(' '),
    record.abstract,
    record.doi,
    record.year,
  ]
    .filter(Boolean)
    .join(' ')
    .toLowerCase();
  let score = 0;
  for (const token of tokens) {
    if (!all.includes(token)) return 0;
    if (String(record.title ?? '').toLowerCase().includes(token)) score += 5;
    if ((record.authors ?? []).join(' ').toLowerCase().includes(token)) score += 3;
    if (String(record.journal ?? '').toLowerCase().includes(token)) score += 2;
    if ((record.keywords ?? []).join(' ').toLowerCase().includes(token)) score += 2;
    if (String(record.doi ?? '').toLowerCase().includes(token)) score += 4;
    score += 1;
  }
  return score;
}
