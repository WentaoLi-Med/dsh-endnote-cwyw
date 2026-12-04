/**
 * dsh-endnote-cwyw — 让 DSH 读 EndNote 库，并往 Word 里插活引文（CWYW）。
 *
 * 后端：
 *   local  DSH 与 Word/EndNote 在同一台 Windows（桌面版）
 *   ssh    DSH 在 Linux/服务器，SSH 到装了 Word+EndNote 的 Windows
 *
 * 工具：endnote_status / endnote_refresh / endnote_search / endnote_get /
 *       endnote_cite / endnote_format / endnote_docs
 */
import { defineTool } from '@deepseek-ai/dsh-tools';
import { buildTempCitation, displayText } from './citation.js';
import { describeBackend, resolveBackend } from './transport.js';
import { callWord } from './word.js';
import {
  dataRoot,
  indexPath,
  loadIndex,
  refreshLibrary,
  resolveLibraryPath,
  scoreRecord,
  tokenize,
} from './library.js';

export const name = 'dsh-endnote-cwyw';
export const inject = ['tools'];

const DEFAULTS = {
  backend: 'auto',
  library: { dataPath: '' },
  dataDir: '',
  ssh: { host: '', port: 22, user: '', keyPath: '', knownHosts: '', extraArgs: [] },
  word: {
    cwywTemplate: 'C:\\Program Files\\Common Files\\ResearchSoft\\Cwyw\\21\\EndNote Cwyw.dotm',
    autoFormat: true,
  },
  timeoutMs: 120000,
};

function normalizeConfig(raw) {
  return {
    backend: ['auto', 'local', 'ssh'].includes(raw?.backend) ? raw.backend : DEFAULTS.backend,
    library: { dataPath: String(raw?.library?.dataPath ?? '') },
    dataDir: typeof raw?.dataDir === 'string' ? raw.dataDir.trim() : DEFAULTS.dataDir,
    ssh: {
      host: String(raw?.ssh?.host ?? ''),
      port: Number(raw?.ssh?.port) || DEFAULTS.ssh.port,
      user: String(raw?.ssh?.user ?? ''),
      keyPath: String(raw?.ssh?.keyPath ?? ''),
      knownHosts: String(raw?.ssh?.knownHosts ?? ''),
      extraArgs: Array.isArray(raw?.ssh?.extraArgs) ? raw.ssh.extraArgs.map(String) : [],
    },
    word: {
      cwywTemplate: String(raw?.word?.cwywTemplate ?? DEFAULTS.word.cwywTemplate),
      autoFormat: raw?.word?.autoFormat !== false,
    },
    timeoutMs: Number(raw?.timeoutMs) > 0 ? Number(raw.timeoutMs) : DEFAULTS.timeoutMs,
  };
}

function ok(value) {
  return JSON.stringify({ ok: true, ...value }, null, 2);
}

function fail(error, extra = {}) {
  return JSON.stringify({ ok: false, error: String(error?.message ?? error), ...extra }, null, 2);
}

async function formatDocument(config, doc) {
  // readBack: 同一次 PowerShell 里顺手把域读回来，省掉一次 SSH 往返（每次约 4-5 秒）
  const run = () =>
    callWord(config, 'runMacro', { doc: doc ?? '', macro: 'ENFormatBibliography', readBack: true }, 180000);
  let result = await run();
  if (result.ok) return result;
  if (!/无法运行指定的宏|macro|Macro|cannot be found|找不到/i.test(String(result.error))) return result;
  const loaded = await callWord(config, 'loadTemplate', { path: config.word.cwywTemplate }, 60000);
  if (!loaded.ok) return result;
  const retry = await run();
  retry.templateLoaded = true;
  return retry;
}

async function requireIndex(config) {
  const index = await loadIndex(config);
  if (!index) {
    throw new Error('还没有 EndNote 索引：先调用 endnote_refresh');
  }
  return index;
}

export function apply(ctx, config) {
  const cfg = normalizeConfig(config);
  const define = (tool) => ctx.effect(() => ctx.tools.register(defineTool(tool)), `dsh-endnote-cwyw: ${tool.name}`);
  const text = (value) => [{ type: 'text', text: typeof value === 'string' ? value : JSON.stringify(value, null, 2) }];

  define({
    name: 'endnote_status',
    description:
      '查看 EndNote 插件状态：后端（本机/SSH）、库路径、索引条数、Word 是否在运行及当前打开的文档。第一次使用先跑一次 endnote_refresh。',
    parameters: {},
    output: { schema: { type: 'string' }, render: (_a, value) => text(value) },
    async execute() {
      try {
        const target = describeBackend(cfg);
        let libraryPath = cfg.library.dataPath;
        if (!libraryPath) {
          try {
            libraryPath = await resolveLibraryPath(cfg);
          } catch {
            libraryPath = '';
          }
        }
        let index = null;
        try {
          index = await loadIndex(cfg);
        } catch {
          index = null;
        }
        const word = await callWord(cfg, 'hasWord', {}, 60000);
        return ok({
          backend: target,
          libraryPath,
          indexFile: indexPath(cfg),
          dataDir: dataRoot(cfg),
          indexedAt: index?.generatedAt ?? null,
          records: index?.count ?? 0,
          endnote: { windows: word.endnoteWindows ?? [] },
          word: word.ok
            ? { running: true, version: word.version, documents: word.documents }
            : { running: false, error: word.error },
        });
      } catch (error) {
        return fail(error);
      }
    },
  });

  define({
    name: 'endnote_refresh',
    description:
      '从 EndNote 库重新抓快照并重建索引（只读；EndNote 打开时用 esentutl 热拷贝，不锁库、不改库）。',
    parameters: {},
    output: { schema: { type: 'string' }, render: (_a, value) => text(value) },
    async execute() {
      try {
        const index = await refreshLibrary(cfg);
        return ok({
          libraryPath: index.dataPath,
          libraryId: index.libraryId,
          bytes: index.bytes,
          records: index.count,
          indexedAt: index.generatedAt,
        });
      } catch (error) {
        return fail(error);
      }
    },
  });

  define({
    name: 'endnote_search',
    description:
      '检索本机 EndNote 库题录。多关键词 AND，覆盖标题/作者/期刊/关键词/摘要/DOI/年份。返回 id 供 endnote_get / endnote_cite 使用。',
    parameters: {
      query: { type: 'string', description: '关键词，留空则按入库顺序列出' },
      yearFrom: { type: 'integer', description: '起始年份' },
      yearTo: { type: 'integer', description: '截止年份' },
      limit: { type: 'integer', description: '返回条数，默认 10，最大 50' },
    },
    output: { schema: { type: 'string' }, render: (_a, value) => text(value) },
    async execute(args) {
      try {
        const index = await requireIndex(cfg);
        const limit = Math.min(Math.max(Number(args.limit) || 10, 1), 50);
        const tokens = tokenize(args.query);
        const rows = [];
        for (const record of index.records ?? []) {
          if (Number.isFinite(args.yearFrom) && (record.year ?? 0) < args.yearFrom) continue;
          if (Number.isFinite(args.yearTo) && (record.year ?? 0) > args.yearTo) continue;
          const score = tokens.length ? scoreRecord(record, tokens) : 1;
          if (tokens.length && score <= 0) continue;
          rows.push({ score, record });
        }
        rows.sort((a, b) => b.score - a.score || (b.record.year ?? 0) - (a.record.year ?? 0));
        const items = rows.slice(0, limit).map(({ record }) => ({
          id: record.id,
          title: record.title,
          authors: shortAuthors(record.authors),
          year: record.year,
          journal: record.journal,
          doi: record.doi || undefined,
        }));
        return ok({ total: rows.length, returned: items.length, items });
      } catch (error) {
        return fail(error);
      }
    },
  });

  define({
    name: 'endnote_get',
    description: '按 id 取一条 EndNote 题录的全部字段（endnote_search 返回的 id）。',
    parameters: { id: { type: 'string', required: true, description: '形如 en:123' } },
    output: { schema: { type: 'string' }, render: (_a, value) => text(value) },
    async execute(args) {
      try {
        const index = await requireIndex(cfg);
        const record = (index.records ?? []).find((item) => item.id === args.id);
        if (!record) return fail(`没有 id=${args.id}`);
        return ok({ record, displayText: displayText(record) });
      } catch (error) {
        return fail(error);
      }
    },
  });

  define({
    name: 'endnote_cite',
    description:
      '在 Word 正文插入 EndNote 引文并调用 CWYW 的 ENFormatBibliography 转成活引文域（编号 + 文末文献表）。做法是先写临时引文 {作者, 年份 #记录号} 再由 EndNote 自己建域，因此可重复格式化。ids 来自 endnote_search；doc 省略=当前文档；anchor 如 p:12:end，省略=文末。',
    parameters: {
      ids: { type: 'array', items: { type: 'string' }, required: true, description: '题录 id 列表' },
      doc: { type: 'string', description: '文档名或路径片段；省略=当前活动文档' },
      anchor: { type: 'string', description: '插入锚点 p:N[:start[:end]]；省略=文末' },
      format: { type: 'boolean', description: '插入后是否立即格式化，默认跟配置（一般 true）' },
    },
    output: { schema: { type: 'string' }, render: (_a, value) => text(value) },
    async execute(args) {
      try {
        const index = await requireIndex(cfg);
        const ids = Array.isArray(args.ids) ? args.ids : [];
        const records = ids.map((id) => (index.records ?? []).find((item) => item.id === id)).filter(Boolean);
        if (records.length === 0) return fail(`没有匹配的 id：${ids.join(', ')}`);
        const items = records.map((record) => ({ anchor: args.anchor ?? '', text: buildTempCitation(record) }));
        const batch = await callWord(cfg, 'insertTexts', { doc: args.doc ?? '', items }, 180000);
        const inserted = records.map((record, index) => {
          const row = { id: record.id, display: displayText(record), temp: items[index].text, ok: batch.ok === true };
          if (!batch.ok) row.error = batch.error;
          return row;
        });
        if (!batch.ok) return ok({ inserted, format: null, rendered: null });
        const shouldFormat = args.format ?? cfg.word.autoFormat;
        const format = shouldFormat ? await formatDocument(cfg, args.doc) : null;
        let rendered = null;
        if (shouldFormat && format?.ok) {
          const fields = Array.isArray(format.fields)
            ? format
            : await callWord(cfg, 'readFields', { doc: args.doc ?? '' }, 60000);
          if (fields.ok) {
            // 外层 EN.CITE 域的 code 里嵌着 EN.CITE.DATA 子域（code 文本会把它一起带出来），
            // 所以只能用前缀判定，不能用 includes('DATA')——那样会把真正的引文域也筛掉。
            rendered = (fields.fields ?? [])
              .filter((item) => /^ADDIN EN\.CITE(?!\.DATA)/.test(item.code))
              .map((item) => item.result)
              .filter((text) => text && !text.startsWith('{'));
          }
        }
        const unrendered = shouldFormat && (!rendered || rendered.length === 0);
        let warning = '';
        if (unrendered) {
          warning = '格式化后没看到已渲染的引文结果：确认 EndNote 已打开且本文档用的是同一个库';
          try {
            const info = await callWord(cfg, 'hasWord', {}, 60000);
            const titles = (info.endnoteWindows ?? []).join(' | ');
            const base = String(cfg.library.dataPath || '').split(/[\\/]/).filter(Boolean).pop() || '';
            const stem = base.replace(/\.Data$/i, '');
            if (titles && stem && !titles.toLowerCase().includes(stem.toLowerCase())) {
              warning += `；EndNote 当前打开的库是「${titles}」，不是配置的「${stem}」——临时引文按记录号匹配，库不对就转不出来`;
            }
          } catch {
            /* 提示信息拿不到就算了 */
          }
        }
        return ok({ inserted, format, rendered, ...(warning ? { warning } : {}) });
      } catch (error) {
        return fail(error);
      }
    },
  });

  define({
    name: 'endnote_format',
    description:
      '重新运行 EndNote 的 ENFormatBibliography：更新正文引文编号与文末文献表。引文域由 EndNote 自己建立，重复运行是安全的（幂等）。',
    parameters: { doc: { type: 'string', description: '文档名或路径片段；省略=当前活动文档' } },
    output: { schema: { type: 'string' }, render: (_a, value) => text(value) },
    async execute(args) {
      try {
        const format = await formatDocument(cfg, args.doc);
        return format.ok ? ok({ format }) : fail(format.error, { format });
      } catch (error) {
        return fail(error);
      }
    },
  });

  define({
    name: 'endnote_docs',
    description: '列出电脑上 Word 已打开的文档（名称、路径、是否保存），用于确认是否有可插入引文的文档。',
    parameters: {},
    output: { schema: { type: 'string' }, render: (_a, value) => text(value) },
    async execute() {
      try {
        const result = await callWord(cfg, 'docs', {}, 60000);
        return result.ok ? ok({ docs: result.docs, active: result.active }) : fail(result.error);
      } catch (error) {
        return fail(error);
      }
    },
  });
}

function shortAuthors(authors) {
  const list = authors ?? [];
  if (list.length === 0) return '';
  return list.length > 3 ? `${list[0]} et al.` : list.join('; ');
}
