#!/usr/bin/env node
// zelviora-mcp — MCP server (stdio JSON-RPC 2.0) cho Word (.docx/.pdf) và Excel (.xlsx)
// Chạy: node server.mjs   → khai báo trong Claude Desktop / Cursor / n8n
import { createInterface } from 'node:readline';
import { readFileSync, writeFileSync } from 'node:fs';
import {
  WordSession, importFromDocx, exportToDocx, exportToPdf, extractDocumentPlainText,
} from '@zelviora/word';
import {
  SheetSession, createWorkbook, importFromXlsx, exportToXlsx, getSheet, sheetAsCsv, usedRange,
} from '@zelviora/grid-sheet';

const SERVER = { name: 'zelviora-docs', version: '0.1.0' };
const PROTOCOL = '2025-06-18';

const state = { doc: null, book: null, docPath: null, bookPath: null };

const text = (t) => ({ content: [{ type: 'text', text: typeof t === 'string' ? t : JSON.stringify(t, null, 2) }] });
const fail = (t) => ({ isError: true, content: [{ type: 'text', text: String(t) }] });

const TOOLS = [
  {
    name: 'docx_new',
    description: 'Tạo tài liệu Word mới trong bộ nhớ. template: blank | sample | letter | resume | report.',
    inputSchema: { type: 'object', properties: { template: { type: 'string' }, locale: { type: 'string' } } },
  },
  {
    name: 'docx_open',
    description: 'Mở file .docx từ đĩa vào phiên làm việc.',
    inputSchema: { type: 'object', properties: { path: { type: 'string' } }, required: ['path'] },
  },
  {
    name: 'docx_read_text',
    description: 'Đọc toàn bộ văn bản (plain text) của tài liệu đang mở hoặc của một file .docx.',
    inputSchema: { type: 'object', properties: { path: { type: 'string' } } },
  },
  {
    name: 'docx_write_text',
    description: 'Chèn văn bản vào tài liệu đang mở. newParagraph=true để xuống dòng sau khi chèn.',
    inputSchema: {
      type: 'object',
      properties: { text: { type: 'string' }, bold: { type: 'boolean' }, newParagraph: { type: 'boolean' } },
      required: ['text'],
    },
  },
  {
    name: 'docx_execute',
    description: 'Thực thi một lệnh Word (653 lệnh: text.insert, format.bold, table.insert, review.trackChanges...).',
    inputSchema: {
      type: 'object',
      properties: { command: { type: 'string' }, params: { type: 'object' } },
      required: ['command'],
    },
  },
  {
    name: 'docx_save',
    description: 'Ghi tài liệu đang mở ra file .docx.',
    inputSchema: { type: 'object', properties: { path: { type: 'string' } }, required: ['path'] },
  },
  {
    name: 'docx_export_pdf',
    description: 'Xuất tài liệu đang mở ra PDF (font Unicode nhúng sẵn — giữ dấu tiếng Việt).',
    inputSchema: { type: 'object', properties: { path: { type: 'string' } }, required: ['path'] },
  },
  {
    name: 'xlsx_open',
    description: 'Mở file .xlsx từ đĩa (hoặc tạo workbook mới nếu không truyền path).',
    inputSchema: { type: 'object', properties: { path: { type: 'string' }, title: { type: 'string' } } },
  },
  {
    name: 'xlsx_set',
    description: 'Ghi giá trị vào vùng ô. Dùng range "A1:C3" cùng values dạng ma trận, hoặc address "D2" cùng value. Giá trị bắt đầu bằng "=" là công thức.',
    inputSchema: {
      type: 'object',
      properties: {
        range: { type: 'string' },
        values: { type: 'array' },
        address: { type: 'string' },
        value: {},
      },
    },
  },
  {
    name: 'xlsx_read',
    description: 'Đọc bảng tính hiện tại dưới dạng CSV (tối đa maxRows dòng).',
    inputSchema: { type: 'object', properties: { maxRows: { type: 'number' } } },
  },
  {
    name: 'xlsx_save',
    description: 'Ghi workbook ra file .xlsx.',
    inputSchema: { type: 'object', properties: { path: { type: 'string' } }, required: ['path'] },
  },
];

function needDoc() {
  if (!state.doc) throw new Error('Chưa có tài liệu. Gọi docx_new hoặc docx_open trước.');
  return state.doc;
}
function needBook() {
  if (!state.book) throw new Error('Chưa có workbook. Gọi xlsx_open trước.');
  return state.book;
}

const handlers = {
  docx_new({ template = 'blank', locale = 'vi' }) {
    state.doc = WordSession.fromTemplate(template, { locale, author: 'zelviora-mcp' });
    state.docPath = null;
    const d = state.doc.getDocument();
    return text({ ok: true, template, sections: (d.sections ?? []).length });
  },
  async docx_open({ path }) {
    state.doc = new WordSession(await importFromDocx(readFileSync(path)));
    state.docPath = path;
    const d = state.doc.getDocument();
    return text({ ok: true, path, sections: (d.sections ?? []).length, chars: extractDocumentPlainText(d).length });
  },
  async docx_read_text({ path }) {
    const doc = path ? await importFromDocx(readFileSync(path)) : needDoc().getDocument();
    const out = extractDocumentPlainText(doc);
    return text(out.length > 20000 ? out.slice(0, 20000) + '\n…(truncated)' : out);
  },
  docx_write_text({ text: value = '', bold = false, newParagraph = false }) {
    const s = needDoc();
    s.execute('text.insert', { text: value });
    if (bold) s.execute('format.bold');
    if (newParagraph) s.execute('text.newParagraph');
    return text({ ok: true, inserted: value.length });
  },
  docx_execute({ command, params = {} }) {
    const res = needDoc().execute(command, params);
    return res.ok ? text(res) : fail(res.message ?? `Command failed: ${command}`);
  },
  async docx_save({ path }) {
    const bytes = await exportToDocx(needDoc().getDocument());
    writeFileSync(path, bytes);
    state.docPath = path;
    return text({ ok: true, path, bytes: bytes.length });
  },
  docx_export_pdf({ path }) {
    const bytes = exportToPdf(needDoc().getDocument());
    writeFileSync(path, bytes);
    return text({ ok: true, path, bytes: bytes.length });
  },
  async xlsx_open({ path, title = 'Workbook' }) {
    state.book = path ? new SheetSession(importFromXlsx(readFileSync(path))) : new SheetSession(createWorkbook({ title }));
    state.bookPath = path ?? null;
    const sheet = getSheet(state.book.getWorkbook(), 0);
    return text({ ok: true, path: path ?? null, sheet: sheet?.name, range: JSON.stringify(usedRange(sheet)) });
  },
  xlsx_set({ range, values, address, value }) {
    const s = needBook();
    if (range) {
      const res = s.execute('cell.setRange', { range, values });
      if (!res.ok) return fail(res.message);
      return text({ ok: true, changed: range });
    }
    if (!address) return fail('Cần range hoặc address.');
    const res = s.execute('cell.set', { address, value });
    return res.ok ? text({ ok: true, changed: address }) : fail(res.message);
  },
  xlsx_read({ maxRows = 200 }) {
    const sheet = getSheet(needBook().getWorkbook(), 0);
    const lines = sheetAsCsv(sheet).split('\n').slice(0, maxRows);
    return text(lines.join('\n'));
  },
  xlsx_save({ path }) {
    const bytes = exportToXlsx(needBook().getWorkbook());
    writeFileSync(path, bytes);
    state.bookPath = path;
    return text({ ok: true, path, bytes: bytes.length });
  },
};

async function handle(msg) {
  const { id, method, params } = msg;
  if (method === 'initialize') {
    return {
      jsonrpc: '2.0', id,
      result: {
        protocolVersion: PROTOCOL,
        capabilities: { tools: { listChanged: false } },
        serverInfo: SERVER,
        instructions: 'Đọc/ghi tài liệu Word (.docx, PDF) và bảng tính Excel (.xlsx). Gọi docx_new hoặc xlsx_open trước khi thao tác.',
      },
    };
  }
  if (method === 'notifications/initialized' || method === 'initialized') return null;
  if (method === 'ping') return { jsonrpc: '2.0', id, result: {} };
  if (method === 'tools/list') return { jsonrpc: '2.0', id, result: { tools: TOOLS } };
  if (method === 'tools/call') {
    const name = params?.name;
    const args = params?.arguments ?? {};
    const fn = handlers[name];
    if (!fn) return { jsonrpc: '2.0', id, result: fail(`Unknown tool: ${name}`) };
    try {
      return { jsonrpc: '2.0', id, result: await fn(args) };
    } catch (e) {
      return { jsonrpc: '2.0', id, result: fail(e?.message ?? String(e)) };
    }
  }
  if (id === undefined) return null;
  return { jsonrpc: '2.0', id, error: { code: -32601, message: `Method not found: ${method}` } };
}

const rl = createInterface({ input: process.stdin });
rl.on('line', async (line) => {
  const raw = line.trim();
  if (!raw) return;
  let msg;
  try { msg = JSON.parse(raw); } catch { return; }
  const res = await handle(msg);
  if (res) process.stdout.write(JSON.stringify(res) + '\n');
});
