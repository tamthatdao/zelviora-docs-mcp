#!/usr/bin/env node
// Scripted MCP session: proves the server answers handshake, tools/list and real tool calls.
// Run: node scripts/probe.mjs
import { spawn } from 'node:child_process';
import { mkdtempSync, rmSync, existsSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const dir = mkdtempSync(join(tmpdir(), 'zelviora-probe-'));
const srv = spawn('node', ['mcp-server/server.mjs'], { stdio: ['pipe', 'pipe', 'inherit'] });

const send = (obj) => srv.stdin.write(JSON.stringify(obj) + '\n');
const waiters = [];
let buf = '';
srv.stdout.on('data', (d) => {
  buf += d.toString();
  let i;
  while ((i = buf.indexOf('\n')) !== -1) {
    const line = buf.slice(0, i).trim();
    buf = buf.slice(i + 1);
    if (!line) continue;
    const msg = JSON.parse(line);
    const w = waiters.find((x) => x.id === msg.id);
    if (w) { waiters.splice(waiters.indexOf(w), 1); w.resolve(msg); }
  }
});
const call = (id, method, params) =>
  new Promise((resolve, reject) => {
    waiters.push({ id, resolve });
    send({ jsonrpc: '2.0', id, method, params });
    setTimeout(() => reject(new Error('timeout on ' + method)), 30000);
  });

const checks = [];
const assert = (name, cond, extra = '') => {
  checks.push({ name, ok: !!cond, extra });
  if (!cond) console.error('FAIL', name, extra);
};

const init = await call(1, 'initialize', {
  protocolVersion: '2025-06-18',
  capabilities: {},
  clientInfo: { name: 'probe', version: '1' },
});
send({ jsonrpc: '2.0', method: 'notifications/initialized' });
assert('handshake', init.result?.protocolVersion === '2025-06-18', init.result?.serverInfo?.name);

const list = await call(2, 'tools/list');
const names = (list.result?.tools ?? []).map((t) => t.name);
assert('11 tools listed', names.length === 11, names.join(','));
for (const required of ['docx_new', 'docx_export_pdf', 'xlsx_set']) assert('has ' + required, names.includes(required));

const docx = join(dir, 'probe.docx');
const pdf = join(dir, 'probe.pdf');
const xlsx = join(dir, 'probe.xlsx');

const newDoc = await call(3, 'tools/call', { name: 'docx_new', arguments: { template: 'report' } });
assert('docx_new', JSON.parse(newDoc.result.content[0].text).ok === true);

const written = await call(4, 'tools/call', {
  name: 'docx_write_text',
  arguments: { text: 'Hợp đồng dịch vụ số 12/2026 — tiếng Việt có dấu' },
});
assert('docx_write_text', JSON.parse(written.result.content[0].text).ok === true);

await call(5, 'tools/call', { name: 'docx_save', arguments: { path: docx } });
assert('docx_save wrote a file', existsSync(docx) && statSync(docx).size > 1000, docx);

const exported = await call(6, 'tools/call', { name: 'docx_export_pdf', arguments: { path: pdf } });
assert('docx_export_pdf wrote a file', existsSync(pdf) && statSync(pdf).size > 1000, JSON.stringify(exported.result?.content?.[0]?.text ?? ''));

await call(7, 'tools/call', { name: 'xlsx_open', arguments: {} });
const set = await call(8, 'tools/call', { name: 'xlsx_set', arguments: { range: 'A1', value: 'Doanh thu' } });
assert('xlsx_set', JSON.parse(set.result.content[0].text).ok === true);
await call(9, 'tools/call', { name: 'xlsx_save', arguments: { path: xlsx } });
assert('xlsx_save wrote a file', existsSync(xlsx) && statSync(xlsx).size > 500, xlsx);

const passed = checks.filter((c) => c.ok).length;
console.log(`\n${passed}/${checks.length} checks passed`);
checks.forEach((c) => console.log(`${c.ok ? '✓' : '✗'} ${c.name}${c.ok ? '' : ' — ' + c.extra}`));
srv.kill();
rmSync(dir, { recursive: true, force: true });
process.exit(passed === checks.length ? 0 : 1);
