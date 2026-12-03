// Turn .xlsx / .docx / .csv into simple structures that can be compared.
import { readZip } from './zip.js';
const ent = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n)).replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16))).replace(/&amp;/g, '&');
const attr = (tag, a) => { const m = new RegExp('\\s' + a + '="([^"]*)"').exec(tag); return m ? ent(m[1]) : null; };

export function readXlsx(buf) {
  const z = readZip(buf), wb = z.read('xl/workbook.xml'); if (!wb) throw new Error('no xl/workbook.xml: not an Excel file');
  const rels = {}; for (const m of (z.read('xl/_rels/workbook.xml.rels') || '').matchAll(/<Relationship\b[^>]*>/g)) rels[attr(m[0], 'Id')] = attr(m[0], 'Target');
  const shared = []; for (const m of (z.read('xl/sharedStrings.xml') || '').matchAll(/<si>([\s\S]*?)<\/si>/g)) shared.push(ent([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join('')));
  const sheets = {};
  for (const m of wb.matchAll(/<sheet\b[^>]*\/?>/g)) {
    const name = attr(m[0], 'name'), rid = attr(m[0], 'r:id'); let target = rels[rid] || ''; target = target.replace(/^\//, '').replace(/^(?!xl\/)/, 'xl/');
    const xml = z.read(target) || '', cells = {};
    for (const c of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const r = attr(c[0], 'r'), t = attr(c[0], 't'), body = c[2] || '';
      const f = /<f[^>]*>([\s\S]*?)<\/f>/.exec(body), v = /<v>([\s\S]*?)<\/v>/.exec(body), is = /<is>([\s\S]*?)<\/is>/.exec(body);
      let val = v ? ent(v[1]) : is ? ent([...is[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join('')) : null;
      if (t === 's' && val != null) val = shared[+val] ?? val; else if (t === 'b' && val != null) val = val === '1' ? 'TRUE' : 'FALSE';
      if (val == null && !f) continue;
      cells[r] = { v: val, f: f ? '=' + ent(f[1]) : null };
    }
    sheets[name] = cells;
  }
  return { kind: 'xlsx', sheets };
}
export function readDocx(buf) {
  const z = readZip(buf), xml = z.read('word/document.xml'); if (!xml) throw new Error('no word/document.xml: not a Word file');
  const paras = [];
  for (const p of xml.matchAll(/<w:p\b[\s\S]*?<\/w:p>/g)) {
    const text = ent([...p[0].matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:tab\/>|<w:br\/>/g)].map((x) => x[1] ?? ' ').join('')).trim();
    if (text) paras.push(text);
  }
  return { kind: 'docx', paras };
}
export function parseCsv(text) {
  const sep = (text.split('\n')[0].match(/;/g) || []).length > (text.split('\n')[0].match(/,/g) || []).length ? ';' : ',';
  const rows = []; let row = [], cur = '', q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) { if (ch === '"' && text[i + 1] === '"') { cur += '"'; i++; } else if (ch === '"') q = false; else cur += ch; continue; }
    if (ch === '"') q = true; else if (ch === sep) { row.push(cur); cur = ''; } else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(cur); rows.push(row); row = []; cur = ''; } else cur += ch;
  }
  if (cur || row.length) { row.push(cur); rows.push(row); }
  return { kind: 'csv', rows: rows.filter((r) => r.some((c) => c !== '')) };
}
export function readAny(name, buf) {
  if (/\.xlsx$|\.xlsm$/i.test(name)) return readXlsx(buf);
  if (/\.docx$/i.test(name)) return readDocx(buf);
  if (/\.(csv|tsv|txt)$/i.test(name)) return parseCsv(buf.toString('utf8').replace(/^﻿/, ''));
  throw new Error('supported: .xlsx .xlsm .docx .csv');
}
