// Turn .xlsx / .docx / .csv into simple structures that can be compared.
import { readZip } from './zip.js';
const ent = (s) => String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n)).replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16))).replace(/&amp;/g, '&');
const attr = (tag, a) => { const m = new RegExp('\\s' + a + '="([^"]*)"').exec(tag); return m ? ent(m[1]) : null; };

const colNum = (s) => { let c = 0; for (const ch of s) c = c * 26 + ch.charCodeAt(0) - 64; return c; };
const colStr = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
// Excel stores a filled-down formula once (the "shared" master) and only a pointer in the other cells;
// rebuild each cell's own formula by moving the relative (non-$) references by the cell's offset.
export function shiftFormula(f, dr, dc) {
  return f.split(/("(?:[^"]|"")*")/).map((part, i) => i % 2 ? part : part.replace(/(^|[^A-Za-z0-9_.'!$]|!)(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(!])/g,
    (m, pre, cAbs, col, rAbs, row) => pre + cAbs + (cAbs ? col : colStr(colNum(col) + dc)) + rAbs + (rAbs ? row : +row + dr))).join('');
}
const cellPos = (r) => { const m = /^([A-Z]+)(\d+)$/.exec(r || ''); return m ? [+m[2], colNum(m[1])] : [0, 0]; };

export function readXlsx(buf) {
  const z = readZip(buf), wb = z.read('xl/workbook.xml'); if (!wb) throw new Error('no xl/workbook.xml: not an Excel file');
  const rels = {}; for (const m of (z.read('xl/_rels/workbook.xml.rels') || '').matchAll(/<Relationship\b[^>]*>/g)) rels[attr(m[0], 'Id')] = attr(m[0], 'Target');
  const shared = []; for (const m of (z.read('xl/sharedStrings.xml') || '').matchAll(/<si>([\s\S]*?)<\/si>/g)) shared.push(ent([...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join('')));
  const sheets = {};
  for (const m of wb.matchAll(/<sheet\b[^>]*\/?>/g)) {
    const name = attr(m[0], 'name'), rid = attr(m[0], 'r:id'); let target = rels[rid] || ''; target = target.replace(/^\//, '').replace(/^(?!xl\/)/, 'xl/');
    const xml = z.read(target) || '', cells = {}, masters = {};
    for (const c of xml.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const r = attr(c[0], 'r'), t = attr(c[0], 't'), body = c[2] || '';
      const fm = /<f\b([^>]*?)(?:\/>|>([\s\S]*?)<\/f>)/.exec(body), v = /<v>([\s\S]*?)<\/v>/.exec(body), is = /<is>([\s\S]*?)<\/is>/.exec(body);
      let val = v ? ent(v[1]) : is ? ent([...is[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map((x) => x[1]).join('')) : null;
      if (t === 's' && val != null) val = shared[+val] ?? val; else if (t === 'b' && val != null) val = val === '1' ? 'TRUE' : 'FALSE';
      let f = fm && fm[2] ? ent(fm[2]) : null;
      if (fm && attr(fm[0], 't') === 'shared') {
        const si = attr(fm[0], 'si');
        if (f) masters[si] = { f, at: cellPos(r) };
        else if (masters[si]) { const [r0, c0] = masters[si].at, [r1, c1] = cellPos(r); f = shiftFormula(masters[si].f, r1 - r0, c1 - c0); }
      }
      if (val == null && !f) continue;
      cells[r] = { v: val, f: f ? '=' + f : null };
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
