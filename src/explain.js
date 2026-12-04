// Compare two versions and describe the changes in plain language.
export const colName = (n) => { let s = ''; n++; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const refKey = (r) => { const m = /^([A-Z]+)(\d+)$/.exec(r) || [0, 'A', 0]; let c = 0; for (const ch of m[1]) c = c * 26 + ch.charCodeAt(0) - 64; return +m[2] * 100000 + c; };
const num = (v) => (v != null && v !== '' && isFinite(+v) ? +v : null);
const show = (v) => { if (v == null || v === '') return '(empty)'; const n = num(v); return n != null ? String(+n.toPrecision(12)) : JSON.stringify(String(v).length > 60 ? String(v).slice(0, 57) + '...' : String(v)); };

export function diffXlsx(a, b) {
  const out = { kind: 'xlsx', sheetsAdded: [], sheetsRemoved: [], sheets: [] };
  for (const s of Object.keys(b.sheets)) if (!(s in a.sheets)) out.sheetsAdded.push(s);
  for (const s of Object.keys(a.sheets)) if (!(s in b.sheets)) out.sheetsRemoved.push(s);
  for (const s of Object.keys(a.sheets)) {
    if (!(s in b.sheets)) continue;
    const A = a.sheets[s], B = b.sheets[s], refs = [...new Set([...Object.keys(A), ...Object.keys(B)])].sort((x, y) => refKey(x) - refKey(y)), ch = [];
    for (const r of refs) {
      const x = A[r] || { v: null, f: null }, y = B[r] || { v: null, f: null };
      if (x.v === y.v && x.f === y.f) continue;
      const c = { cell: r, before: x, after: y, notes: [] };
      if (x.f && !y.f) c.notes.push('formula-removed');
      else if (!x.f && y.f) c.notes.push('formula-added');
      else if (x.f && y.f && x.f !== y.f) c.notes.push('formula-changed');
      const nx = num(x.v), ny = num(y.v);
      if (nx != null && ny != null && nx !== 0 && Math.abs(ny - nx) / Math.abs(nx) >= 0.5) c.notes.push('big-jump');
      if (y.v != null && /^#(REF|VALUE|DIV\/0|NAME\?|N\/A|NUM|NULL)!?/.test(String(y.v))) c.notes.push('error');
      ch.push(c);
    }
    if (ch.length) out.sheets.push({ name: s, changes: ch });
  }
  return out;
}
function lcs(a, b) {   // paragraph alignment; O(n*m) but capped by the caller
  const n = a.length, m = b.length, dp = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = a[i] === b[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
  const ops = []; let i = 0, j = 0;
  while (i < n && j < m) { if (a[i] === b[j]) { i++; j++; } else if (dp[i + 1][j] >= dp[i][j + 1]) ops.push({ op: '-', at: i, text: a[i++] }); else ops.push({ op: '+', at: j, text: b[j++] }); }
  while (i < n) ops.push({ op: '-', at: i, text: a[i++] }); while (j < m) ops.push({ op: '+', at: j, text: b[j++] });
  return ops;
}
const words = (s) => s.split(/\s+/).filter(Boolean);
function wordChange(x, y) { const a = words(x), b = words(y); let s = 0; while (s < a.length && s < b.length && a[s] === b[s]) s++; let e = 0; while (e < a.length - s && e < b.length - s && a[a.length - 1 - e] === b[b.length - 1 - e]) e++; return { removed: a.slice(s, a.length - e).join(' '), added: b.slice(s, b.length - e).join(' ') }; }
export function diffDocx(a, b) {
  if (a.paras.length * b.paras.length > 25e6) throw new Error('documents too long to compare paragraph by paragraph (over ~5000 paragraphs each)');
  const ops = lcs(a.paras, b.paras), out = { kind: 'docx', edited: [], added: [], removed: [] };
  const sim = (x, y) => { const A = new Set(words(x.toLowerCase())), B = words(y.toLowerCase()); if (!A.size || !B.length) return 0; let n = 0; for (const w of B) if (A.has(w)) n++; return n / Math.max(A.size, B.length); };
  for (let k = 0; k < ops.length;) {   // a hunk = consecutive removed/added paragraphs; similar pairs inside it are edits
    const hunk = [ops[k++]]; while (k < ops.length && !(ops[k].op === '-' && ops[k - 1].op === '+')) hunk.push(ops[k++]);   // '-'... then '+'... ; a new '-' after a '+' starts the next hunk
    const rem = hunk.filter((h) => h.op === '-'), add = hunk.filter((h) => h.op === '+'), used = new Set();
    for (const r of rem) {
      let best = null, bs = 0.4; for (const x of add) { if (used.has(x)) continue; const v = sim(r.text, x.text); if (v > bs) { bs = v; best = x; } }
      if (best) { used.add(best); out.edited.push({ para: best.at + 1, before: r.text, after: best.text, ...wordChange(r.text, best.text) }); } else out.removed.push({ para: r.at + 1, text: r.text });
    }
    for (const x of add) if (!used.has(x)) out.added.push({ para: x.at + 1, text: x.text });
  }
  out.edited.sort((p, q) => p.para - q.para); out.added.sort((p, q) => p.para - q.para);
  return out;
}
export function diffCsv(a, b) {
  const head = a.rows[0] || [], out = { kind: 'csv', cells: [], rowsAdded: Math.max(0, b.rows.length - a.rows.length), rowsRemoved: Math.max(0, a.rows.length - b.rows.length), header: head };
  for (let r = 0; r < Math.min(a.rows.length, b.rows.length); r++) {
    const x = a.rows[r], y = b.rows[r];
    for (let c = 0; c < Math.max(x.length, y.length); c++) if ((x[c] ?? '') !== (y[c] ?? '')) out.cells.push({ row: r + 1, col: c, colLabel: r > 0 && head[c] ? head[c] : colName(c), before: x[c] ?? '', after: y[c] ?? '' });
  }
  return out;
}
export function compare(a, b) {
  if (a.kind !== b.kind) throw new Error(`cannot compare a ${a.kind} with a ${b.kind}`);
  return a.kind === 'xlsx' ? diffXlsx(a, b) : a.kind === 'docx' ? diffDocx(a, b) : diffCsv(a, b);
}
const NOTE = { 'formula-removed': 'formula was replaced by a fixed value - it will no longer update', 'formula-added': 'now a formula', 'formula-changed': 'formula changed', 'big-jump': 'value changed by 50 % or more', error: 'now shows an error' };
export function toText(d, { limit = 50 } = {}) {
  const L = [], warn = [];
  if (d.kind === 'xlsx') {
    for (const s of d.sheetsAdded) L.push(`New sheet: "${s}"`);
    for (const s of d.sheetsRemoved) { L.push(`Sheet deleted: "${s}"`); warn.push(`sheet "${s}" was deleted`); }
    for (const s of d.sheets) {
      L.push(`Sheet "${s.name}": ${s.changes.length} cell${s.changes.length > 1 ? 's' : ''} changed`);
      for (const [k, c] of s.changes.entries()) {   // warnings look at every change, the list shows the first `limit`
        const fx = (x) => (x.f ? x.f + (x.v != null && x.v !== '' ? ` (= ${show(x.v)})` : '') : show(x.v)), bf = fx(c.before), af = fx(c.after);
        if (k < limit) L.push(`  ${c.cell}: ${bf} -> ${af}` + (c.notes.length ? '   ! ' + c.notes.map((n) => NOTE[n]).join('; ') : ''));
        if (c.notes.includes('formula-removed')) warn.push(`${s.name}!${c.cell}: formula replaced by a fixed value`);
        if (c.notes.includes('error')) warn.push(`${s.name}!${c.cell}: shows an error now`);
      }
      if (s.changes.length > limit) L.push(`  ... and ${s.changes.length - limit} more (use --all)`);
    }
  } else if (d.kind === 'docx') {
    for (const e of d.edited.slice(0, limit)) L.push(`Paragraph ${e.para} edited:` + (e.removed ? `\n  removed: "${e.removed}"` : '') + (e.added ? `\n  added:   "${e.added}"` : ''));
    for (const a of d.added.slice(0, limit)) L.push(`Paragraph ${a.para} added: "${a.text.length > 160 ? a.text.slice(0, 157) + '...' : a.text}"`);
    for (const r of d.removed.slice(0, limit)) L.push(`Paragraph removed: "${r.text.length > 160 ? r.text.slice(0, 157) + '...' : r.text}"`);
    for (const [what, list] of [['edited', d.edited], ['added', d.added], ['removed', d.removed]]) if (list.length > limit) L.push(`... and ${list.length - limit} more ${what} paragraphs (use --all)`);
    if (d.removed.length) warn.push(`${d.removed.length} paragraph(s) removed`);
  } else {
    for (const c of d.cells.slice(0, limit)) L.push(`Row ${c.row}, ${c.colLabel}: ${show(c.before)} -> ${show(c.after)}`);
    if (d.cells.length > limit) L.push(`... and ${d.cells.length - limit} more (use --all)`);
    if (d.rowsAdded) L.push(`${d.rowsAdded} row(s) added at the end`); if (d.rowsRemoved) { L.push(`${d.rowsRemoved} row(s) missing at the end`); warn.push(`${d.rowsRemoved} row(s) removed`); }
  }
  if (!L.length) return 'No changes in the content.';
  return (warn.length ? 'Check these first:\n' + warn.slice(0, 10).map((w) => '  ! ' + w).join('\n') + '\n\n' : '') + L.join('\n');
}
