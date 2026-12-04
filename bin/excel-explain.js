#!/usr/bin/env node
// excel-explain: what changed in your Excel, Word or CSV file, in plain language.
import fs from 'node:fs';
import path from 'node:path';
import { readAny } from '../src/read.js';
import { compare, toText } from '../src/explain.js';

const argv = process.argv.slice(2), flags = new Set(argv.filter((a) => a.startsWith('--'))), pos = argv.filter((a) => !a.startsWith('--'));
const die = (m) => { console.error('excel-explain: ' + m); process.exit(1); };
let oldName, oldBuf, newName;
if (flags.has('--undo')) {   // compare with the last undo-ai snapshot of the folder this file is in
  newName = pos[0]; if (!newName) die('usage: excel-explain --undo <file>');
  let dir = path.dirname(path.resolve(newName)), store = null;
  for (let d = dir; ; d = path.dirname(d)) { if (fs.existsSync(path.join(d, '.undo-ai', 'snapshots'))) { store = d; break; } if (path.dirname(d) === d) break; }
  if (!store) die('no undo-ai snapshot found above ' + dir + ' (run: npx github:atg06/undo-ai snapshot <folder>)');
  const snaps = fs.readdirSync(path.join(store, '.undo-ai', 'snapshots')).filter((f) => f.endsWith('.json')).sort();
  const rel = path.relative(store, path.resolve(newName)).split(path.sep).join('/');
  let found = null; for (const s of snaps.reverse()) { const m = JSON.parse(fs.readFileSync(path.join(store, '.undo-ai', 'snapshots', s), 'utf8')); if (m.files[rel]) { found = m; break; } }
  if (!found) die(rel + ' is not in any snapshot');
  oldName = newName; oldBuf = fs.readFileSync(path.join(store, '.undo-ai', 'objects', found.files[rel].hash.slice(0, 2), found.files[rel].hash));
  console.log(`Compared with undo-ai snapshot ${found.id}${found.note ? ' "' + found.note + '"' : ''}\n`);
} else {
  [oldName, newName] = pos; if (!oldName || !newName) {
    console.log(`excel-explain - what changed in your Excel, Word or CSV file, in plain language

  excel-explain old.xlsx new.xlsx      (.xlsx .xlsm .docx .csv)
  excel-explain --undo report.xlsx     compare with the last undo-ai snapshot
Options: --all (no 50-line limit)  --json`); process.exit(oldName ? 1 : 0);
  }
  try { oldBuf = fs.readFileSync(oldName); } catch (e) { die(e.message); }
}
try {
  const d = compare(readAny(oldName, oldBuf), readAny(newName, fs.readFileSync(newName)));
  console.log(flags.has('--json') ? JSON.stringify(d, null, 2) : toText(d, { limit: flags.has('--all') ? Infinity : 50 }));
} catch (e) { die(e.message); }
