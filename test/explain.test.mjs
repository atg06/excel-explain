import test from 'node:test';
import assert from 'node:assert/strict';
import { writeZip, readZip } from '../src/zip.js';
import { readXlsx, readDocx, parseCsv } from '../src/read.js';
import { compare, toText, colName } from '../src/explain.js';
import zlib from 'node:zlib';

const xlsx = (cells, sheet = 'Budget', extra = {}) => writeZip({
  'xl/workbook.xml': `<workbook><sheets><sheet name="${sheet}" sheetId="1" r:id="rId1"/>${extra.sheet2 ? '<sheet name="Notes" sheetId="2" r:id="rId2"/>' : ''}</sheets></workbook>`,
  'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>',
  'xl/sharedStrings.xml': '<sst><si><t>Rent</t></si><si><r><t>Fo</t></r><r><t>od &amp; drink</t></r></si></sst>',
  'xl/worksheets/sheet1.xml': `<worksheet><sheetData><row r="1">${cells}</row></sheetData></worksheet>`,
  'xl/worksheets/sheet2.xml': '<worksheet><sheetData/></worksheet>'
});
test('xlsx: values, shared strings, formula removed (the classic AI mistake), big jumps, new sheet', () => {
  const a = readXlsx(xlsx('<c r="A1" t="s"><v>0</v></c><c r="A2" t="s"><v>1</v></c><c r="B1"><v>1000</v></c><c r="B3"><f>SUM(B1:B2)</f><v>1250</v></c><c r="B2"><v>250</v></c>'));
  assert.equal(a.sheets.Budget.A2.v, 'Food & drink'); assert.equal(a.sheets.Budget.B3.f, '=SUM(B1:B2)');
  const b = readXlsx(xlsx('<c r="A1" t="s"><v>0</v></c><c r="A2" t="s"><v>1</v></c><c r="B1"><v>1000</v></c><c r="B3"><v>1250</v></c><c r="B2"><v>900</v></c>', 'Budget', { sheet2: 1 }));
  const d = compare(a, b);
  assert.deepEqual(d.sheetsAdded, ['Notes']);
  const ch = d.sheets[0].changes; assert.deepEqual(ch.map((c) => c.cell), ['B2', 'B3']);
  assert.ok(ch[0].notes.includes('big-jump')); assert.ok(ch[1].notes.includes('formula-removed'));
  const t = toText(d); assert.match(t, /Check these first/); assert.match(t, /B3: =SUM\(B1:B2\) \(= 1250\) -> 1250/); assert.match(t, /New sheet: "Notes"/);
});
test('docx: edited, added and removed paragraphs with the changed words', () => {
  const doc = (ps) => writeZip({ 'word/document.xml': `<w:document><w:body>${ps.map((p) => `<w:p><w:r><w:t>${p}</w:t></w:r></w:p>`).join('')}</w:body></w:document>` });
  const d = compare(readDocx(doc(['Dear Ali,', 'The price is 100 TL per month.', 'Old closing line.', 'Thanks'])), readDocx(doc(['Dear Ali,', 'The price is 120 TL per month.', 'Thanks', 'P.S. new'])));
  assert.equal(d.edited.length, 1); assert.equal(d.edited[0].removed, '100'); assert.equal(d.edited[0].added, '120');
  assert.deepEqual(d.removed.map((r) => r.text), ['Old closing line.']); assert.deepEqual(d.added.map((r) => r.text), ['P.S. new']);
  assert.match(toText(d), /removed: "100"\n  added:   "120"/);
});
test('csv: quotes, semicolons, header names, rows removed', () => {
  const a = parseCsv('name;price\n"Kahve; büyük";40\nÇay;10\nSu;5\n'), b = parseCsv('name;price\n"Kahve; büyük";45\nÇay;10\n');
  assert.equal(a.rows[1][0], 'Kahve; büyük');
  const d = compare(a, b); assert.deepEqual(d.cells.map((c) => [c.row, c.colLabel, c.before, c.after]), [[2, 'price', '40', '45']]); assert.equal(d.rowsRemoved, 1);
});
test('zip reader handles deflate and rejects non-zip', () => {
  const data = zlib.deflateRawSync(Buffer.from('<x>hi</x>')), z = writeZip({ 'a.xml': 'placeholder' });
  assert.equal(readZip(z).read('a.xml'), 'placeholder'); assert.throws(() => readZip(Buffer.from('not a zip at all, sorry......')), /not a zip/); assert.ok(data.length);
  assert.equal(colName(0), 'A'); assert.equal(colName(27), 'AB');
});
test('a formula removed after the first 50 changes is still listed under "Check these first"', () => {
  const cells = (withFormula) => Array.from({ length: 60 }, (_, i) => `<c r="A${i + 1}"><v>${withFormula ? i : i + 1000}</v></c>`).join('') + (withFormula ? '<c r="B99"><f>SUM(A1:A60)</f><v>1770</v></c>' : '<c r="B99"><v>1770</v></c>');
  const t = toText(compare(readXlsx(xlsx(cells(true))), readXlsx(xlsx(cells(false)))));
  assert.match(t, /Check these first:\n {2}! Budget!B99: formula replaced by a fixed value/);
});
test('docx: more than 50 changes says how many were not shown', () => {
  const doc = (ps) => writeZip({ 'word/document.xml': `<w:document><w:body>${ps.map((p) => `<w:p><w:r><w:t>${p}</w:t></w:r></w:p>`).join('')}</w:body></w:document>` });
  const d = compare(readDocx(doc(['start'])), readDocx(doc(['start', ...Array.from({ length: 70 }, (_, i) => `new paragraph number ${i}`)])));
  assert.equal(d.added.length, 70); assert.match(toText(d), /\.\.\. and 20 more added paragraphs \(use --all\)/);
});
test('the CLI reports a missing file in one line, without a stack trace', async () => {
  const { spawnSync } = await import('node:child_process'), { fileURLToPath } = await import('node:url');
  const p = spawnSync(process.execPath, [fileURLToPath(new URL('../bin/excel-explain.js', import.meta.url)), 'no-such-old.xlsx', 'no-such-new.xlsx'], { encoding: 'utf8' });
  assert.equal(p.status, 1); assert.match(p.stderr, /^excel-explain: .*no-such-old\.xlsx/); assert.doesNotMatch(p.stderr, /\n\s+at /);
});
test('xlsx: a filled-down (shared) formula replaced by its value is caught in every cell, not only the first', async () => {
  const { shiftFormula } = await import('../src/read.js');
  // this is how Excel saves =A2*B2 filled down to C4: the formula text is stored once, the other cells only point to it
  const a = readXlsx(xlsx('<c r="C2"><f t="shared" ref="C2:C4" si="0">A2*B2+$D$1</f><v>2</v></c><c r="C3"><f t="shared" si="0"/><v>6</v></c><c r="C4"><f t="shared" si="0"/><v>12</v></c>'));
  assert.equal(a.sheets.Budget.C3.f, '=A3*B3+$D$1'); assert.equal(a.sheets.Budget.C4.f, '=A4*B4+$D$1');
  const b = readXlsx(xlsx('<c r="C2"><f t="shared" ref="C2:C4" si="0">A2*B2+$D$1</f><v>2</v></c><c r="C3"><v>6</v></c><c r="C4"><f t="shared" si="0"/><v>12</v></c>'));
  assert.match(toText(compare(a, b)), /Budget!C3: formula replaced by a fixed value/);
  assert.equal(shiftFormula('SUM(A1:B2)+LOG10(C1)+"A1"&Sheet2!A1', 1, 1), 'SUM(B2:C3)+LOG10(D2)+"A1"&Sheet2!B2');
});
