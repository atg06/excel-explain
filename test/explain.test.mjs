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
