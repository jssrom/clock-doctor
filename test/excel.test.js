'use strict';
const test = require('node:test'), assert = require('node:assert'), fs = require('fs'), path = require('path');
const Excel = require('../excel.js'), zip = require('./zip.js');

const book = (sheet, extra = {}) => zip({
  'xl/workbook.xml': `<workbook><workbookPr ${extra.pr || ''}/><sheets><sheet name="A &amp; B" sheetId="1" r:id="rId1"/><sheet name="Hidden" sheetId="2" state="hidden" r:id="rId1"/></sheets></workbook>`,
  'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>',
  'xl/sharedStrings.xml': '<sst><si><t>Time</t></si><si><r><t>In </t></r><r><rPr><b/></rPr><t xml:space="preserve">bold</t></r><rPh sb="0" eb="1"><t>no</t></rPh></si><si><t/></si></sst>',
  'xl/styles.xml': '<styleSheet><numFmts><numFmt numFmtId="164" formatCode="[$-409]d\\-mmm\\-yy;@"/><numFmt numFmtId="165" formatCode="0.0&quot; days&quot;"/><numFmt numFmtId="166" formatCode="[h]:mm"/></numFmts><cellStyleXfs><xf numFmtId="14"/></cellStyleXfs><cellXfs><xf numFmtId="0"/><xf numFmtId="22"/><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="20"/><xf numFmtId="166"/></cellXfs></styleSheet>',
  'xl/worksheets/sheet1.xml': sheet
});

test('cells come out as text, dates in one clear form', async () => {
  const [sheet, ...more] = await Excel.read(book(`<worksheet><sheetData>
    <row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row>
    <row r="3"><c r="A3" s="1"><v>46329.730555555558</v></c><c r="B3" s="2"><v>46329</v></c><c r="C3" s="3"><v>46329.5</v></c></row>
    <row r="4"><c r="A4" s="4"><v>0.73055555555555551</v></c><c r="B4" t="str"><f>A1</f><v>x &lt; y</v></c><c r="C4" t="b"><v>1</v></c></row>
    <row r="5"><c r="A5" t="inlineStr"><is><t>مرحبا</t></is></c><c r="B5" s="1"/><c r="C5" t="d" s="1"><v>2026-11-03T17:32:00Z</v></c></row>
  </sheetData></worksheet>`));
  assert.deepEqual([sheet.name, more.length], ['A & B', 0]);
  assert.deepEqual(sheet.rows, [
    ['Time', '', 'In bold'], ['', '', ''], ['2026-11-03 17:32:00', '2026-11-03', '46329.5'], ['17:32:00', 'x < y', 'TRUE'], ['مرحبا', '', '2026-11-03 17:32:00']
  ]);
});

test('midnight keeps its time when the cell shows hours', async () => {
  const [sheet] = await Excel.read(book('<worksheet><sheetData><row r="1"><c s="1"><v>46329</v></c><c s="2"><v>46329</v></c><c s="4"><v>0</v></c><c s="2"><v>46329.25</v></c></row></sheetData></worksheet>'));
  assert.deepEqual(sheet.rows, [['2026-11-03 00:00:00', '2026-11-03', '00:00:00', '2026-11-03 06:00:00']]);
});

test('files that write a prefix, leave out cell names, or count from 1904', async () => {
  const [sheet] = await Excel.read(book('<x:worksheet><x:sheetData><x:row><x:c s="1"><x:v>44867.5</x:v></x:c><x:c><x:v>7</x:v></x:c></x:row><x:row><x:c s="1"><x:v>44868.25</x:v></x:c></x:row></x:sheetData></x:worksheet>', { pr: 'date1904="1"' }));
  assert.deepEqual(sheet.rows, [['2026-11-03 12:00:00', '7'], ['2026-11-04 06:00:00', '']]);
});

test('a web page saved as .xls is read, and a file that is none of these says so', async () => {
  const bytes = s => { const b = Buffer.from(s); return b.buffer.slice(b.byteOffset, b.byteOffset + b.length); };
  const [sheet] = await Excel.read(bytes('<html><style>td{x:1}</style><table border=1><tr><th>In<th>Name</tr><tr><td class=a>2026-11-03&nbsp;17:32</td><td>Tom &amp; <b>Al</b></td></tr></table></html>'));
  assert.deepEqual(sheet.rows, [['In', 'Name'], ['2026-11-03 17:32', 'Tom & Al']]);
  await assert.rejects(Excel.read(new Uint8Array([0xD0, 0xCF, 0x11, 0xE0]).buffer), /unknown/);
  await assert.rejects(Excel.read(bytes('hello')), /unknown/);
});

test('Excel 97 to 2003: texts in two alphabets, dates and numbers', async () => {
  const b = fs.readFileSync(path.join(__dirname, 'files/old.xls'));
  const [sheet, ...more] = await Excel.read(b.buffer.slice(b.byteOffset, b.byteOffset + b.length)), p2 = n => String(n).padStart(2, '0');
  assert.deepEqual([sheet.name, more.length, sheet.rows.length, sheet.rows[0]], ['حضور', 0, 401, ['Name', 'In', 'Hours']]);
  // Long enough that the list of texts runs over into a second record, cut in the middle of a word.
  for (let i = 0; i < 400; i++) assert.deepEqual(sheet.rows[i + 1], [i % 2 ? `موظف رقم ${i} — long enough to spill over` : `Plain name number ${i} of the list`, `2026-11-${p2(1 + i % 28)} ${p2(7 + i % 3)}:${p2(i % 60)}:00`, String(i / 4)]);
});

test('a new column goes into the same workbook, after everything, with room and the same look', async () => {
  const sheet = '<worksheet><dimension ref="A1:B3"/><cols><col min="1" max="2" width="9"/><col min="3" max="16384" width="5" hidden="1"/></cols><sheetData>' +
    '<row r="1" spans="1:2"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2" s="1"><v>46329.25</v></c><c r="B2"><f>1+1</f><v>2</v></c></row><row r="3"><c r="A3" s="1"><v>46330</v></c></row><row r="4"/></sheetData><mergeCells><mergeCell ref="B2:C3"/></mergeCells></worksheet>';
  const file = book(sheet), wall = t => Date.parse(t + 'Z');
  const out = await Excel.addColumns(file, [{ path: 'xl/worksheets/sheet1.xml', columns: [
    { like: 0, both: false, head: 0, cells: ['Time <fixed>', '2026-11-03 01:00:00', '2026-11-03 19:00:00', ''], walls: [NaN, wall('2026-11-03T01:00:00'), wall('2026-11-03T19:00:00'), NaN] },
    { like: 0, both: true, head: 0, cells: ['Both', '2026-11-03 01:00:00', '', ''], walls: [NaN, wall('2026-11-03T01:00:00'), NaN, NaN] }] }]);
  const [again] = await Excel.read(out.buffer), xml = Buffer.from(out).toString('latin1');
  assert.deepEqual(again.rows, [['Time', '', '', 'Time <fixed>', 'Both'], ['2026-11-03 06:00:00', '2', '', '2026-11-03 01:00:00', '2026-11-03 01:00:00'], ['2026-11-04 00:00:00', '', '', '2026-11-03 19:00:00', ''], ['', '', '', '', '']]);
  assert.ok(xml.includes('xl/workbook.xml'));
  const parts = await Excel.read(file);
  assert.equal(parts[0].rows[1][1], '2', 'the file that was given is left as it was');
});

test('a phone whose browser cannot unpack or pack still opens and saves a workbook', async () => {
  const zlib = require('zlib'), kept = [globalThis.DecompressionStream, globalThis.CompressionStream];
  const files = level => ({ '[Content_Types].xml': '<Types/>', 'xl/workbook.xml': '<workbook><sheets><sheet name="S" r:id="r1"/></sheets></workbook>', 'xl/_rels/workbook.xml.rels': '<Relationships><Relationship Id="r1" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': '<worksheet><sheetData>' + Array.from({ length: level }, (_, i) => `<row r="${i + 1}"><c r="A${i + 1}" t="inlineStr"><is><t>${i ? '2026-11-0' + (1 + i % 9) + ' 1' + i % 10 + ':3' + i * 7 % 10 : 'When'}</t></is></c><c r="B${i + 1}"><v>${Math.sin(i)}</v></c></row>`).join('') + '</sheetData></worksheet>' });
  const zip = require('./zip.js');
  for (const rows of [2, 40, 3000]) {
    const data = zip(files(rows)), want = await Excel.read(data);
    globalThis.DecompressionStream = globalThis.CompressionStream = undefined;
    try {
      assert.deepEqual(await Excel.read(data), want);
      const out = await Excel.addColumns(data, [{ path: 'xl/worksheets/sheet1.xml', columns: [{ like: 0, head: 0, cells: want[0].rows.map((r, i) => i ? 'x' + i : 'New'), walls: want[0].rows.map(() => NaN) }] }]);
      const again = await Excel.read(out);
      assert.deepEqual([again[0].rows.length, again[0].rows[0][2], again[0].rows[1][2]], [rows, 'New', 'x1']);
    } finally { [globalThis.DecompressionStream, globalThis.CompressionStream] = kept; }
  }
  // Every way of packing that exists: none, fixed codes, codes of its own, and long repeats.
  const wrap = (raw, options) => { const d = zlib.deflateRawSync(raw, options); return d; };
  for (const raw of [Buffer.from(''), Buffer.from('a'), Buffer.from('ab'.repeat(70000)), require('crypto').randomBytes(70000), Buffer.from(Array.from({ length: 50000 }, (_, i) => i * i % 251))])
    for (const options of [{ level: 0 }, { level: 1 }, { level: 9 }, { strategy: zlib.constants.Z_FIXED }, { strategy: zlib.constants.Z_HUFFMAN_ONLY }]) assert.ok(Buffer.from(Excel.inflate(wrap(raw, options), raw.length)).equals(raw));
  assert.throws(() => Excel.inflate(Buffer.from([0xff, 0xff, 0xff]), 10));
});
