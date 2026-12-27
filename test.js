/* Run with: node test.js */
const assert = require('assert');
const X = require('./core.js');

let passed = 0;
function test(name, fn) {
  try {
    fn();
    passed++;
    console.log('ok   ' + name);
  } catch (err) {
    console.error('FAIL ' + name);
    console.error('     ' + err.message);
    process.exitCode = 1;
  }
}

const sample = [
  'customer_id,zip,phone,invoice_no,opened_on,amount,notes',
  '00123,01234,+1 (415) 555-0134,1000000000000000123,2026-01-05,1240.50,"Called twice, no answer"',
  '00871,02139,+1 (617) 555-0199,1000000000000000444,2026-01-06,89.00,',
  '00042,30301,+1 (303) 555-0110,1000000000000000781,2026-01-07,3120.75,"Left a note with reception"'
].join('\n');

test('finds the comma delimiter', () => {
  assert.strictEqual(X.detectDelimiter(sample), ',');
});

test('finds a semicolon delimiter', () => {
  assert.strictEqual(X.detectDelimiter('a;b;c\n1;2;3'), ';');
});

test('parses quoted fields that contain the delimiter', () => {
  const out = X.parseCSV('a,b\n"one, two",3');
  assert.deepStrictEqual(out.rows[1], ['one, two', '3']);
});

test('parses quoted fields that contain a newline', () => {
  const out = X.parseCSV('a,b\n"line one\nline two",3');
  assert.strictEqual(out.rows.length, 2);
  assert.strictEqual(out.rows[1][0], 'line one\nline two');
});

test('unescapes doubled quotes', () => {
  const out = X.parseCSV('a\n"she said ""hi"""');
  assert.strictEqual(out.rows[1][0], 'she said "hi"');
});

test('strips a byte order mark', () => {
  const out = X.parseCSV('\uFEFFa,b\n1,2');
  assert.strictEqual(out.rows[0][0], 'a');
});

test('spots a leading zero', () => {
  assert.deepStrictEqual(X.inspectValue('01234'), ['leading zero']);
});

test('spots a number longer than Excel keeps', () => {
  assert.ok(X.inspectValue('1000000000000000123').includes('more digits than Excel keeps'));
});

test('spots a date written with slashes', () => {
  assert.ok(X.inspectValue('05/01/2026').includes('looks like a date'));
});

test('spots a formula start', () => {
  assert.ok(X.inspectValue('=SUM(A1:A9)').includes('starts like a formula'));
});

test('does not flag a negative number as a formula', () => {
  assert.deepStrictEqual(X.inspectValue('-12.50'), []);
});

test('does not flag an ordinary number', () => {
  assert.deepStrictEqual(X.inspectValue('1240.50'), []);
});

test('does not call a date a phone number', () => {
  assert.deepStrictEqual(X.inspectValue('2026-01-05'), ['ISO date or timestamp']);
});

test('reads a protected field back through the parser', () => {
  const back = X.parseCSV('a,b\n="00123",x').rows[1][0];
  assert.strictEqual(back, '="00123"');
  assert.strictEqual(X.unprotectField(back), '00123');
});

test('flags stray spaces', () => {
  assert.ok(X.inspectValue(' Ana').includes('stray spaces'));
});

test('marks the id, zip, phone and invoice columns for protection', () => {
  const rows = X.parseCSV(sample).rows;
  const columns = X.analyseColumns(rows);
  const byName = {};
  columns.forEach(c => { byName[c.name] = c; });
  assert.strictEqual(byName.customer_id.protect, true);
  assert.strictEqual(byName.zip.protect, true);
  assert.strictEqual(byName.invoice_no.protect, true);
  assert.strictEqual(byName.phone.protect, true);
  assert.strictEqual(byName.amount.protect, false);
});

test('counts the affected cells in a column', () => {
  const rows = X.parseCSV(sample).rows;
  const columns = X.analyseColumns(rows);
  const zip = columns.find(c => c.name === 'zip');
  assert.strictEqual(zip.affected, 2);
});

test('wraps a protected value in the Excel text form', () => {
  assert.strictEqual(X.protectField('01234'), '="01234"');
});

test('reads a protected value back', () => {
  assert.strictEqual(X.unprotectField('="01234"'), '01234');
});

test('keeps quotes inside a protected value', () => {
  assert.strictEqual(X.unprotectField(X.protectField('a "b" c')), 'a "b" c');
});

test('quotes a field that contains the delimiter', () => {
  assert.strictEqual(X.quoteField('one, two', ','), '"one, two"');
});

test('leaves a plain field alone', () => {
  assert.strictEqual(X.quoteField('plain', ','), 'plain');
});

test('excel-us output protects the zero-padded columns', () => {
  const rows = X.parseCSV(sample).rows;
  const columns = X.analyseColumns(rows);
  const plan = X.planFor(columns, 'excel-us');
  const text = X.buildCSV(rows, plan);
  assert.ok(text.startsWith('\uFEFF'));
  assert.ok(text.includes('="01234"'));
  assert.ok(text.includes('="1000000000000000123"'));
  assert.ok(text.includes('1240.50'));
});

test('excel-eu output uses semicolons', () => {
  const rows = X.parseCSV(sample).rows;
  const columns = X.analyseColumns(rows);
  const plan = X.planFor(columns, 'excel-eu');
  const text = X.buildCSV(rows, plan);
  const firstLine = text.replace(/^\uFEFF/, '').split('\r\n')[0];
  assert.strictEqual(firstLine.split(';').length, 7);
});

test('plain output leaves every value as written', () => {
  const rows = X.parseCSV(sample).rows;
  const columns = X.analyseColumns(rows);
  const plan = X.planFor(columns, 'plain');
  const text = X.buildCSV(rows, plan);
  assert.ok(!text.includes('="'));
  assert.ok(!text.startsWith('\uFEFF'));
});

test('protected output reads back as the original value', () => {
  const rows = X.parseCSV(sample).rows;
  const columns = X.analyseColumns(rows);
  const text = X.buildCSV(rows, X.planFor(columns, 'excel-us'));
  const back = X.parseCSV(text).rows;
  for (let r = 1; r < rows.length; r++) {
    for (let c = 0; c < rows[r].length; c++) {
      assert.strictEqual(X.unprotectField(back[r][c]), rows[r][c]);
    }
  }
});

test('the summary counts the rows it will write', () => {
  const rows = X.parseCSV(sample).rows;
  const columns = X.analyseColumns(rows);
  const summary = X.summarise(rows, columns, 'excel-us');
  assert.strictEqual(summary.rows, 3);
  assert.strictEqual(summary.columns, 7);
  assert.ok(summary.protectedCells > 0);
});

test('reads a UTF-16 file the way Excel writes one for Arabic', () => {
  const text = '\u0627\u0644\u0627\u0633\u0645';
  const bytes = new Uint8Array(2 + text.length * 2);
  bytes[0] = 0xFF; bytes[1] = 0xFE;
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    bytes[2 + i * 2] = code & 0xFF;
    bytes[3 + i * 2] = code >> 8;
  }
  const out = X.decodeBytes(bytes);
  assert.strictEqual(out.encoding, 'utf-16le');
  assert.strictEqual(out.text, text);
});

test('still guesses Windows-1256 for a page of Arabic bytes', () => {
  const out = X.decodeBytes(new Uint8Array([0xE3, 0xCD, 0xE3, 0xCF]));
  assert.strictEqual(out.encoding, 'windows-1256');
  assert.strictEqual(out.text, '\u0645\u062D\u0645\u062F');
});

console.log('\n' + passed + ' checks passed');
