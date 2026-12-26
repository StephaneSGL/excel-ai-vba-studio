import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { build } from 'esbuild';
import JSZip from 'jszip';

// All input is synthesized in memory. Never read user workbooks/delimited files.
const root = resolve(import.meta.dirname, '..');
const require = createRequire(import.meta.url);
const readerSource = await readFile(resolve(root, 'src/react/view/excel/excel_reader.ts'), 'utf8');
const bundled = await build({
    stdin: {
        contents: `${readerSource}\nexport { convertSheetJsWorksheet };\nexport { initializeNativeEditSheets } from './native_edit_diff';\nexport * from './spreadsheet_limits';\nexport { default as ExcelJS } from '@cweijan/exceljs';`,
        resolveDir: resolve(root, 'src/react/view/excel'), loader: 'ts',
    },
    bundle: true, write: false, platform: 'node', format: 'cjs', logLevel: 'silent',
});
const module = { exports: {} };
new Function('module', 'exports', 'require', bundled.outputFiles[0].text)(module, module.exports, require);
const reader = module.exports;
const { SPREADSHEET_LIMITS: limits } = reader;
const XLSX = require('xlsx');
const encode = text => new TextEncoder().encode(text).buffer;

let coordinateVisits = 0;
const utils = { ...XLSX.utils, encode_cell(position) { coordinateVisits++; return XLSX.utils.encode_cell(position); } };
const sparse = reader.convertSheetJsWorksheet({
    '!ref': 'A1:IV65536', A1: { v: 'start' }, IV65536: { v: 'end' },
}, utils);
assert.equal(coordinateVisits, 0, 'sparse XLS conversion must not scan the used-range rectangle');
assert.equal(sparse.rows[65535].cells[255].text, 'end', 'far sparse cells must survive');
assert.equal(Object.keys(sparse.rows).length, 3);
assert.throws(() => reader.convertSheetJsWorksheet({ '!ref': 'A1', A100001: { v: 'out of bounds' } }, utils), /editor limit/);
assert.throws(() => reader.convertSheetJsWorksheet({
    '!ref': 'A1', A1: { v: 'x' }, '!merges': [{ s: { r: 0, c: 0 }, e: { r: 65535, c: 255 } }],
}, utils), /editor limit/);
let encodedMerges = 0;
assert.throws(() => reader.convertSheetJsWorksheet({
    '!ref': 'A1', A1: { v: 'x' }, '!merges': Array(limits.merges + 1).fill({ s: { r: 0, c: 0 }, e: { r: 0, c: 0 } }),
}, { ...utils, encode_range(range) { encodedMerges++; return utils.encode_range(range); } }), /editor limit/);
assert.equal(encodedMerges, 0, 'refuse oversized raw merge lists before mapping');

const actualXls = XLSX.write({ SheetNames: ['Legacy'], Sheets: { Legacy: {
    '!ref': 'A1:C3', A1: { t: 's', v: 'control' }, C3: { t: 'n', v: 7 },
} } }, { type: 'array', bookType: 'xls' });
const legacy = await reader.loadSheets(actualXls, '.xls');
assert.equal(legacy.sheets[0].rows[2].cells[2].text, '7');

for (const [source, delimiter, expected] of [
    ['name,value\nitem,7\n', ',', [['name', 'value'], ['item', '7']]],
    ['"a,b",value\r\n"line1\nline2","a""b"\r\n', ',', [['a,b', 'value'], ['line1\nline2', 'a"b']]],
    ['name\tvalue\nitem\t7', '\t', [['name', 'value'], ['item', '7']]],
    ['name;value\rtest;7\r', ';', [['name', 'value'], ['test', '7']]],
    ['name|value\nitem|7\n', '|', [['name', 'value'], ['item', '7']]],
    ['a,b,\nc,,', ',', [['a', 'b', ''], ['c', '', '']]],
    ['a\nb,c\n', ',', [['a', ''], ['b', 'c']]],
]) {
    const result = await reader.readCSV(encode(source));
    assert.equal(result.csvDelimiter, delimiter);
    for (let row = 0; row < expected.length; row++) {
        for (let column = 0; column < expected[row].length; column++) {
            assert.equal(result.sheets[0].rows[row]?.cells[column]?.text ?? '', expected[row][column]);
        }
    }
}
const leading = await reader.readCSV(encode('\r\n\nname,value\nitem,7\n'));
assert.equal(leading.sheets[0].rows.len, 4);
assert.equal(leading.sheets[0].rows[2].cells[0].text, 'name');
const emptyFields = await reader.readCSV(encode(','.repeat(1000)));
assert.equal(emptyFields.sheets[0].cols.len, 1001);
assert.deepEqual(Object.keys(emptyFields.sheets[0].rows[0].cells), ['0', '1000'], 'only the outer empty fields need storage');
await assert.rejects(reader.readCSV(encode(','.repeat(limits.columns))), /editor limit/);
await assert.rejects(reader.readCSV(encode('\t'.repeat(limits.columns))), /editor limit/);
await assert.rejects(reader.readCSV(encode(','.repeat(499) + '\n' + (','.repeat(499) + '\n').repeat(500))), /editor limit/);
await assert.rejects(reader.readCSV(encode('\n'.repeat(limits.rows + 1))), /editor limit/);
await assert.rejects(reader.readCSV(encode('x'.repeat(limits.decodedCharacters + 1))), /editor limit/);
await assert.rejects(reader.readCSV(encode('"unterminated')), /unterminated/);

const plain = [{ name: 'Normal', rows: { len: 2, 0: { cells: { 0: { text: 'ordinary' } } } }, cols: { len: 2 } }];
let loads = 0;
let loaded;
const adapter = { loadData(sheets) { loads++; loaded = sheets; }, getData() { return loaded; } };
const baseline = reader.initializeNativeEditSheets(adapter, plain);
assert.notEqual(baseline, plain);
assert.deepEqual(baseline, plain);
loads = 0;
assert.throws(() => reader.initializeNativeEditSheets(adapter, plain, [{ name: 'Too big', rows: { len: limits.rows + 1 } }]), /editor limit/);
assert.equal(loads, 0, 'reject recovery data before any grid mutation');
assert.throws(() => reader.assertSpreadsheetState(Array.from({ length: limits.sheets + 1 }, () => plain[0])), /editor limit/);
assert.throws(() => reader.assertSpreadsheetState([{ name: 'Bad metadata', styles: [{ nested: 'x'.repeat(limits.stateCharacters + 1) }] }]), /editor limit/);

const { ExcelJS } = reader;
const workbook = new ExcelJS.Workbook();
const sheet = workbook.addWorksheet('Macros preserved');
sheet.getCell('A1').value = 'ordinary';
sheet.getCell('B2').value = { formula: '1+2', result: 3 };
sheet.getCell('C3').font = { bold: true }; // styled empty cell must survive sparse traversal
sheet.getRow(4).height = 22;
sheet.mergeCells('D1:E2');
const bytes = await workbook.xlsx.writeBuffer();
const zip = await JSZip.loadAsync(bytes);
zip.file('xl/vbaProject.bin', 'synthetic opaque VBA project');
const xlsm = await zip.generateAsync({ type: 'uint8array' });
const before = Uint8Array.from(xlsm);
const control = await reader.loadSheets(xlsm.buffer, '.xlsm');
assert.equal(control.sheets[0].rows[0].cells[0].text, 'ordinary');
assert.equal(control.sheets[0].rows[1].cells[1].text, '=1+2');
assert.notEqual(control.sheets[0].rows[2].cells[2].style, undefined);
assert.equal(control.sheets[0].rows[3].height, 29);
assert.deepEqual(control.sheets[0].merges, ['D1:E2']);
assert.deepEqual(xlsm, before, 'reader never changes macro-enabled source bytes');

const originalXml = await zip.file('xl/worksheets/sheet1.xml').async('string');
for (const ref of ['A1:IV65536', 'A1:IV&#54;5536']) {
    zip.file('xl/worksheets/sheet1.xml', originalXml.replace('ref="D1:E2"', `ref="${ref}"`));
    await assert.rejects(reader.readExcel((await zip.generateAsync({ type: 'uint8array' })).buffer), /editor limit/);
}
zip.file('xl/worksheets/sheet1.xml', originalXml.replace('ref="D1:E2"', 'note=" ref=\'A1\'" ref="A1:IV65536"'));
await assert.rejects(reader.readExcel((await zip.generateAsync({ type: 'uint8array' })).buffer), /editor limit/);
zip.file('xl/worksheets/sheet1.xml', originalXml);
for (const alias of ['copy/xl/worksheets/sheet2.xml', 'xl/worksheets/sheet2.xml.bin']) {
    zip.file(alias, originalXml.replace('ref="D1:E2"', 'ref="A1:IV65536"'));
    await assert.rejects(reader.readExcel((await zip.generateAsync({ type: 'uint8array' })).buffer), /ambiguous worksheet/);
    zip.remove(alias);
}
console.log('Spreadsheet resource limits passed: sparse XLS, bounded delimited parsing, OOXML merges, XLSM controls, and recovery/clone guards.');
