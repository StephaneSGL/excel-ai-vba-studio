import assert from 'node:assert/strict';
import test from 'node:test';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { build } from 'esbuild';
import JSZip from 'jszip';

const root = resolve(import.meta.dirname, '..');
const require = createRequire(import.meta.url);
const messages = [];
globalThis.__expansionMessages = messages;
const bundled = await build({
    stdin: { contents: `export * from './excel_reader'; export * from './excel_writer';
        export * from './spreadsheet_limits'; export * from './excel_images';
        export { default as formulaCell } from './x-spreadsheet/core/cell';
        export { formulam } from './x-spreadsheet/core/formula';
        export { default as DataProxy } from './x-spreadsheet/core/data_proxy';
        export { parseTsvRows } from './x-spreadsheet/core/clipboard_text';
        export { default as ExcelJS } from '@cweijan/exceljs';`,
        resolveDir: resolve(root, 'src/react/view/excel'), loader: 'ts' },
    bundle: true, write: false, platform: 'node', format: 'cjs', logLevel: 'silent',
    plugins: [{ name: 'stub-editor-channel', setup(api) {
        api.onResolve({ filter: /util\/vscode$/ }, () => ({ path: 'channel', namespace: 'test' }));
        api.onLoad({ filter: /.*/, namespace: 'test' }, () => ({ contents:
            'export const handler = { emit: (...args) => globalThis.__expansionMessages.push(args) };' }));
    } }],
});
const module = { exports: {} };
globalThis.window = { devicePixelRatio: 1 };
new Function('module', 'exports', 'require', bundled.outputFiles[0].text)(module, module.exports, require);
const api = module.exports;
const { SPREADSHEET_LIMITS: limits, ExcelJS } = api;

test('formula previews prefer imported scalars and share limits across references', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Numbers');
    sheet.getCell('A1').value = { formula: 'B1+1', result: 7 };
    sheet.getCell('B1').value = '=1+2';
    const { sheets } = await api.readExcel(await workbook.xlsx.writeBuffer());
    const cells = sheets[0].rows[0].cells;
    let reads = 0;
    const render = (source, get = () => '1') => api.formulaCell.render(source, api.formulam,
        (x, y) => { reads++; return get(x, y); });
    assert.equal(render(cells[0]), 7);
    assert.equal(render(cells[1]), '=1+2');
    assert.equal(render({ ...cells[0], text: '=2*5' }), 10, 'edited formula must not use a stale cached result');
    assert.equal(api.formulaCell.render('=2*5', api.formulam, null, true), '=2*5');
    for (const formulaResult of [0, false, '']) assert.equal(render({ text: '=B1', formulaResult }), formulaResult);
    for (const formula of ['="unclosed', '=SUM(1,)', '=1+2)', '=2 3', '=SUM(B2:A1)', '=A100001', '=XFE1',
        '=SUM(A1:A1025)', '=' + '('.repeat(40) + '1' + ')'.repeat(40), '=' + '1+'.repeat(300) + '1',
        '="' + 'x'.repeat(8192) + '"']) {
        assert.equal(render(formula), formula);
    }
    assert.equal(reads, 0);
    assert.equal(render('=SUM($A$1:B2,3)*2'), 14);
    assert.equal(reads, 4);
    assert.equal(render('=IF(A1>=1,"a""b","c")'), 'a"b');
    assert.equal(render('=AVERAGE(MIN(2,3),MAX(3,4))'), 3);
    assert.equal(render('=IF(AND(1,OR(0,1)),CONCAT("A","b"),"c")'), 'Ab');
    assert.equal(render('=A1*2', () => cells[0]), 14);
    assert.equal(render('=A1', () => '=A1'), '=A1');
    assert.equal(render('=A1', (_, y) => '=A' + (y + 2)), '=A1');
    assert.ok(reads < 50);
    reads = 0;
    assert.equal(render('=SUM(A1:A600,A1:A600)'), '=SUM(A1:A600,A1:A600)');
    assert.equal(reads, 600);
    assert.equal(render('=CONCAT(A1:A2)', () => 'x'.repeat(32769)), '=CONCAT(A1:A2)');
});

test('reject invalid image positions at import, recovery and before coordinate sums', async () => {
    const anchor = { col: 0.5, row: 1, width: 10, height: 20 };
    const state = (...anchors) => [{ images: anchors.map(item => ({ anchor: item })) }];
    api.assertSpreadsheetState(state(anchor, { col: 1, row: 0, brRow: 2, brCol: 2.5 }));
    for (const change of [{ col: -1 }, { row: limits.rows }, { col: limits.columns }, { row: NaN }, { col: Infinity },
        { width: 0 }, { height: -1 }, { width: Infinity }, { height: 1e6 }, { col: '0' }]) {
        assert.throws(() => api.assertSpreadsheetState(state({ ...anchor, ...change })), /editor limit/);
    }
    for (const other of [{}, { brCol: 2 }, { brCol: 0, brRow: 1 }, { brCol: 1, brRow: limits.rows + 1 }]) {
        assert.throws(() => api.assertSpreadsheetState(state({ col: 0, row: 0, ...other })), /editor limit/);
    }
    assert.throws(() => api.assertSpreadsheetState(state(...Array(12).fill({ ...anchor, row: limits.rows - 1 }))), /editor limit/);
    assert.throws(() => api.assertSpreadsheetState(state(...Array(limits.images + 1).fill(anchor))), /editor limit/);
    const invalid = { nativeRow: limits.rows, get row() { assert.fail('native row must be checked first'); } };
    assert.throws(() => api.readWorksheetImages({ getImages: () => [{ range: { tl: invalid } }] }, {}), /editor limit/);
    const grid = new api.DataProxy('Numbers');
    assert.throws(() => grid.setData(state({ ...anchor, row: limits.rows })[0]), /editor limit/);
    assert.equal(grid.getImageDisplayRect(anchor).width, 10);
    grid.rows.sumHeight = () => assert.fail('must validate before walking coordinates');
    assert.throws(() => grid.getImageDisplayRect({ ...anchor, row: limits.rows }), /editor limit/);
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Images');
    const id = workbook.addImage({ buffer: Buffer.from([1, 2, 3]), extension: 'png' });
    sheet.addImage(id, { tl: { col: 0, row: 0 }, ext: { width: 10, height: 20 } });
    sheet.addImage(id, 'B2:C3');
    const data = await workbook.xlsx.writeBuffer();
    const original = await api.readExcel(data);
    assert.equal(original.sheets[0].images[0].anchor.width, 10);
    assert.equal(original.sheets[0].images[1].anchor.brCol, 3);
    const zip = await JSZip.loadAsync(data);
    const path = 'xl/drawings/drawing1.xml';
    const xml = await zip.file(path).async('string');
    assert.match(xml, /<xdr:row>0</);
    for (const row of ['100001', '-1', 'NaN', '1.2']) {
        zip.file(path, xml.replace('<xdr:row>0<', '<xdr:row>' + row + '<'));
        await assert.rejects(api.readExcel(await zip.generateAsync({ type: 'arraybuffer' })), /editor limit/);
    }
});

test('CSV, TSV and clipboard text and HTML keep formula-like literals inert and numbers numeric', async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('Values');
    sheet.addRow(['=1+2', ' +3', '-label', '@name', '\u200b=1', "'=1", 'plain', -42, '-42', { formula: '1+1', result: 2 }]);
    const { sheets } = await api.readExcel(await workbook.xlsx.writeBuffer());
    const expected = ["'=1+2", "' +3", "'-label", "'@name", "'\u200b=1", "'=1", 'plain', '-42', "'-42", "'=1+1"];
    const spreadsheet = { getData: () => sheets };
    for (const ext of ['csv', 'tsv']) {
        for (const save of [api.exportSaveAs, api.export_xlsx]) {
            await save(spreadsheet, ext);
            const bytes = Uint8Array.from(messages.pop()[1].content);
            assert.equal(new TextDecoder().decode(bytes), expected.join(ext === 'csv' ? ',' : '\t'));
        }
    }
    const grid = new api.DataProxy('Numbers');
    Object.entries(sheets[0].rows[0].cells).forEach(([ci, cell]) => grid.rows.setCell(0, +ci, cell));
    grid.rows.setCell(0, expected.length, { text: '\t\r\n+3' });
    grid.selector.range.eci = expected.length;
    const output = {};
    grid.copyToSystemClipboard({ clipboardData: { clearData() {}, setData(type, value) { output[type] = value; } }, preventDefault() {} });
    assert.deepEqual(api.parseTsvRows(output['text/plain']), [[...expected, "'\t\r\n+3"]]);
    for (const item of expected) assert.ok(output['text/html'].includes('>' + item + '</td>'), item);
    const typed = new ExcelJS.Workbook();
    await typed.xlsx.load(await api.buildExcelWorkbookBuffer(sheets));
    assert.equal(typed.worksheets[0].getCell('A1').value, '=1+2');
    assert.equal(typed.worksheets[0].getCell('H1').value, -42);
    assert.equal(typed.worksheets[0].getCell('J1').formula, '1+1');
    const csv = await api.readCSV(new TextEncoder().encode('=1+2,"plain\r+3"').buffer);
    await api.export_xlsx({ getData: () => csv.sheets }, 'csv');
    assert.equal(new TextDecoder().decode(Uint8Array.from(messages.pop()[1].content)), '"\'=1+2","plain\r+3"');
    const converted = new ExcelJS.Workbook();
    await converted.xlsx.load(await api.buildExcelWorkbookBuffer(csv.sheets));
    assert.equal(converted.worksheets[0].getCell('A1').value, '=1+2');
});
