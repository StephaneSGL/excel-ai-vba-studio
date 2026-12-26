import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { build } from 'esbuild';
import JSZip from 'jszip';

// Only small, synthetic workbooks are loaded. Oversized ranges are rejected
// before ExcelJS can expand them; no user spreadsheet or CSV is opened.
const root = resolve(import.meta.dirname, '..');
const require = createRequire(import.meta.url);
const messages = [];
globalThis.__expansionMessages = messages;
const bundled = await build({
    stdin: { contents: `export * from './excel_reader'; export * from './excel_writer';
        export * from './excel_validation'; export * from './spreadsheet_limits'; export * from './excel_images';
        export { StyleRegistry } from './excel_styles';
        export { OdsSemanticBudget } from './ods_limits';
        export { buildNativeExcelEditPlan } from './native_edit_diff';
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
new Function('module', 'exports', 'require', bundled.outputFiles[0].text)(module, module.exports, require);
const api = module.exports;
const { SpreadsheetBudget, SPREADSHEET_LIMITS: limits, ExcelJS } = api;
const inspectSheet = xml => api.inspectWorksheetSemantics(`<worksheet>${xml}</worksheet>`, new SpreadsheetBudget());
const inspectName = (text, name = 'Example') => api.inspectWorkbookSemantics(
    `<workbook><definedNames><definedName name="${name}">${text}</definedName></definedNames></workbook>`, new SpreadsheetBudget());

for (const refs of ['A1:XFD100000', 'A1:XFD&#49;00000', 'A1:A100000 B1:B100000 C1:C100000', 'A1:A100000&#x9;B1:B100000&#10;C1:C100000']) {
    assert.throws(() => inspectSheet(`<dataValidations><dataValidation sqref="${refs}"/></dataValidations>`), /editor limit/);
}
assert.throws(() => inspectSheet('<dataValidation note=" sqref=\'A1\'" sqref="A1:XFD100000"/>'), /editor limit/);
inspectSheet('<dataValidation sqref="A1:B2 D4:D5"/>');
for (const reference of [
    'Control!$A$1:$XFD$100000', "'Comma, sheet'!$A$1:$XFD$100000",
    'Control!&#36;A&#36;1:&#36;XFD&#36;100000',
    '<![CDATA[Control!$A$1:$XFD$100000]]>',
    'Control!$A$1:$A$100000,Control!$B$1:$B$100000,Control!$C$1:$C$100000',
    'Control!$A$1:$A$99999999999999999999999999999999999',
    'Control!$A$1:$XFD$100000:ignored',
]) assert.throws(() => inspectName(reference), /editor limit/);
inspectName("'Comma, sheet'!$A$1:$B$2,Control!$C$3");
inspectName('SUM($A$1)', 'FormulaName');
inspectName('Control!$A$1:$XFD$1048576', '_xlnm.Print_Area');
inspectName('Control!$1:$1048576', '_xlnm.Print_Titles');

// A tiny real workbook proves compatibility and exercises the entry point.
const book = new ExcelJS.Workbook();
const ws = book.addWorksheet('Control');
ws.getCell('A1').value = 'ordinary';
ws.getCell('B2').value = { formula: '1+2', result: 3 };
ws.getCell('C3').font = { bold: true };
ws.dataValidations.add('A1:B2', { type: 'list', allowBlank: true, formulae: ['"one,two"'] });
book.definedNames.add('Control!$A$1:$B$2', 'SmallRange');
const zip = await JSZip.loadAsync(await book.xlsx.writeBuffer());
zip.file('xl/vbaProject.bin', 'synthetic opaque project');
zip.file('xl/vbaProjectSignature.bin', 'synthetic opaque signature');
const originalSheet = await zip.file('xl/worksheets/sheet1.xml').async('string');
const originalBook = await zip.file('xl/workbook.xml').async('string');
const bytes = await zip.generateAsync({ type: 'uint8array' });
const before = Uint8Array.from(bytes);
const result = await api.loadSheets(bytes.buffer, '.xlsm');
assert.equal(result.sheets[0].rows[1].cells[1].text, '=1+2');
assert.notEqual(result.sheets[0].rows[2].cells[2].style, undefined);
assert.deepEqual(result.sheets[0].validations[0].refs, ['A1:B2']);
assert.deepEqual(bytes, before, 'reading never edits VBA/signature source bytes');
zip.file('xl/worksheets/sheet1.xml', originalSheet.replace('sqref="A1:B2"', 'sqref="A1:XFD100000"'));
await assert.rejects(api.readExcel((await zip.generateAsync({ type: 'uint8array' })).buffer), /editor limit/);
zip.file('xl/worksheets/sheet1.xml', originalSheet);
zip.file('xl/workbook.xml', originalBook.replace('Control!$A$1:$B$2', 'Control!$A$1:$XFD$100000'));
await assert.rejects(api.readExcel((await zip.generateAsync({ type: 'uint8array' })).buffer), /editor limit/);

// Many distinct sparse validation groups must remain linear to inspect.
let reads = 0;
const model = {};
for (let i = 0; i < 50; i++) {
    const dv = { type: 'list', formulae: ['"one,two"'] };
    for (const row of [i * 3 + 1, i * 3 + 3]) Object.defineProperty(model, `A${row}`, {
        enumerable: true, get() { reads++; return dv; },
    });
}
assert.equal(api.readWorksheetValidations({ dataValidations: { model } }).length, 100);
assert.equal(reads, 100, 'do not rescan all cells once per sparse group');

const registry = new api.StyleRegistry();
const stringify = JSON.stringify;
let serializations = 0;
JSON.stringify = (...args) => { serializations++; return stringify(...args); };
try {
    for (let index = 0; index < 50; index++) assert.equal(registry.add({ font: { name: `Font${index}` } }), index);
    for (let index = 0; index < 50; index++) assert.equal(registry.add({ font: { name: `Font${index}` } }), index);
    assert.equal(serializations, 100, 'style deduplication serializes each incoming style only once');
    assert.equal(registry.getStyles().length, 50);
} finally { JSON.stringify = stringify; }

// Shared source metadata must be charged for every materialized use. The
// budget is prefilled to test rejection without constructing a large image.
const imageBudget = new SpreadsheetBudget();
imageBudget.metadataSize(limits.stateCharacters - 8);
const originalBtoa = globalThis.btoa;
let encodings = 0;
globalThis.btoa = value => { encodings++; return originalBtoa(value); };
try {
    assert.throws(() => api.mediaToSheetImageData({ extension: 'png', buffer: Uint8Array.of(1, 2, 3, 4, 5, 6, 7) }, imageBudget), /editor limit/);
    assert.equal(encodings, 0, 'charge base64 representation before converting binary');
    const sharedMedia = { extension: 'png', buffer: Uint8Array.of(1, 2, 3) };
    const sharedBudget = new SpreadsheetBudget();
    sharedBudget.metadataSize(limits.stateCharacters - 4);
    const image = { imageId: 0, range: { tl: { col: 0, row: 0 }, ext: { width: 64, height: 64 } } };
    assert.throws(() => api.readWorksheetImages({ getImages: () => [image, image] }, { getImage: () => sharedMedia }, sharedBudget), /editor limit/);
    assert.equal(encodings, 1, 'only first use fits; shared media does not bypass aggregate budget');
} finally { globalThis.btoa = originalBtoa; }

const plain = [{ name: 'Control', rows: { len: 2, 0: { cells: { 0: { text: 'a,b' }, 1: { text: 'ordinary' } } }, 1: { cells: { 0: { text: 'line\nbreak' } } } }, cols: { len: 2 } }];
for (const field of ['styles', 'merges']) {
    assert.throws(() => api.assertSpreadsheetState([{ [field]: new Array(limits.stateNodes + 1) }]), /editor limit/);
}
assert.throws(() => api.assertSpreadsheetState([{ rows: { len: 1, '-1': { cells: {} } } }]), /editor limit/);
const excessive = [{ ...plain[0], styles: new Array(limits.stateNodes + 1) }];
assert.throws(() => api.buildNativeExcelEditPlan(plain, excessive), /editor limit/);
await assert.rejects(api.buildExcelWorkbookBuffer(excessive), /editor limit/);
const repeatedStyleRows = { len: 1025 };
for (let row = 0; row < 1025; row++) repeatedStyleRows[row] = { cells: { 0: { text: 'x', style: 0 } } };
const repeatedStyle = [{ rows: repeatedStyleRows, styles: [{ font: { name: 'x'.repeat(64 * 1024) } }] }];
await assert.rejects(api.buildExcelWorkbookBuffer(repeatedStyle), /expanded metadata characters/, 'small shared style state must not multiply into unbounded serialization');
const sparse = [{ name: 'Sparse', rows: { len: 65536, 0: { cells: { 0: { text: 'start' } } }, 65535: { cells: { 255: { text: 'end' } } } }, cols: { len: 256 } }];
for (const ext of ['csv', 'tsv', 'xls', 'ods']) {
    await assert.rejects(api.exportSaveAs({ getData: () => sparse }, ext), /dense export area/);
}
assert.equal(messages.length, 0, 'blocked exports must emit no save message');
const sparseRoundtrip = await api.readExcel((await api.buildExcelWorkbookBuffer(sparse)).buffer);
assert.equal(sparseRoundtrip.sheets[0].rows[65535].cells[255].text, 'end', 'sparse XLSX saving remains available');
const sparseRows = { len: 200 };
for (let i = 0; i < 200; i++) sparseRows[i] = { cells: { 16383: { text: 'x' } } };
await assert.rejects(api.exportSaveAs({ getData: () => [{ rows: sparseRows }] }, 'csv'), /dense export area/);
await assert.rejects(api.exportSaveAs({ getData: () => [{ rows: { len: 1, 0: { cells: { 256: { text: 'cannot truncate' } } } } }] }, 'xls'), /cannot preserve/);
await assert.rejects(api.buildExcelWorkbookBuffer([{ ...plain[0], tables: [{ name: 'Large', rangeRef: 'A1:XFD100000' }] }]), /editor limit/);
await api.exportSaveAs({ getData: () => plain }, 'csv');
const csvMessage = messages.at(-1);
assert.equal(csvMessage[0], 'saveAs');
const csvPayload = csvMessage[1].content;
assert.match(new TextDecoder().decode(Uint8Array.from(csvPayload)), /"a,b",ordinary\n"line\nbreak",/);
// Both save paths use SheetJS's rectangular range, including empty outer fields.
for (const [ext, source, expected = source] of [
    ['csv', ',A,\n,B,'],
    ['tsv', '\tA\t\n\tB\t'],
    ['csv', ',,,'],
    ['tsv', '\t\t'],
    ['csv', ',left,\n,right,,,\n,end', ',left,,,\n,right,,,\n,end,,,'],
    ['tsv', '\t\n\tvalue\t\n\t', '\t\t\n\tvalue\t\n\t\t'],
]) {
    const parsed = await api.loadSheets(new TextEncoder().encode(source).buffer, ext);
    const grid = { getData: () => parsed.sheets };
    await api.export_xlsx(grid, ext, 'utf8', undefined, parsed.csvDelimiter);
    await api.exportSaveAs(grid, ext, 'utf8', parsed.csvDelimiter);
    const saved = messages.slice(-2);
    assert.deepEqual(saved.map(([event]) => event), ['save', 'saveAs']);
    for (const [event, payload] of saved) {
        assert.equal(new TextDecoder().decode(Uint8Array.from(payload.content)), expected, `${event} ${ext} bounds`);
    }
}
const wide = await api.readCSV(new TextEncoder().encode(','.repeat(1000) + '\n,'.repeat(2000)).buffer);
const previousMessages = messages.length;
await assert.rejects(api.exportSaveAs({ getData: () => wide.sheets }, 'csv'), /dense export area/);
assert.equal(messages.length, previousMessages, 'an oversized empty rectangle cannot be serialized');
const roundtrip = await api.readExcel((await api.buildExcelWorkbookBuffer(plain)).buffer);
assert.equal(roundtrip.sheets[0].rows[0].cells[0].text, 'a,b');

// ODS repetition syntax is expanded by SheetJS before its worksheet model
// exists. Test tiny positive repeats and preflight-only large declarations.
const XLSX = require('xlsx');
const odsSeed = XLSX.write({ SheetNames: ['Control'], Sheets: { Control: { '!ref': 'A1', A1: { t: 'n', v: 7 } } } }, { type: 'array', bookType: 'ods' });
const odsDocument = (body, styles = '') => `<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="Control">${body}</table:table></office:spreadsheet></office:body></office:document-content>`;
const odsBytes = async xml => {
    const archive = await JSZip.loadAsync(odsSeed);
    archive.file('content.xml', xml);
    return (await archive.generateAsync({ type: 'uint8array' })).buffer;
};
const cellXml = '<table:table-cell office:value-type="float" office:value="7" table:number-columns-repeated="2"><text:p>7</text:p></table:table-cell>';
const ordinaryOds = odsDocument(`<table:table-row table:number-rows-repeated="3">${cellXml}</table:table-row><table:table-row table:number-rows-repeated="1048573"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>`);
const odsControl = await api.loadSheets(await odsBytes(ordinaryOds), '.ods');
assert.equal(odsControl.sheets[0].rows[2].cells[1].text, '7');
const mergedOds = await api.loadSheets(await odsBytes(odsDocument('<table:table-row><table:table-cell office:value-type="float" office:value="7" table:number-columns-spanned="2"><text:p>7</text:p></table:table-cell><table:covered-table-cell/></table:table-row>')), '.ods');
assert.deepEqual(mergedOds.sheets[0].merges, ['A1:B1']);
const outsideTable = odsDocument(`<table:table-row>${cellXml}</table:table-row>`).replace('</office:spreadsheet>', `<table:table-row table:number-rows-repeated="3">${cellXml}</table:table-row></office:spreadsheet>`);
await assert.rejects(api.loadSheets(await odsBytes(outsideTable), '.ods'), /ODS row outside worksheet/);
for (const rowAttr of ['table:number-rows-repeated="100001"', 'number-rows-repeated_alias="100001"', 'table:NUMBER-ROWS-REPEATED="100001"']) {
    const xml = odsDocument(`<table:table-row ${rowAttr}>${cellXml}</table:table-row>`);
    await assert.rejects(api.loadSheets(await odsBytes(xml), '.ods'), /editor limit/);
    await assert.rejects(api.loadSheets(await odsBytes(xml), '.xls'), /editor limit/, 'extension spoofing cannot skip ODS preflight');
}
for (const body of [
    '<table:table-row table:number-rows-repeated="500"><table:table-cell table:number-columns-repeated="501" office:value-type="float" office:value="7"><text:p>7</text:p></table:table-cell></table:table-row>',
    '<table:table-row><table:table-cell office:value-type="string"><text:p><text:s text:c="999999999"/></text:p></table:table-cell></table:table-row>',
    `<![CDATA[<table:table-row table:number-rows-repeated="100001">${cellXml}</table:table-row>]]>`,
    `<table:table-<!-- synthetic -->row table:number-rows-repeated="100001">${cellXml}</table:table-<!-- synthetic -->row>`,
]) await assert.rejects(api.loadSheets(await odsBytes(odsDocument(body)), '.ods'), /editor limit/);
for (const key of ['decimal-places', 'min-decimal-places', 'min-integer-digits', 'min-exponent-digits', 'min-numerator-digits', 'min-denominator-digits']) {
    const xml = odsDocument('', `<number:number-style style:name="Big"><number:number number:${key}="999999999"/></number:number-style>`);
    await assert.rejects(api.loadSheets(await odsBytes(xml), '.ods'), /editor limit/);
}
let mappedStyles = '<number:number-style style:name="Synth0"><number:number number:min-integer-digits="8"/></number:number-style>';
for (let i = 1; i <= 24; i++) mappedStyles += `<number:number-style style:name="Synth${i}"><style:map style:condition="value()&gt;=0" style:apply-style-name="Synth${i - 1}"/><style:map style:condition="value()&gt;=0" style:apply-style-name="Synth${i - 1}"/></number:number-style>`;
await assert.rejects(api.loadSheets(await odsBytes(odsDocument('', mappedStyles)), '.ods'), /editor limit/);
const separateStyles = await JSZip.loadAsync(odsSeed);
separateStyles.file('styles.xml', odsDocument('', mappedStyles));
await assert.rejects(api.loadSheets((await separateStyles.generateAsync({ type: 'uint8array' })).buffer, '.ods'), /editor limit/);
const aliasArchive = await JSZip.loadAsync(odsSeed);
aliasArchive.file('Root Entry/content.xml', odsDocument(`<table:table-row table:number-rows-repeated="100001">${cellXml}</table:table-row>`));
await assert.rejects(api.loadSheets((await aliasArchive.generateAsync({ type: 'uint8array' })).buffer, '.ods'), /ambiguous legacy ZIP part/);
const misleadingOds = await JSZip.loadAsync(odsSeed);
misleadingOds.remove('META-INF/manifest.xml');
misleadingOds.file('Index.zip', 'synthetic unsupported nested archive');
await assert.rejects(api.loadSheets((await misleadingOds.generateAsync({ type: 'uint8array' })).buffer, '.ods'), /unsupported legacy ZIP container/);
await assert.rejects(api.loadSheets(new TextEncoder().encode('<html><table><tr><td>7</td></tr></table></html>').buffer, '.xls'), /unsupported legacy workbook format/);
await assert.rejects(api.loadSheets(new TextEncoder().encode(ordinaryOds).buffer, '.ods'), /unsupported legacy workbook format/);
const disguisedOoxml = await JSZip.loadAsync(bytes);
disguisedOoxml.file('xl/worksheets/sheet1.xml', originalSheet.replace('sqref="A1:B2"', 'sqref="A1:XFD100000"'));
await assert.rejects(api.loadSheets((await disguisedOoxml.generateAsync({ type: 'uint8array' })).buffer, '.xls'), /editor limit/);

// Exercise the host recovery boundary, with an in-memory filesystem and only
// synthetic data. No actual workbook or recovery file is opened or written.
const backupState = { sheets: plain, sourceSha256: require('node:crypto').createHash('sha256').update('synthetic source').digest('hex') };
const host = { backupState, writes: [], sourceReads: 0, envelope: undefined };
globalThis.__expansionHost = host;
const hostBundle = await build({
    entryPoints: [resolve(root, 'src/provider/officeViewerProvider.ts')],
    bundle: true, write: false, platform: 'node', format: 'cjs', logLevel: 'silent',
    plugins: [{ name: 'isolated-recovery-host', setup(buildApi) {
        buildApi.onResolve({ filter: /^vscode$|^@\/common\/(?:extensionResource|fileSuffix|handler|reactApp)$|\/compress\/commonHandler$|\/handlers\/officeContent$/ }, args => ({ path: args.path, namespace: 'host-test' }));
        buildApi.onLoad({ filter: /.*/, namespace: 'host-test' }, args => ({ contents: args.path === 'vscode' ? `
            export class EventEmitter { event() {} fire() {} }
            export class CancellationError extends Error {}
            export const Uri = {parse: value => ({toString:()=>value}),joinPath: uri=>uri};
            export const workspace = {fs:{createDirectory: async()=>{},writeFile: async(uri,bytes)=>globalThis.__expansionHost.writes.push(bytes)}};
            export class Disposable {dispose(){} static from(){return new Disposable();}}
            export const window = {};
        ` : args.path.endsWith('officeContent') ? `
            export const readUriBytesWithLimit=async()=>new TextEncoder().encode(JSON.stringify(globalThis.__expansionHost.envelope));
            export const readUriBytes=async()=>{globalThis.__expansionHost.sourceReads++;return new TextEncoder().encode('synthetic source');};
        ` : `export class Handler {} export class ReactApp {} export const getReactWebviewResourceRoots=()=>[];
            export const getFileSuffix=()=>'.xlsx'; export const handleCommonEvent=()=>{};` }));
    } }],
});
const hostModule = { exports: {} };
new Function('module', 'exports', 'require', hostBundle.outputFiles[0].text)(hostModule, hostModule.exports, require);
const provider = new hostModule.exports.OfficeViewerProvider({});
const uri = { toString: () => 'synthetic:/workbook.xlsx' };
const document = { uri, getSession: () => ({ backup: async () => host.backupState }) };
const token = { isCancellationRequested: false };
host.backupState = { ...backupState, sheets: excessive };
await assert.rejects(provider.backupCustomDocument(document, { destination: uri }, token), /editor limit/);
assert.equal(host.writes.length, 0, 'oversized backup rejected before serialization/write');
host.backupState = backupState;
await provider.backupCustomDocument(document, { destination: uri }, token);
assert.equal(host.writes.length, 1, 'ordinary recovery backup remains supported');
host.envelope = { version: 1, documentUri: uri.toString(), sourceSha256: backupState.sourceSha256, sheets: [{ rows: { len: limits.rows + 1 } }] };
await assert.rejects(provider.openCustomDocument(uri, { backupId: 'synthetic:/backup' }, token), /editor limit/);
assert.equal(host.sourceReads, 0, 'bad recovery state rejected before touching the source');
host.envelope.sheets = plain;
const restored = await provider.openCustomDocument(uri, { backupId: 'synthetic:/backup' }, token);
assert.deepEqual(restored.restoredSheets, plain);
console.log('Spreadsheet expansion security passed: metadata preflight, linear validation collapse, serialization holes, native diffs, dense export bounds, and XLSM/formula/style controls.');
