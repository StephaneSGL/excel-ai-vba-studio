import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { mkdtemp, readFile, writeFile, rm, stat } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve, dirname } from 'node:path';
import { build } from 'esbuild';
import JSZip from 'jszip';

// All workbook bytes below are generated here; no user workbook is opened.
const root = resolve(import.meta.dirname, '..');
const require = createRequire(import.meta.url);
const temporary = await mkdtemp(join(tmpdir(), 'portable-editor-'));
const state = { destination: undefined, commands: [], errors: [], editorMessages: [] };
const uri = path => ({ scheme: 'file', fsPath: path, path, toString: () => `file://${path}` });
globalThis.__portableTest = { state, uri, readFile, writeFile, stat };

const vscodeStub = `
const test = globalThis.__portableTest;
export class CancellationTokenSource {
  token = { isCancellationRequested: false };
  cancel() { this.token.isCancellationRequested = true; }
  dispose() {}
}
export const Uri = { file: test.uri, joinPath: () => { throw new Error('Unexpected virtual path'); } };
export const FilePermission = { Readonly: 1 };
export const workspace = { fs: {
  readFile: uri => test.readFile(uri.fsPath),
  writeFile: (uri, bytes) => test.writeFile(uri.fsPath, bytes),
  stat: async uri => ({ size: (await test.stat(uri.fsPath)).size, permissions: 0 }),
} };
export const commands = { executeCommand: async (...args) => test.state.commands.push(args) };
export const window = {
  showSaveDialog: async () => test.state.destination,
  showWarningMessage: async message => test.state.errors.push(message),
  showErrorMessage: async message => test.state.errors.push(message),
};
export const env = { openExternal: async () => {} };
export const ViewColumn = { Active: 1, Beside: 2 };
`;

async function bundle(relative, contents) {
  const filename = join(root, relative || 'portable-test-entry.ts');
  const result = await build({
    ...(contents ? { stdin: { contents, resolveDir: root, loader: 'ts' } } : { entryPoints: [filename] }),
    bundle: true, write: false, format: 'cjs', platform: 'node',
    target: 'node20', logLevel: 'silent',
    plugins: [{ name: 'portable-test-stubs', setup(api) {
      api.onResolve({ filter: /^vscode$/ }, () => ({ path: 'vscode', namespace: 'test' }));
      api.onResolve({ filter: /util\/vscode$/ }, () => ({ path: 'webview', namespace: 'test' }));
      api.onLoad({ filter: /.*/, namespace: 'test' }, args => ({
        contents: args.path === 'vscode' ? vscodeStub : 'export const handler = { emit(type, content) { globalThis.__portableTest.state.editorMessages.push({ type, content }); } };',
      }));
    } }],
  });
  const module = { exports: {} };
  new Function('module', 'exports', 'require', '__filename', '__dirname', result.outputFiles[0].text)(
    module, module.exports, require, filename, dirname(filename),
  );
  return module.exports;
}

function createHandler() {
  const callbacks = new Map();
  return {
    panel: { title: '' }, events: [],
    on(name, fn) { callbacks.set(name, fn); return this; },
    emit(name, payload) { this.events.push({ name, payload }); },
    call(name, payload) { return callbacks.get(name)(payload); },
  };
}

try {
  const { ExcelJS } = await bundle(undefined, "export {default as ExcelJS} from '@cweijan/exceljs';");
  const { getPlatformCapabilities } = await bundle('src/common/platformCapabilities.ts');
  assert.equal(getPlatformCapabilities('linux', 'x64').nativeExcel, false);
  assert.equal(getPlatformCapabilities('linux', 'arm64').portableSpreadsheet, true);
  assert.equal(getPlatformCapabilities('win32', 'x64').nativeExcel, true);
  assert.equal(getPlatformCapabilities('win32', 'arm64').nativeExcel, false);

  const { createBlankWorkbookBytes } = await bundle('src/provider/newWorkbook.ts');
  const { getPortableXlsxPreservationIssue: issue } = await bundle('src/common/ooxmlPackageSignature.ts');
  const blank = await createBlankWorkbookBytes();
  assert.equal(await issue(blank), undefined, 'new workbook must be editable');
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('Synthetic');
  sheet.getCell('A1').value = 7;
  sheet.getCell('A2').value = true;
  sheet.getCell('A3').value = false;
  sheet.getCell('A4').value = '42';
  sheet.getCell('A5').value = '=not-a-formula';
  sheet.getCell('A6').value = new Date('2024-02-29T15:30:00.000Z');
  sheet.getCell('A6').numFmt = 'yyyy-mm-dd hh:mm';
  sheet.getCell('A7').value = { error: '#N/A' };
  sheet.getCell('B1').value = { formula: 'A1*2', result: 14 };
  sheet.getCell('B2').value = 'editable';
  sheet.getCell('B2').font = { bold: true };
  const simple = await workbook.xlsx.writeBuffer();
  assert.equal(await issue(simple), undefined, 'simple ExcelJS workbook must be editable');

  const reader = await bundle('src/react/view/excel/excel_reader.ts');
  const writer = await bundle('src/react/view/excel/excel_writer.ts');
  const loaded = await reader.readExcel(Uint8Array.from(simple).buffer);
  loaded.sheets[0].rows[1].cells[1].text = 'edited';
  const roundtrip = await writer.buildExcelWorkbookBuffer(loaded.sheets);
  assert.equal(await issue(roundtrip), undefined, 'portable writer output must remain editable');
  const reloaded = new ExcelJS.Workbook();
  await reloaded.xlsx.load(roundtrip);
  for (const address of ['A1', 'A2', 'A3', 'A4', 'A5', 'A6', 'A7', 'B1']) {
    assert.deepEqual(reloaded.worksheets[0].getCell(address).value, sheet.getCell(address).value, `${address} preserves its scalar/formula type`);
  }
  assert.equal(reloaded.worksheets[0].getCell('B2').value, 'edited');
  assert.equal(reloaded.worksheets[0].getCell('B2').font.bold, true);
  const formatted = await writer.buildExcelWorkbookBuffer([{
    name: 'Cells & formats', rows: { len: 1, 0: { cells: { 0: { text: '12', style: 0 } } } },
    cols: { len: 1 }, merges: [], styles: [{
      font: { name: 'Arial', size: 12, bold: true, italic: true },
      underline: true, strike: true, textwrap: true, color: '#337799', bgcolor: '#ddbb22',
      align: 'center', valign: 'middle', format: 'number', border: { left: ['thin', '#111111'] },
    }],
  }]);
  assert.equal(await issue(formatted), undefined, 'ordinary grid formatting must remain editable');

  for (const extension of ['xlsx', 'xlsm', 'xls', 'ods', 'csv', 'tsv']) {
    const spreadsheet = { getData: () => loaded.sheets };
    const requestId = `synthetic-save-${extension}`;
    await writer.export_xlsx(spreadsheet, extension, 'utf8', { requestId });
    assert.equal(state.editorMessages.at(-1).type, 'save');
    assert.equal(state.editorMessages.at(-1).content.requestId, requestId);
    assert.ok(Array.isArray(state.editorMessages.at(-1).content.content));
    await writer.exportSaveAs(spreadsheet, extension, 'utf8', ',', requestId);
    assert.equal(state.editorMessages.at(-1).type, 'saveAs');
    assert.equal(state.editorMessages.at(-1).content.requestId, requestId);
    assert.equal(state.editorMessages.at(-1).content.ext, extension);
  }

  const richBook = new ExcelJS.Workbook();
  richBook.addWorksheet('Rich').getCell('A1').value = {
    richText: [{ font: { bold: true }, text: '=1+1' }],
  };
  const richBytes = await richBook.xlsx.writeBuffer();
  assert.match(await issue(richBytes), /preservation.*r/i, 'rich text must not be silently flattened');
  const richLoaded = await reader.readExcel(Uint8Array.from(richBytes).buffer);
  const richExport = new ExcelJS.Workbook();
  await richExport.xlsx.load(await writer.buildExcelWorkbookBuffer(richLoaded.sheets));
  assert.equal(richExport.worksheets[0].getCell('A1').value, '=1+1', 'standalone export must never promote a literal label into a formula');
  const printedBook = new ExcelJS.Workbook();
  const printedSheet = printedBook.addWorksheet('Printed');
  printedSheet.getCell('A1').value = 'Synthetic';
  printedSheet.headerFooter = { oddHeader: 'Synthetic header', oddFooter: 'Synthetic footer' };
  const printedBytes = await printedBook.xlsx.writeBuffer();
  assert.match(await issue(printedBytes), /headerFooter/, 'print content requires preservation');

  const mutate = async (path, value) => {
    const zip = await JSZip.loadAsync(simple);
    zip.file(path, typeof value === 'function' ? value(await zip.file(path).async('string')) : value);
    return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  };
  const opaque = await mutate('xl/charts/chart1.xml', '<chart/>');
  const workbookRels = 'xl/_rels/workbook.xml.rels';
  const orphanZip = await JSZip.loadAsync(simple);
  const worksheetPath = 'xl/worksheets/sheet1.xml';
  orphanZip.file('xl/worksheets/sheet2.xml', await orphanZip.file(worksheetPath).async('string'));
  orphanZip.file('[Content_Types].xml', (await orphanZip.file('[Content_Types].xml').async('string'))
    .replace('</Types>', '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'));
  const orphan = await orphanZip.generateAsync({ type: 'uint8array' });
  assert.ok(await issue(orphan), 'unreferenced worksheet must be protected even with matching content type');
  const linked = new ExcelJS.Workbook();
  linked.addWorksheet('First').getCell('A1').value = { text: 'Example', hyperlink: 'https://example.com' };
  linked.addWorksheet('Second').getCell('B2').value = 42;
  assert.equal(await issue(await linked.xlsx.writeBuffer()), undefined, 'legitimate worksheets and hyperlink remain editable');
  for (const [label, part, edit] of [
    ['missing office document', '_rels/.rels', xml => xml.replace('xl/workbook.xml', 'xl/missing.xml')],
    ['missing target', workbookRels, xml => xml.replace('sheet1.xml', 'sheet3.xml')],
    ['relative traversal', workbookRels, xml => xml.replace('worksheets/sheet1.xml', '../xl/worksheets/sheet1.xml')],
    ['wrong role', workbookRels, xml => xml.replace('relationships/worksheet"', 'relationships/styles"')],
    ['duplicate target', workbookRels, xml => xml.replace('</Relationships>', '<Relationship Id="other" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>')],
    ['mismatched type', '[Content_Types].xml', xml => xml.replace('spreadsheetml.worksheet+xml', 'spreadsheetml.styles+xml')],
    ['unknown worksheet ID', 'xl/workbook.xml', xml => xml.replace(/r:id="[^"]+"/, 'r:id="missing"')],
    ['missing worksheet ID', 'xl/workbook.xml', xml => xml.replace(/ r:id="[^"]+"/, '')],
    ['orphan hyperlink', worksheetPath, xml => xml.replace('</worksheet>', '<hyperlinks><hyperlink ref="A1" r:id="missing"/></hyperlinks></worksheet>')],
    ['password-protected sheet', worksheetPath, xml => xml.replace('</sheetData>', '</sheetData><sheetProtection password="ABCD" sheet="1"/>')],
    ['custom theme color', 'xl/theme/theme1.xml', xml => xml.replace('4F81BD', 'ABCDEF')],
    ['company', 'docProps/app.xml', xml => xml.replace('<Company>', '<Company>Example')],
    ['title', 'docProps/core.xml', xml => xml.replace('<dc:title>', '<dc:title>Example')],
    ['unknown property', 'docProps/app.xml', xml => xml.replace('</Properties>', '<futureProperty/></Properties>')],
    ['custom named style', 'xl/styles.xml', xml => xml.replace('name="Normal"', 'name="Custom"')],
    ['rotated alignment', 'xl/styles.xml', xml => xml.replace('xfId="0"/>', 'xfId="0"><alignment textRotation="90"/></xf>')],
  ]) {
    const changed = await mutate(part, xml => {
      const after = edit(xml);
      assert.notEqual(after, xml, `fixture must exercise ${label}`);
      return after;
    });
    assert.ok(await issue(changed), label);
  }
  const calc = await JSZip.loadAsync(simple);
  calc.file('xl/calcChain.xml', '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/></calcChain>');
  calc.file('[Content_Types].xml', (await calc.file('[Content_Types].xml').async('string')).replace('</Types>',
    '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>'));
  calc.file(workbookRels, (await calc.file(workbookRels).async('string')).replace('</Relationships>',
    '<Relationship Id="chain" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>'));
  assert.ok(await issue(await calc.generateAsync({ type: 'uint8array' })), 'unmodeled calculation chain');
  for (const part of ['xl/styles.xml', 'xl/theme/theme1.xml', 'docProps/core.xml', 'docProps/app.xml']) {
    const extended = await mutate(part, xml => xml.replace(/<\/[^>]+>\s*$/, '<extLst><ext uri="future"/></extLst>$&'));
    assert.ok(await issue(extended), `${part} extensions must be protected`);
  }
  const withView = async view => {
    const book = new ExcelJS.Workbook();
    const worksheet = book.addWorksheet('View');
    worksheet.getCell('A1').value = 'visible';
    worksheet.views = [view];
    return book.xlsx.writeBuffer();
  };
  const noGrid = await withView({ state: 'normal', showGridLines: false });
  assert.match(await issue(noGrid), /showGridLines/, 'the writer would restore hidden gridlines');
  assert.equal(await issue(await withView({ state: 'normal' })), undefined);
  const frozen = await withView({ state: 'frozen', xSplit: 1, ySplit: 2, topLeftCell: 'B3' });
  assert.equal(await issue(frozen), undefined, 'simple frozen panes remain editable');
  const frozenLoaded = await reader.readExcel(Uint8Array.from(frozen).buffer);
  const frozenRoundtrip = await writer.buildExcelWorkbookBuffer(frozenLoaded.sheets);
  assert.equal(await issue(frozenRoundtrip), undefined);
  assert.equal((await reader.readExcel(Uint8Array.from(frozenRoundtrip).buffer)).sheets[0].freeze, 'B3');
  for (const [label, bytes] of [
    ['zoom', await withView({ state: 'normal', zoomScale: 80 })],
    ['right-to-left', await withView({ state: 'normal', rightToLeft: true })],
    ['split panes', await withView({ state: 'split', xSplit: 10, ySplit: 20 })],
    ['nonstandard row height', await mutate('xl/worksheets/sheet1.xml', xml => xml.replace('defaultRowHeight="15"', 'defaultRowHeight="25"'))],
    ['hidden default rows', await mutate('xl/worksheets/sheet1.xml', xml => xml.replace('<sheetFormatPr ', '<sheetFormatPr zeroHeight="1" '))],
    ['unknown worksheet feature', await mutate('xl/worksheets/sheet1.xml', xml => xml.replace('</worksheet>', '<futureFeature/></worksheet>'))],
    ['unknown view property', await mutate('xl/worksheets/sheet1.xml', xml => xml.replace('<sheetData>', '<sheetViews><sheetView workbookViewId="0" futureOption="1"/></sheetViews><sheetData>'))],
    ['chart', opaque],
    ['custom XML', await mutate('customXml/item1.xml', '<data/>')],
    ['orphaned VBA', await mutate('xl/vbaProject.bin', 'opaque')],
    ['date1904', await mutate('xl/workbook.xml', xml => xml.replace('<workbookPr', '<workbookPr date1904="1"'))],
    ['hidden sheet', await mutate('xl/workbook.xml', xml => xml.replace('state="visible"', 'state="hidden"'))],
    ['defined name', await mutate('xl/workbook.xml', xml => xml.replace('</workbook>', '<definedNames><definedName name="Secret">Synthetic!A1</definedName></definedNames></workbook>'))],
    ['unsupported extension', await mutate('xl/worksheets/sheet1.xml', xml => xml.replace('</worksheet>', '<extLst><ext uri="future"/></extLst></worksheet>'))],
  ]) assert.ok(await issue(bytes), `${label} requires preservation mode`);

  if (process.platform !== 'win32') {
    const { handleCommonEvent } = await bundle('src/provider/compress/commonHandler.ts');
    const open = async (filename, bytes) => {
      const file = join(temporary, filename);
      await writeFile(file, bytes);
      const handler = createHandler();
      let session;
      handleCommonEvent(uri(file), handler, {
        markChanged() {},
        registerSession(value) { session = value; return { dispose() {} }; },
      });
      await handler.call('init');
      return { handler, session, file, payload: handler.events.find(event => event.name === 'open').payload };
    };
    const stale = await open('cancelled-save.xlsx', simple);
    const pendingStale = stale.session.save().catch(error => error);
    const staleRequestId = stale.handler.events.at(-1).payload.requestId;
    await stale.session.revert();
    assert.match((await pendingStale).message, /cancelled by revert/);
    await stale.handler.call('save', { requestId: staleRequestId, content: Array.from(roundtrip) });
    assert.ok((await readFile(stale.file)).equals(Buffer.from(simple)), 'serialization finishing after revert must not write discarded edits');

    const respond = async (opened, event, content) => {
      const request = (event === 'saveAs' ? opened.session.saveAs(state.destination) : opened.session.save());
      const outcome = request.catch(error => error);
      const requestId = opened.handler.events.at(-1).payload.requestId;
      try {
        await opened.handler.call(event, event === 'save' ? { content, requestId } : { ...content, requestId });
      } finally {
        const result = await outcome;
        if (result instanceof Error) throw result;
      }
    };

    const valid = await open('editable.xlsx', simple);
    const current = stale.session.save();
    let settled = false;
    current.then(() => { settled = true; }, () => { settled = true; });
    const currentId = stale.handler.events.at(-1).payload.requestId;
    await stale.handler.call('clean', { requestId: staleRequestId });
    await stale.handler.call('saveRejected', { requestId: staleRequestId, message: 'stale error' });
    await stale.handler.call('saveAs', { requestId: currentId, content: Array.from(roundtrip), ext: 'xlsx' });
    await new Promise(resolve => setImmediate(resolve));
    assert.equal(settled, false, 'stale and wrong-operation responses cannot settle the current save');
    await stale.handler.call('save', { requestId: currentId, content: Array.from(roundtrip) });
    await current;
    assert.ok((await readFile(stale.file)).equals(Buffer.from(roundtrip)), 'current save still writes successfully');
    await stale.handler.call('save', { requestId: currentId, content: Array.from(blank) });
    assert.ok((await readFile(stale.file)).equals(Buffer.from(roundtrip)), 'duplicate completed response cannot overwrite');

    assert.equal(valid.payload.nativeExcel, false);
    assert.equal(valid.payload.readOnly, false);
    await respond(valid, 'save', Array.from(roundtrip));
    assert.deepEqual(await readFile(valid.file), Buffer.from(roundtrip));
    state.destination = uri(join(temporary, 'copy.xlsx'));
    await respond(valid, 'saveAs', { content: Array.from(roundtrip), ext: 'xlsx' });
    assert.deepEqual(await readFile(state.destination.fsPath), Buffer.from(roundtrip));
    await assert.rejects(respond(valid, 'saveAs', { content: Array.from(roundtrip), ext: 'xlsx' }), /exist|new name|choose/i);
    await writeFile(valid.file, blank);
    await assert.rejects(respond(valid, 'save', Array.from(roundtrip)), /changed on disk/);
    assert.deepEqual(await readFile(valid.file), Buffer.from(blank));

    for (const [filename, bytes] of [['orphan.xlsx', orphan], ['gridlines.xlsx', noGrid], ['opaque.xlsx', opaque], ['rich.xlsx', richBytes], ['printed.xlsx', printedBytes], ['macros.xlsm', simple], ['legacy.xls', Buffer.from('synthetic legacy')]]) {
      const restricted = await open(filename, bytes);
      assert.equal(restricted.payload.readOnly, true, filename);
      assert.equal(restricted.payload.readOnlyReason, 'portable-preservation', filename);
      await assert.rejects(respond(restricted, 'save', Array.from(blank)), /portable/i);
      state.destination = uri(join(temporary, `${filename}-forged.xlsx`));
      await assert.rejects(respond(restricted, 'saveAs', { content: Array.from(blank), ext: 'xlsx' }), /portable/i);
      await assert.rejects(respond(restricted, 'saveNative', { operations: [], expectedWorkbookSha256: '0'.repeat(64) }), /Windows x64/);
      assert.ok(restricted.handler.events.some(event => event.name === 'writeBlocked' && /Windows x64/.test(event.payload.message)));
      assert.deepEqual(await readFile(restricted.file), Buffer.from(bytes));
    }
    const forged = await open('forged.xlsx', simple);
    await assert.rejects(respond(forged, 'save', Array.from(opaque)), /portable/i);
    state.destination = uri(join(temporary, 'forged-output.xlsx'));
    await assert.rejects(respond(forged, 'saveAs', { content: Array.from(opaque), ext: 'xlsx' }), /portable/i);
    assert.throws(() => forged.handler.call('openExcel'), /Windows x64/);
    assert.equal(state.commands.some(([name]) => name === 'excelAiVbaStudio.openWorkbookInExcel'), false);
  }
  console.log('Portable capability, preservation, scalar roundtrip and host save regressions passed.');
} finally {
  delete globalThis.__portableTest;
  await rm(temporary, { recursive: true, force: true });
}
