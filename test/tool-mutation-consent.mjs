import assert from 'node:assert/strict';
import { build } from 'esbuild';
import { mkdtemp, writeFile, rm, realpath, lstat } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve, relative, isAbsolute } from 'node:path';
import { pathToFileURL } from 'node:url';

const root = resolve(import.meta.dirname, '..');
const temporary = await realpath(await mkdtemp(join(tmpdir(), 'tool-mutation-consent-')));
const uri = file => ({ fsPath: resolve(file), scheme: 'file', authority: '', toString() { return pathToFileURL(this.fsPath).href; } });
const tools = new Map();
const calls = [];
const reads = [];
let wrongResult = false;
let duringRead;
let active = uri(join(temporary, 'book.xlsm'));
let decision = 'Appliquer cette modification';
let duringConfirmation;
let duringMutation;
let modalCalls = 0;
const workspace = { isTrusted: true, textDocuments: [], workspaceFolders: [{ uri: uri(temporary) }] };
const window = { tabGroups: { all: [] }, async showWarningMessage(_message, options) {
  modalCalls++;
  assert.equal(options.modal, true);
  assert.ok(options.detail.includes(JSON.stringify(active.fsPath)));
  if (duringConfirmation) await duringConfirmation();
  return decision;
} };
const service = {
  getOutputChannel: () => ({ appendLine() {} }),
  resolveToolWorkbookUri: async input => input.workbookPath ? uri(input.workbookPath) : active,
  async exportWorkbook(workbookUri, options) {
    reads.push({ workbookUri, options });
    return { workbookUri, includeVba: wrongResult ? !options.includeVba : options.includeVba };
  },
  async readExportedContext(result, format) {
    await duringRead?.();
    return format === 'json' ? '{"data":"approved"}' : 'approved';
  },
  async writeVbaFromTool(...args) { calls.push(['module', ...args]); duringMutation?.(); return { targetWorkbookPath: args[0].fsPath, changed: true }; },
  async designVbaFromTool(...args) { calls.push(['vbaDesign', ...args]); duringMutation?.(); return { changed: true }; },
  async designWorkbookObjectsFromTool(...args) { calls.push(['workbookDesign', ...args]); duringMutation?.(); return { changed: true }; },
};
globalThis.__mutationTest = { workspace, window, uri, tools,
  canonicalize: async value => uri(await realpath(value.fsPath)),
  async noLinks(file) { try { assert.equal((await lstat(file)).isSymbolicLink(), false); } catch (error) { if (error.code !== 'ENOENT') throw error; } },
  inside: (file, folder) => { const rel = relative(folder, file); return !rel.startsWith('..') && !isAbsolute(rel); }
};

try {
  await writeFile(active.fsPath, 'synthetic workbook state');
  const output = join(temporary, 'tool.mjs');
  await build({ entryPoints: [join(root, 'src/excelAiVbaStudio/languageModelTool.ts')], outfile: output,
    bundle: true, platform: 'node', format: 'esm', logLevel: 'silent', plugins: [{ name: 'boundaries', setup(api) {
      api.onResolve({ filter: /^vscode$/ }, () => ({ path: 'vscode', namespace: 'mock' }));
      api.onResolve({ filter: /^\.\/security$/ }, () => ({ path: 'security', namespace: 'mock' }));
      api.onResolve({ filter: /ooxmlPackageSignature$/ }, () => ({ path: 'signature', namespace: 'mock' }));
      api.onLoad({ filter: /.*/, namespace: 'mock' }, ({ path }) => ({ contents: path === 'vscode' ? `
        const t = globalThis.__mutationTest;
        export const workspace = t.workspace, window = t.window, Uri = { file: t.uri };
        export const lm = { registerTool(name, tool) { t.tools.set(name, tool); return { dispose() {} }; } };
        export class CancellationError extends Error {}
        export class LanguageModelToolResult { constructor(parts) { this.parts = parts; } }
        export class LanguageModelTextPart { constructor(value) { this.value = value; } }
      ` : path === 'signature' ? 'export async function assertOoxmlPackageUnsignedForMutation() {}' : `
        const t = globalThis.__mutationTest;
        export const canonicalizeWorkbookUri = t.canonicalize;
        export const assertNoReparsePointChain = t.noLinks;
        export const pathIsInside = t.inside;
        export function assertNotManagedBackupPath(value) { if (value.includes('.excel-ai-vba-backups')) throw Error('backup'); }
      ` }));
    } }] });
  const module = await import(pathToFileURL(output).href);
  module.registerExcelAiVbaLanguageModelTool({ subscriptions: [] }, service);
  const write = [...tools.entries()].find(([name]) => /write/i.test(name))[1];
  const design = [...tools.entries()].find(([name]) => /vba.*design/i.test(name))[1];
  const objects = [...tools.entries()].find(([name]) => /workbook.*design/i.test(name))[1];
  const input = { componentFile: 'Example.bas', source: 'Sub Example()\nEnd Sub' };
  if (process.env.BASELINE === '1') {
    assert.equal((await write.prepareInvocation({ input })).confirmationMessages, undefined);
    await write.invoke({ input });
    assert.equal(calls.length, 1);
    assert.equal((await design.prepareInvocation({ input: { operations: [{ kind: 'createUserForm', name: 'ExampleForm', caption: 'Example' }] } })).confirmationMessages, undefined);
    console.log('Baseline reproduced: VBA writes and UserForm designs lack mandatory confirmation; ordinary module reaches mutation service.');
  } else {
    const reader = tools.get('excel_ai_vba_readWorkbook');
    const read = { input: { workbookPath: active.fsPath, includeVba: false } };
    const withVba = { input: { ...read.input, includeVba: true, format: 'json' } };
    await assert.rejects(reader.invoke(read), /Préparez/);
    const notice = await reader.prepareInvocation(read);
    assert.ok(notice.confirmationMessages.message.includes(JSON.stringify(active.fsPath)));
    assert.match(notice.confirmationMessages.message, /sans VBA/i);
    assert.match(notice.confirmationMessages.message, /fournisseur/i);
    await assert.rejects(reader.invoke(withVba), /Préparez/);
    decision = undefined;
    await assert.rejects(reader.invoke(read));
    assert.equal(reads.length, 0);
    decision = 'Partager ce contexte';
    await assert.rejects(reader.invoke(read), /Préparez/);
    const internal = { input: {} };
    await reader.prepareInvocation(internal);
    const plain = await reader.invoke(internal);
    assert.match(plain.parts[0].value, /approved/);
    assert.equal(reads.at(-1).options.includeVba, false);
    workspace.workspaceFolders = [];
    const detail = await reader.prepareInvocation(withVba);
    assert.match(detail.confirmationMessages.message, /hors de/);
    assert.match(detail.confirmationMessages.message, /avec VBA/i);
    assert.deepEqual(JSON.parse((await reader.invoke(withVba)).parts[0].value).workbookExport, { data: 'approved' });
    wrongResult = true;
    await reader.prepareInvocation(read);
    await assert.rejects(reader.invoke(read), /contexte/i);
    wrongResult = false;
    await reader.prepareInvocation(read);
    duringRead = () => writeFile(active.fsPath, 'workbook changed during export');
    await assert.rejects(reader.invoke(read), /changé/);
    duringRead = undefined;
    workspace.workspaceFolders = [{ uri: uri(temporary) }];
    decision = 'Appliquer cette modification';
    await assert.rejects(write.invoke({ input }), /Préparez/);
    assert.equal(calls.length, 0);
    const prepared = await write.prepareInvocation({ input });
    assert.ok(prepared.confirmationMessages.message.includes(JSON.stringify(active.fsPath)));
    await write.invoke({ input });
    assert.equal(calls.length, 1);
    assert.equal(calls[0][5].workbookUri.fsPath, active.fsPath);
    assert.match(calls[0][5].workbookSha256, /^[a-f0-9]{64}$/);
    await assert.rejects(write.invoke({ input }), /Préparez/);

    await write.prepareInvocation({ input });
    await assert.rejects(write.invoke({ input: { ...input, source: 'Sub Other()\nEnd Sub' } }), /Préparez/);
    await write.prepareInvocation({ input });
    await writeFile(active.fsPath, 'changed workbook state');
    await assert.rejects(write.invoke({ input }), /changé/);
    await write.prepareInvocation({ input });
    const first = active;
    active = uri(join(temporary, 'other.xlsm'));
    await writeFile(active.fsPath, 'other workbook');
    await assert.rejects(write.invoke({ input }), /changé/);
    active = first;
    decision = undefined;
    await write.prepareInvocation({ input });
    await assert.rejects(write.invoke({ input }));
    decision = 'Appliquer cette modification';
    await write.prepareInvocation({ input });
    duringConfirmation = () => writeFile(active.fsPath, 'changed while reviewing');
    await assert.rejects(write.invoke({ input }), /changé/);
    duringConfirmation = undefined;
    assert.equal(calls.length, 1);

    workspace.textDocuments = [{ uri: active, isDirty: true }];
    await assert.rejects(write.prepareInvocation({ input }), /Enregistrez/);
    workspace.textDocuments = [];
    window.tabGroups.all = [{ tabs: [{ isDirty: true, input: { modified: uri(active.fsPath.toUpperCase()) } }] }];
    await assert.rejects(write.prepareInvocation({ input }), /Enregistrez/);
    window.tabGroups.all = [{ tabs: [{ isDirty: true, input: { result: active } }] }];
    await assert.rejects(write.prepareInvocation({ input }), /Enregistrez/);
    window.tabGroups.all = [];
    workspace.isTrusted = false;
    await assert.rejects(write.prepareInvocation({ input }), /approuvé/);
    workspace.isTrusted = true;

    await write.prepareInvocation({ input });
    workspace.workspaceFolders = [];
    await assert.rejects(write.invoke({ input }), /changé/);
    const external = await write.prepareInvocation({ input });
    assert.match(external.confirmationMessages.message, /hors de/);
    workspace.workspaceFolders = [{ uri: uri(temporary) }];

    active = uri(join(temporary, 'new.xlsx'));
    await writeFile(active.fsPath, 'xlsx original');
    const conversion = await write.prepareInvocation({ input });
    assert.match(conversion.confirmationMessages.message, /nouvelle copie XLSM/);
    assert.ok(conversion.confirmationMessages.message.includes(JSON.stringify(join(temporary, 'new.xlsm'))));
    await write.invoke({ input });
    assert.equal(calls.at(-1)[5].targetPath, join(temporary, 'new.xlsm'));
    await write.prepareInvocation({ input });
    await writeFile(join(temporary, 'new.xlsm'), 'existing destination');
    await assert.rejects(write.invoke({ input }), /existe déjà/);
    active = first;

    const operations = { operations: [{ kind: 'createUserForm', name: 'ExampleForm', caption: 'Example' }] };
    await assert.rejects(design.invoke({ input: operations }), /Préparez/);
    assert.ok((await design.prepareInvocation({ input: operations })).confirmationMessages);
    await design.invoke({ input: operations });
    assert.equal(calls.at(-1)[0], 'vbaDesign');
    const objectInput = { workbookPath: active.fsPath, operations: [{ kind: 'deleteWorksheetChart', sheetName: 'Sheet1', name: 'OldChart' }] };
    await assert.rejects(objects.invoke({ input: objectInput }), /Préparez/);
    await objects.prepareInvocation({ input: objectInput });
    await objects.invoke({ input: objectInput });
    assert.equal(calls.at(-1)[0], 'workbookDesign');
    await write.prepareInvocation({ input });
    await assert.rejects(write.invoke({ input }, { isCancellationRequested: true }));
    await assert.rejects(write.invoke({ input }), /Préparez/);
    // Concurrent attempts cannot share one prepared consent.
    await write.prepareInvocation({ input });
    const attempts = await Promise.allSettled([write.invoke({ input }), write.invoke({ input })]);
    assert.equal(attempts.filter(item => item.status === 'fulfilled').length, 1);
    // Cancellation while checking the snapshot must not open a modal.
    await write.prepareInvocation({ input });
    const beforeModal = modalCalls;
    const beforeCalls = calls.length;
    // A token getter deterministically cancels at the second guard (after snapshot).
    let cancellationReads = 0;
    await assert.rejects(write.invoke({ input }, { get isCancellationRequested() { return ++cancellationReads > 1; } }));
    assert.equal(modalCalls, beforeModal);
    assert.equal(calls.length, beforeCalls);
    // The authorization retains the token after the dialog.
    const authorizedToken = { isCancellationRequested: false };
    await write.prepareInvocation({ input });
    await write.invoke({ input }, authorizedToken);
    const authorization = calls.at(-1)[5];
    authorizedToken.isCancellationRequested = true;
    await assert.rejects(authorization.assertUnchanged());
    // Once the service reports a committed transaction, cancellation cannot turn
    // that success into a fictitious rollback for any of the three mutation tools.
    for (const [tool, toolInput] of [[write, input], [design, operations], [objects, objectInput]]) {
      const token = { isCancellationRequested: false };
      await tool.prepareInvocation({ input: toolInput });
      duringMutation = () => { token.isCancellationRequested = true; };
      assert.ok(await tool.invoke({ input: toolInput }, token));
      duringMutation = undefined;
    }

    console.log('Workbook consent passed: read disclosure, all three mutation tools, exact payload/target/state, cancellation, replay, dirty/untrusted guards and XLSX-to-XLSM control.');
  }
} finally {
  delete globalThis.__mutationTest;
  await rm(temporary, { recursive: true, force: true });
}
