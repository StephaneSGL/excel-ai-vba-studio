import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import vm from 'node:vm';
import ts from 'typescript';

// Run the actual service methods, replacing only filesystem/native boundaries.
async function methodsFrom(file, className, names) {
  const source = await readFile(new URL(`../src/excelAiVbaStudio/${file}`, import.meta.url), 'utf8');
  const ast = ts.createSourceFile(file, source, ts.ScriptTarget.Latest, true);
  const declaration = ast.statements.find(node => ts.isClassDeclaration(node) && node.name?.text === className);
  assert.ok(declaration);
  const methods = names.map(name => {
    const member = declaration.members.find(item => item.name?.getText(ast) === name);
    assert.ok(member, `${className}.${name} is required`);
    return member.getText(ast);
  });
  return ts.transpileModule(`class ${className} { ${methods.join('\n')} }\nglobalThis.${className} = ${className};`, {
    compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.CommonJS },
  }).outputText;
}

const workbookCode = await methodsFrom('workbookService.ts', 'ExcelAiVbaWorkbookService', [
  'applyVbaSource', 'writeVbaFromTool', 'designVbaFromTool', 'designWorkbookObjectsFromTool', 'bootstrapMacroWorkbook',
]);
const writebackCode = await methodsFrom('vbaWritebackService.ts', 'VbaWritebackService', ['applySource']);
const approvedHash = 'a'.repeat(64);
const laterHash = 'b'.repeat(64);
const sourceText = 'Sub Example()\nEnd Sub';
const uri = extension => ({ fsPath: path.resolve(`/synthetic/Book.${extension}`), scheme: 'file', authority: '' });

async function exercise(route, { stale = false, wrongTarget = false, wrongExport = false, cancelAt, committedCancellation = false, refreshFailure = false, sourceUpdateFailure = false } = {}) {
  const workbookUri = uri(route === 'bootstrap' ? 'xlsx' : 'xlsm');
  const calls = [];
  const token = { isCancellationRequested: false };
  const writes = [];
  const stopAtNative = new Error('captured native request');
  const exportContext = { workbookUri: wrongExport ? uri('other.xlsm') : workbookUri, paths: { vbaDirectory: '/synthetic/export/vba', outputDirectory: '/synthetic/export' } };
  let checks = 0;
  let nativeFinished = false;
  const authorization = {
    workbookUri: wrongTarget ? uri('other.xlsm') : workbookUri,
    workbookSha256: approvedHash,
    targetPath: uri('xlsm').fsPath,
    async assertUnchanged() {
      checks++;
      if (stale && checks >= 2) throw new Error('stale authorized workbook');
    },
  };
  const context = vm.createContext({
    path, Buffer, randomUUID: () => 'synthetic-id',
    vscode: { CancellationError: class extends Error {}, Uri: { file: fsPath => ({ fsPath, scheme: 'file', authority: '' }) } },
    sameFile: (a, b) => a === b,
    canonicalizeWorkbookUri: async resource => resource,
    assertNotManagedBackupPath() {}, assertOoxmlPackageUnsignedForMutation: async () => {},
    assertSafeZoneIdentifierForNativeAutomation: async (file, policy) => {
      assert.equal(file, workbookUri.fsPath);
      assert.equal(policy, 'require-absent');
    },
    assertNoReparsePointChain: async () => {}, pathIsInside: () => true,
    assertOwnedDirectory: async directory => directory,
    allowedCustomActiveXProgIds: () => ['Workspace.Synthetic.1'],
    hashFileSha256: async file => { if (nativeFinished) return file.includes('backups') ? approvedHash : laterHash; throw new Error('An approved operation must not replace its expected hash'); },
    isStringArray: value => Array.isArray(value) && value.every(item => typeof item === 'string'),
    MAX_VBA_DESIGN_REQUEST_BYTES: 1024 * 1024, VBA_DESIGN_TIMEOUT_MS: 120_000, VBA_BOOTSTRAP_TIMEOUT_MS: 90_000,
    fs: { constants: { R_OK: 4 }, promises: {
      lstat: async () => ({ isFile: () => true, isSymbolicLink: () => false }),
      writeFile: async (...args) => { if (sourceUpdateFailure) throw new Error('Synthetic EACCES after native success'); writes.push(args); }, access: async () => {}, unlink: async () => {},
    } },
    applyNativeExcelEdits: async (...args) => {
      calls.push(['objects', ...args]);
      return { workbookSha256: laterHash, backupPath: '/synthetic/backup.xlsm' };
    },
  });
  vm.runInContext(workbookCode, context);
  const instance = new context.ExcelAiVbaWorkbookService();
  instance.extensionContext = { asAbsolutePath: value => path.resolve('/synthetic/extension', value) };
  instance.outputChannel = { appendLine() {} };
  instance.ensureActiveWorkbookIsSaved = async () => { if (cancelAt === 'save') token.isCancellationRequested = true; return true; };
  instance.exportWorkbook = async (_uri, options) => {
    if (cancelAt === 'export') token.isCancellationRequested = true;
    if (nativeFinished) {
      assert.equal(options.cancellationToken, undefined, 'Committed refresh must not inherit a canceled token');
      if (refreshFailure) throw new Error('Synthetic context refresh failure');
    }
    return exportContext;
  };
  instance.ensureStorage = async () => ({ exportsRoot: '/synthetic' });
  instance.vbaWritebackService = { prepare: async () => {}, applySource: async (...args) => {
    calls.push(['module', ...args]);
    return { changed: true, workbookSha256: laterHash, modifiedModules: ['Example'] };
  } };
  instance.runPowerShell = async (...args) => {
    calls.push(['powershell', ...args]);
    if (!committedCancellation) throw stopAtNative;
    nativeFinished = true;
    token.isCancellationRequested = true;
    return { code: 0, stdout: JSON.stringify({ ok: true, convertedToXlsm: route === 'bootstrap', changed: true,
      macrosExecuted: false, accessVbomChanged: false, designerVerified: true,
      targetWorkbookPath: uri('xlsm').fsPath, sourceWorkbookPath: workbookUri.fsPath,
      workbookSha256: laterHash, backupPath: '/synthetic/.excel-ai-vba-backups/book.xlsm',
      modifiedModules: ['Example'], createdUserForms: ['ExampleForm'], addedControls: [], updatedControls: [],
      updatedEventHandlers: [], createdButtons: [], assignedButtons: [], createdActiveXControls: [], boundActiveXControls: [],
    }) };
  };
  const run = () => route === 'module' || route === 'bootstrap'
    ? instance.writeVbaFromTool(workbookUri, 'Example.bas', sourceText, token, authorization)
    : route === 'designer'
      ? instance.designVbaFromTool(workbookUri, [{ kind: 'createUserForm', name: 'ExampleForm' }], token, authorization)
      : instance.designWorkbookObjectsFromTool(workbookUri, [{ kind: 'deleteWorksheetChart', sheetName: 'Sheet1', name: 'Chart1' }], token, authorization);
  if (sourceUpdateFailure) {
    const result = await run();
    assert.equal(result.changed, true);
    assert.equal(result.workbookSha256, laterHash);
    assert.match(result.contextRefreshWarning, /copie locale/);
    assert.equal(calls.length, 1);
    return;
  }
  if (committedCancellation) {
    const result = await run();
    assert.equal(result.changed, true);
    assert.equal(result.workbookSha256, laterHash);
    assert.equal(Boolean(result.contextRefreshWarning), refreshFailure);
    assert.equal(calls.length, 1);
    return;
  }
  if (cancelAt) {
    if (process.env.BASELINE_CANCELLATION === '1') {
      if (route === 'designer' || route === 'bootstrap') await assert.rejects(run(), error => error === stopAtNative);
      else await run();
      assert.equal(calls.length, 1);
      console.log('Baseline cancellation gap reproduced:', route, cancelAt);
    } else {
      await assert.rejects(run(), error => error.constructor === context.vscode.CancellationError);
      assert.equal(calls.length, 0, `${route} cancellation must stop native dispatch`);
      assert.equal(writes.length, 0, `${route} cancellation must stop generated writes`);
    }
    return;
  }
  if (stale || wrongTarget || wrongExport) {
    await assert.rejects(run(), stale ? /stale authorized/ : /cible/);
    assert.equal(calls.length, 0, `${route} must reject before native mutation`);
    assert.equal(writes.length, 0, `${route} must reject before generated source/request writes`);
    return;
  }
  if (route === 'designer' || route === 'bootstrap') await assert.rejects(run(), error => error === stopAtNative);
  else await run();
  assert.ok(checks >= 2, `${route} must recheck after pre-save/export`);
  assert.equal(calls.length, 1);
  if (route === 'module') assert.equal(calls[0][4], approvedHash);
  if (route === 'objects') assert.equal(calls[0][3], approvedHash);
  if (route === 'designer') {
    const request = JSON.parse(writes.find(([file]) => file.endsWith('.json'))[1]);
    assert.equal(request.expectedWorkbookSha256, approvedHash);
    assert.equal(request.workbookPath, workbookUri.fsPath);
    assert.deepEqual(request.allowedCustomActiveXProgIds, [], 'workspace settings cannot grant classes to the AI');
    context.hashFileSha256 = async () => approvedHash;
    const manual = [{ kind: 'createWorksheetActiveXControl', sheetName: 'Sheet1', control: {
      name: 'Manual', type: 'customActiveX', progId: 'Workspace.Synthetic.1', left: 0, top: 0, width: 40, height: 12,
    } }];
    await assert.rejects(instance.designVbaFromTool(workbookUri, manual, token), error => error === stopAtNative);
    const studioRequest = JSON.parse(writes.at(-1)[1]);
    assert.deepEqual(studioRequest.allowedCustomActiveXProgIds, ['Workspace.Synthetic.1']);
    assert.deepEqual(studioRequest.operations, manual);
    context.hashFileSha256 = async () => { throw new Error('Studio approval must carry the expected hash'); };
    await assert.rejects(instance.designVbaFromTool(workbookUri, manual, token, { ...authorization, viaStudio: true }),
      error => error === stopAtNative);
    const approvedStudioRequest = JSON.parse(writes.at(-1)[1]);
    assert.deepEqual(approvedStudioRequest, studioRequest);
  }
  if (route === 'bootstrap') {
    const args = calls[0][2];
    assert.equal(args[args.indexOf('-ExpectedSourceSha256') + 1], approvedHash);
    assert.equal(Buffer.from(args[args.indexOf('-WorkbookPathBase64') + 1], 'base64').toString(), workbookUri.fsPath);
    context.assertSafeZoneIdentifierForNativeAutomation = async () => { throw new Error('Zone.Identifier'); };
    await assert.rejects(run(), /Zone\.Identifier/);
    assert.equal(calls.length, 1, 'a newly marked source must never reach PowerShell');
  }
}

for (const route of ['module', 'bootstrap', 'designer', 'objects']) {
  await exercise(route);
  await exercise(route, { stale: true });
  await exercise(route, { wrongTarget: true });
  await exercise(route, { cancelAt: 'save' });
  if (route === 'module' || route === 'designer') await exercise(route, { cancelAt: 'export' });
}

await exercise('module', { wrongExport: true });
await exercise('designer', { wrongExport: true });
await exercise('module', { sourceUpdateFailure: true });

for (const route of ['bootstrap', 'designer']) {
  await exercise(route, { committedCancellation: true });
  await exercise(route, { committedCancellation: true, refreshFailure: true });
}

// A queued write must compare the latest baseline inside the queue, not one
// captured before an earlier transaction changed the workbook.
for (const queueCase of ['normal', 'changed', 'canceled', 'stale-cache']) {
  const changedWhileQueued = queueCase === 'changed';
  const token = { isCancellationRequested: false };
  const requests = [];
  const workbookUri = uri('xlsm');
  const key = workbookUri.fsPath;
  const baseline = { workbookSha256: approvedHash, components: new Map([['example.bas', {
    moduleName: 'Example', componentKind: 'module', embedded: false, sourceSha256: 'old',
  }]]) };
  const context = vm.createContext({
    vscode: { CancellationError: class extends Error {} },
    path, MAX_SOURCE_CHARACTERS: 2_000_000, SUPPORTED_EXTENSIONS: new Set(['.xlsm', '.xlam']),
    pathIsInside: () => true, assertNoReparsePointChain: async () => {},
    assertOoxmlPackageUnsignedForMutation: async () => {}, hashText: () => 'new-source-hash',
  });
  vm.runInContext(writebackCode, context);
  const instance = new context.VbaWritebackService();
  instance.baselines = new Map([[key, baseline]]);
  if (queueCase === 'stale-cache') {
    baseline.workbookSha256 = laterHash;
    instance.prepare = async () => { baseline.workbookSha256 = approvedHash; };
  }
  instance.workbookKey = value => value;
  instance.outputChannel = { appendLine() {} };
  instance.enqueue = async (_key, action) => {
    if (changedWhileQueued) baseline.workbookSha256 = laterHash;
    if (queueCase === 'canceled') token.isCancellationRequested = true;
    return action();
  };
  instance.invokeHelper = async (_context, request) => {
    requests.push(request);
    return { ok: true, changed: true, workbookSha256: laterHash };
  };
  const call = () => instance.applySource({ workbookUri, paths: { vbaDirectory: '/synthetic/vba' } }, 'Example.bas', sourceText, approvedHash, token);
  if (queueCase === 'canceled') {
    await assert.rejects(call(), error => error.constructor === context.vscode.CancellationError);
    assert.equal(requests.length, 0);
  } else if (changedWhileQueued) {
    await assert.rejects(call(), /classeur confirmé/);
    assert.equal(requests.length, 0);
  } else {
    await call();
    assert.equal(requests[0].expectedWorkbookSha256, approvedHash);
  }
}

console.log('Tool mutation service boundary checks passed (32 scenarios; native/PowerShell boundaries simulated).');
