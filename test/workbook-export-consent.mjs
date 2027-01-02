import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import * as fs from 'node:fs';
import { mkdir, mkdtemp, readFile, realpath, rm, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';
import { test } from 'node:test';
import vm from 'node:vm';
import ts from 'typescript';

// Run the real service with synthetic VS Code, drive checks and Excel. The files,
// output hashes, host-state handoff and concurrent request scheduling are real.
const source = await readFile(new URL('../src/excelAiVbaStudio/workbookService.ts', import.meta.url), 'utf8');
const ast = ts.createSourceFile('workbookService.ts', source, ts.ScriptTarget.Latest, true);
const code = ts.transpileModule(ast.statements.filter(node => !ts.isImportDeclaration(node))
  .map(node => node.getText(ast)).join('\n'), {
  compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.CommonJS },
}).outputText;
const sha = bytes => createHash('sha256').update(bytes).digest('hex');
const uri = fsPath => ({ fsPath, scheme: 'file', authority: '' });
const markerName = '.excel-ai-vba-studio-project.json';

async function harness(t) {
  const root = await realpath(await mkdtemp(path.join(tmpdir(), 'workbook-consent-')));
  t.after(() => rm(root, { force: true, recursive: true }));
  const target = uri(path.join(root, 'Résumé.xlsm'));
  await writeFile(target.fsPath, 'approved');
  const state = new Map(), prompts = [], panels = [], calls = [], hooks = {};
  const clipboard = [];
  const workspace = { isTrusted: true, workspaceFolders: [], getConfiguration: () => ({ get: (_, value) => value }) };
  const vscode = {
    workspace, Uri: { file: uri }, ProgressLocation: { Notification: 1 },
    env: { clipboard: { async writeText(text) { clipboard.push(text); } } },
    EventEmitter: class { fire() {} }, CancellationError: class extends Error {},
    CancellationTokenSource: class { token = {}; dispose() {} },
    window: {
      createOutputChannel: () => ({ appendLine() {} }),
      withProgress: async (_, action) => action({ report() {} }, { onCancellationRequested: () => ({ dispose() {} }) }),
      async showWarningMessage(message, options, choice) {
        prompts.push({ message, options });
        await hooks.duringPrompt?.();
        return hooks.accept ? choice : undefined;
      },
      async showErrorMessage(message) { hooks.lastError = message; },
    },
  };
  const directory = async folder => { await mkdir(folder, { recursive: true }); return folder; };
  const sandbox = vm.createContext({
    exports: {}, fs, path, createHash, randomUUID, Buffer, vscode,
    EXCEL_EXTENSIONS: new Set(['.xlsm']),
    VbaStudioPanel: class {
      async prepare(context) { panels.push(['prepare', context]); await hooks.preparing?.(); }
      async open(context) { panels.push(['open', context]); }
    },
    VbaWritebackService: class {}, SecurityCenterPanel: class {}, OfficeSecurityService: class {},
    canonicalizeWorkbookUri: async item => uri(await realpath(item.fsPath)),
    pathIsInside: (file, parent) => !path.relative(parent, file).startsWith('..'),
    assertNoReparsePointChain: async file => file, assertNotManagedBackupPath() {},
    assertOwnedDirectory: async folder => folder, ensureOwnedDirectory: directory, ensureLocalDirectory: directory,
  });
  vm.runInContext(code, sandbox);
  const service = () => {
    const instance = new sandbox.exports.ExcelAiVbaWorkbookService({
      asAbsolutePath: file => file, globalStorageUri: uri(root),
      globalState: { keys: () => [...state.keys()], get: key => state.get(key),
        async update(key, value) { if (value) state.set(key, structuredClone(value)); else state.delete(key); } },
    });
    instance.runPowerShell = async (_script, args) => {
      const arg = name => args[args.indexOf(name) + 1];
      const sourcePath = arg('-WorkbookPath');
      const includeVba = arg('-IncludeVba') === 'true';
      const text = await readFile(sourcePath, 'utf8');
      const json = JSON.stringify({ text, includeVba });
      const receipt = { success: true, includeVba, sourcePath, sourceSha256: sha(text), markdownSha256: sha(text), jsonSha256: sha(json) };
      calls.push({ text, args });
      await hooks.exporting?.(receipt);
      await writeFile(arg('-OutputPath'), text);
      await writeFile(arg('-JsonOutputPath'), json);
      await hooks.afterOutput?.(receipt, arg);
      return { code: 0, stdout: 'OWNED_EXCEL_PID|123|456\n' + JSON.stringify(receipt) };
    };
    return instance;
  };
  const read = (includeVba = true, format = 'markdown') => ({
    workbookUri: target, workbookSha256: sha('approved'), includeVba, format,
    async assertUnchanged() { assert.equal(await readFile(target.fsPath, 'utf8'), 'approved'); },
  });
  return { target, state, prompts, panels, calls, hooks, service, read, workspace, clipboard, window: vscode.window };
}

test('copying a generated context is limited to the active workbook or its own export', async t => {
  const { target, service, clipboard, window } = await harness(t);
  const instance = service();
  const other = uri(path.join(path.dirname(target.fsPath), 'Planning.xlsm'));
  await writeFile(other.fsPath, 'planning');
  const setActive = resource => { window.activeTextEditor = { document: { uri: resource } }; };
  const context = await instance.exportWorkbook(target, { includeVba: false });
  assert.ok(context);

  setActive(other);
  assert.equal(await instance.copyGeneratedContext(true), false);
  assert.deepEqual(clipboard, []);

  for (const resource of [target, context.markdownUri, context.jsonUri]) {
    setActive(resource);
    assert.equal(await instance.copyGeneratedContext(true), true);
  }
  assert.deepEqual(clipboard, ['approved', 'approved', 'approved']);

  setActive(target);
  const readContext = instance.readExportedContext.bind(instance);
  instance.readExportedContext = async (...args) => {
    const text = await readContext(...args);
    setActive(other);
    return text;
  };
  assert.equal(await instance.copyGeneratedContext(true), false);
  assert.equal(clipboard.length, 3);
});

test('copying from a diff follows the focused side', async t => {
  const { target, service, clipboard, window } = await harness(t);
  const instance = service();
  const context = await instance.exportWorkbook(target, { includeVba: false });
  const unrelated = uri(path.join(path.dirname(target.fsPath), 'Planning.md'));
  await writeFile(unrelated.fsPath, 'planning');

  for (const [original, modified] of [[unrelated, context.markdownUri], [context.markdownUri, unrelated]]) {
    window.tabGroups = { activeTabGroup: { activeTab: { input: { original, modified } } } };
    window.activeTextEditor = { document: { uri: unrelated } };
    assert.equal(await instance.copyGeneratedContext(true), false);
    window.activeTextEditor = { document: { uri: context.markdownUri } };
    assert.equal(await instance.copyGeneratedContext(true), true);
  }
  assert.deepEqual(clipboard, ['approved', 'approved']);
});

test('copying recognizes a local alias of the same workbook', async t => {
  const { target, service, clipboard, window } = await harness(t);
  const instance = service();
  await instance.exportWorkbook(target, { includeVba: false });
  const directory = path.dirname(target.fsPath);
  const alias = path.join(directory, 'linked');
  await symlink(directory, alias, 'junction');
  window.activeTextEditor = { document: { uri: uri(path.join(alias, path.basename(target.fsPath))) } };
  assert.equal(await instance.copyGeneratedContext(true), true);
  assert.deepEqual(clipboard, ['approved']);
});

test('developer restore needs an exact host binding and fresh native consent', async t => {
  const { target, state, prompts, panels, hooks, service, workspace } = await harness(t);
  const creator = service();
  const project = await creator.exportWorkbook(target, { includeVba: true });
  const folder = await creator.writeDeveloperWorkspaceMarker(project);
  const file = path.join(folder.fsPath, markerName);
  const marker = JSON.parse(await readFile(file, 'utf8'));
  assert.deepEqual(Object.keys(marker).sort(), ['id', 'schemaVersion']);
  assert.ok(state.size);
  workspace.workspaceFolders = [{ uri: folder }];
  const restore = async () => { const instance = service(); await instance.openDeveloperWorkspaceIfPresent(); return instance.getLastContext(); };
  const other = uri(path.join(path.dirname(target.fsPath), 'Other.xlsm'));
  await writeFile(other.fsPath, 'approved');
  const alternate = await creator.exportWorkbook(other, { includeVba: true });
  const otherFolder = await creator.writeDeveloperWorkspaceMarker(alternate);
  const copied = JSON.parse(await readFile(path.join(otherFolder.fsPath, markerName), 'utf8'));
  for (const invalid of [copied, { ...marker, workbookPath: other.fsPath }, { ...marker, id: randomUUID() },
    { schemaVersion: 1, workbookPath: other.fsPath, workbookSha256: sha('approved'), ...project.paths }]) {
    await writeFile(file, JSON.stringify(invalid));
    assert.equal(await restore(), undefined);
  }
  assert.equal(prompts.length, 0);
  await writeFile(file, JSON.stringify(marker));
  assert.equal(await restore(), undefined, 'dismissal must not activate a project');
  assert.equal(prompts.length, 1);
  assert.equal(prompts[0].options.modal, true);
  assert.ok(prompts[0].options.detail.includes(JSON.stringify(target.fsPath)));
  hooks.accept = true;
  hooks.duringPrompt = () => writeFile(target.fsPath, 'modified');
  assert.equal(await restore(), undefined);
  await writeFile(target.fsPath, 'approved');
  hooks.duringPrompt = () => writeFile(file, JSON.stringify(copied));
  assert.equal(await restore(), undefined);
  await writeFile(file, JSON.stringify(marker));
  hooks.duringPrompt = undefined;
  assert.equal(panels.length, 0);
  hooks.preparing = () => writeFile(target.fsPath, 'updated during prepare');
  assert.equal(await restore(), undefined);
  assert.deepEqual(panels.map(([action]) => action), ['prepare']);
  hooks.preparing = undefined;
  panels.length = 0;
  await writeFile(target.fsPath, 'approved');
  const restored = await restore();
  assert.equal(restored?.workbookUri.fsPath, target.fsPath, hooks.lastError);
  assert.equal(restored.paths.jsonPath, project.paths.jsonPath);
  assert.deepEqual(panels.map(([action]) => action), ['prepare', 'open']);
  state.clear();
  assert.equal(await restore(), undefined, 'a marker without a host binding is inert');
});

test('each approved read runs its own exporter and reads only its verified snapshot', async t => {
  const { target, service, read, hooks, calls } = await harness(t);
  const instance = service();
  const approval = read();
  const options = { requestedByTool: true, includeVba: true, readApproval: approval };
  const blocked = Promise.withResolvers();
  const started = Promise.withResolvers();
  hooks.exporting = async () => { if (calls.length === 1) { started.resolve(); await blocked.promise; } };
  await writeFile(target.fsPath, 'previous version');
  const manual = instance.exportWorkbook(target, { includeVba: true });
  await started.promise;
  await writeFile(target.fsPath, 'approved');
  const pending = instance.exportWorkbook(target, options);
  await new Promise(resolve => setImmediate(resolve));
  blocked.resolve();
  const [unapproved, approved] = await Promise.all([manual, pending]);
  assert.equal(calls.length, 2, 'AI cannot join a running manual export');
  assert.deepEqual(calls.map(call => call.text), ['previous version', 'approved']);
  assert.notEqual(approved, unapproved);
  const { args } = calls[1];
  assert.equal(args[args.indexOf('-ExpectedSourceSha256') + 1], approval.workbookSha256);
  await writeFile(approved.paths.markdownPath, 'a later unrelated export');
  await assert.rejects(instance.readExportedContext(unapproved, 'markdown', approval));
  await assert.rejects(instance.readExportedContext(approved, 'markdown', read()));
  await assert.rejects(instance.readExportedContext(approved, 'json', approval));
  assert.equal(await instance.readExportedContext(approved, 'markdown', approval), 'approved');
  await assert.rejects(instance.readExportedContext(approved, 'markdown', approval), 'snapshot must be single-use');
  const jsonApproval = read(false, 'json');
  const data = await instance.exportWorkbook(target, { ...options, includeVba: false, readApproval: jsonApproval });
  assert.deepEqual(JSON.parse(await instance.readExportedContext(data, 'json', jsonApproval)), { text: 'approved', includeVba: false });
});

test('source, mode, digest and output drift abort before disclosure', async t => {
  const { target, service, read, hooks } = await harness(t);
  const instance = service();
  const run = (approval = read()) => instance.exportWorkbook(target, { requestedByTool: true, includeVba: true, readApproval: approval });
  await assert.rejects(run(read(false)));
  for (const change of [
    result => { result.sourceSha256 = sha('other version'); },
    result => { result.includeVba = false; },
    result => { delete result.markdownSha256; },
    result => { result.success = false; },
    (_, arg) => writeFile(arg('-OutputPath'), 'other output'),
    (_, arg) => writeFile(arg('-JsonOutputPath'), '{"other":true}'),
  ]) {
    hooks.afterOutput = change;
    await assert.rejects(run());
  }
  hooks.afterOutput = undefined;
  assert.ok(await run(), 'a failed request must not poison the next export');
});

test('PowerShell checks the locked stream and hashes the exact UTF-8 output', t => {
  const ps = process.platform === 'win32' ? 'powershell.exe' : 'pwsh';
  const script = path.resolve(import.meta.dirname, '../scripts/office-ai-export.ps1');
  const cmd = `
    $ErrorActionPreference = 'Stop'
    $tokens = $null; $errors = $null
    $ast = [Management.Automation.Language.Parser]::ParseFile($env:EXPORT_SCRIPT, [ref]$tokens, [ref]$errors)
    if ($errors.Count) { throw 'Exporter did not parse.' }
    foreach ($name in @('Get-ExportSha256', 'Open-VerifiedExportSource')) {
      $def = $ast.Find({ param($n) $n -is [Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
      if (-not $def) { throw "Missing $name." }
      Invoke-Expression $def.Extent.Text
    }
    $MaxSourceBytes = 512MB
    $file = [IO.Path]::GetTempFileName()
    try {
      [IO.File]::WriteAllText($file, $env:EXPORT_TEXT, [Text.UTF8Encoding]::new($false))
      $rejected = $false
      try { (Open-VerifiedExportSource $file ('0' * 64)).Dispose() } catch { $rejected = $_.Exception.Message -like '*changed before export*' }
      if (-not $rejected) { throw 'A stale version must be refused and unlocked.' }
      $stream = Open-VerifiedExportSource $file $env:EXPORT_HASH
      try {
        if ([IO.File]::ReadAllText($file) -cne $env:EXPORT_TEXT) { throw 'Read-only access must remain possible.' }
        if ((Get-ExportSha256 -Text $env:EXPORT_TEXT) -cne $env:EXPORT_HASH) { throw 'Text digest mismatch.' }
        if ($env:OS -eq 'Windows_NT') {
          $blocked = $false
          try { [IO.File]::Open($file, 'Open', 'Write', 'ReadWrite').Dispose() } catch { $blocked = $true }
          if (-not $blocked) { throw 'Windows must deny writes during the export.' }
        }
      } finally { $stream.Dispose() }
      [IO.File]::Open($file, 'Open', 'Write', 'ReadWrite').Dispose()
    } finally { [IO.File]::Delete($file) }
  `;
  const text = 'Résumé ✓\r\n';
  const result = spawnSync(ps, ['-NoLogo', '-NoProfile', '-NonInteractive', '-Command', cmd], {
    encoding: 'utf8', timeout: 30000, env: { ...process.env, EXPORT_SCRIPT: script, EXPORT_TEXT: text, EXPORT_HASH: sha(text) },
  });
  if (result.error?.code === 'ENOENT' && process.platform !== 'win32') return t.skip('pwsh unavailable');
  assert.ifError(result.error);
  assert.equal(result.status, 0, result.stderr);
});
