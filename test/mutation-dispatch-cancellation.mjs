import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import vm from 'node:vm';
import ts from 'typescript';

// Exercise the actual dispatch functions. Processes/filesystem are synthetic:
// no Excel process, workbook or PowerShell script is run by these tests.
async function extract(file, className, name) {
  const source = await readFile(new URL(`../src/${file}`, import.meta.url), 'utf8');
  const ast = ts.createSourceFile(file, source, ts.ScriptTarget.Latest, true);
  const declaration = className
    ? ast.statements.find(node => ts.isClassDeclaration(node) && node.name?.text === className)
    : undefined;
  const member = className
    ? declaration.members.find(node => node.name?.getText(ast) === name)
    : ast.statements.find(node => ts.isFunctionDeclaration(node) && node.name?.text === name);
  assert.ok(member);
  const code = className
    ? `class Subject { ${member.getText(ast)} }; globalThis.Subject = Subject;`
    : member.getText(ast).replace(/^export /, '') + `; globalThis.subject = ${name};`;
  return ts.transpileModule(code, { compilerOptions: { target: ts.ScriptTarget.ES2022 } }).outputText;
}
const powershellCode = await extract('excelAiVbaStudio/workbookService.ts', 'ExcelAiVbaWorkbookService', 'runPowerShell');
const helperCode = await extract('excelAiVbaStudio/vbaWritebackService.ts', 'VbaWritebackService', 'invokeHelper');
const nativeCode = await extract('provider/nativeExcelBridge.ts', undefined, 'applyNativeExcelEdits');
const approved = 'a'.repeat(64), committed = 'b'.repeat(64);
let scenarios = 0;

for (const route of ['powershell', 'helper', 'native']) {
  for (const cancelAt of ['preflight', 'request', 'dispatched', 'never']) {
    if (route === 'powershell' && cancelAt === 'request') continue;
    const token = {
      isCancellationRequested: false,
      onCancellationRequested(callback) { this.callback = callback; return { dispose() {} }; },
      cancel() { this.isCancellationRequested = true; this.callback?.(); },
    };
    let launched = 0, removed = 0, killed = 0;
    const maybeCancel = phase => { if (cancelAt === phase) token.cancel(); };
    const makeChild = () => {
      launched++;
      const child = new EventEmitter();
      child.stdout = new EventEmitter(); child.stderr = new EventEmitter();
      child.stdout.setEncoding = child.stderr.setEncoding = () => {};
      child.exitCode = null; child.signalCode = null;
      child.kill = () => { killed++; return true; };
      queueMicrotask(() => {
        maybeCancel('dispatched');
        child.stdout.emit('data', '{"ok":true}');
        child.exitCode = 0;
        child.emit('close', 0, null);
      });
      return child;
    };
    const files = {
      access: async () => maybeCancel('preflight'),
      realpath: async value => { maybeCancel('preflight'); return value; },
      writeFile: async () => maybeCancel('request'),
      rm: async () => { removed++; },
    };
    const context = vm.createContext({
      ...path, path, Buffer, process, Math, Date, setTimeout, clearTimeout,
      vscode: { CancellationError: class extends Error {} },
      fs: route === 'native' ? files : { promises: files, constants: { R_OK: 4 } },
      assertNoReparsePointChain: async () => {}, ensureOwnedDirectory: async () => {},
      assertSafeZoneIdentifierForNativeAutomation: async () => {},
      assertOoxmlPackageUnsignedForMutation: async () => {},
      assertOoxmlHasNoXlmMacroSheetsForAutomation: async () => {},
      MAX_REQUEST_BYTES: 5 * 1024 * 1024, WRITEBACK_TIMEOUT_MS: 1000,
      MAX_NATIVE_EDIT_PAYLOAD_BYTES: 4 * 1024 * 1024, NATIVE_EDIT_TIMEOUT_MS: 1000,
      getPowerShellPath: () => 'synthetic-powershell', getExtensionRoot: () => '/synthetic/extension',
      randomUUID: () => 'synthetic-id', tmpdir: () => '/synthetic/tmp',
      validateNativeEdits: (_path, operations) => operations,
      parseHelperResult: () => ({ ok: true, workbookSha256: committed }),
      parseNativeEditResult: () => ({ backupPath: '/synthetic/.excel-ai-vba-backups/book.xlsm', workbookSha256: committed }),
      getFileSha256: async value => value.includes('backups') ? approved : committed,
      spawn: makeChild,
      execFile: (...args) => {
        const callback = args.at(-1), child = makeChild();
        queueMicrotask(() => callback(null, '{"ok":true}', ''));
        return child;
      },
    });
    vm.runInContext(route === 'powershell' ? powershellCode : route === 'helper' ? helperCode : nativeCode, context);
    let invoke;
    if (route === 'native') {
      invoke = () => context.subject('/synthetic/book.xlsm', [], approved, token);
    } else {
      const instance = new context.Subject();
      instance.extensionContext = { asAbsolutePath: value => value };
      instance.appendProcessOutput = () => {};
      invoke = route === 'powershell'
        ? () => instance.runPowerShell('synthetic-script', [], '/synthetic', {
          cancellationToken: token, finishTransactionOnCancellation: true, timeoutMs: 1000, cleanupOwnedExcel: true,
        })
        : () => instance.invokeHelper({ workbookUri: { fsPath: '/synthetic/book.xlsm' }, paths: { outputDirectory: '/synthetic' } }, {}, token);
    }
    if (cancelAt === 'preflight' || cancelAt === 'request') {
      await assert.rejects(invoke(), error => error.constructor === context.vscode.CancellationError);
      assert.equal(launched, 0, `${route}: canceled transaction must never launch`);
      if (cancelAt === 'request') assert.equal(removed, 1, `${route}: canceled request is removed`);
    } else {
      const result = await invoke();
      assert.equal(launched, 1);
      assert.equal(killed, 0, `${route}: dispatched atomic write must finish`);
      assert.equal(route === 'powershell' ? result.code : result.workbookSha256, route === 'powershell' ? 0 : committed);
    }
    scenarios++;
  }
}
console.log(`Mutation dispatch cancellation passed (${scenarios} scenarios; filesystem and native processes simulated).`);
