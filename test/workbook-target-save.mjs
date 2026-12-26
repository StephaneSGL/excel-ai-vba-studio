import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import vm from 'node:vm';
import ts from 'typescript';

// Execute the actual service boundary without loading native Excel services.
const source = await readFile(new URL('../src/excelAiVbaStudio/workbookService.ts', import.meta.url), 'utf8');
const ast = ts.createSourceFile('workbookService.ts', source, ts.ScriptTarget.Latest, true);
const service = ast.statements.find(node => ts.isClassDeclaration(node) && node.name?.text === 'ExcelAiVbaWorkbookService');
const methods = ['findOpenTabForUri', 'ensureActiveWorkbookIsSaved'].map(name => {
  const method = service.members.find(member => member.name?.getText(ast) === name);
  assert.ok(method, `Missing service boundary: ${name}`);
  return method.getText(ast);
});
const helpers = ['isUri', 'getUriFromTabInput', 'sameFile'].map(name => {
  const helper = ast.statements.find(node => ts.isFunctionDeclaration(node) && node.name?.text === name);
  assert.ok(helper, `Missing service helper: ${name}`);
  return helper.getText(ast);
});
const executable = ts.transpileModule(`${helpers.join('\n')}\nclass Service { ${methods.join('\n')} }\nglobalThis.Service = Service;`, {
  compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.CommonJS },
}).outputText;

function uri(name) {
  return { scheme: 'file', authority: '', fsPath: path.resolve(name), toString() { return `file://${this.fsPath}`; } };
}

async function scenario({ activeIsTarget = false, cleanFirst = false, initiallyDirty = true, behavior = 'save', allowSave = true } = {}) {
  const target = uri('/synthetic/Target.xlsm');
  const other = uri('/synthetic/Other.bas');
  const targetTab = { input: { uri: target }, isDirty: initiallyDirty };
  const otherTab = { input: { uri: other }, isDirty: true };
  const tabs = [otherTab, ...(cleanFirst ? [{ input: { uri: target }, isDirty: false }] : []), targetTab];
  const saves = [];
  const warnings = [];
  const vscode = {
    window: { tabGroups: { all: [{ tabs }] }, showWarningMessage: async message => warnings.push(message) },
    workspace: {
      save: async resource => {
        saves.push(resource.fsPath);
        assert.equal(resource.fsPath, target.fsPath, 'Save must be bound to the requested workbook');
        if (behavior === 'throw') throw new Error('save failed');
        if (behavior === 'cancel') return undefined;
        if (behavior === 'wrong-result') { targetTab.isDirty = false; return other; }
        if (behavior === 'closed') { tabs.splice(tabs.indexOf(targetTab), 1); return target; }
        if (behavior !== 'still-dirty') targetTab.isDirty = false;
        return target;
      },
    },
    commands: { executeCommand: async () => {
      const active = activeIsTarget ? targetTab : otherTab;
      saves.push(active.input.uri.fsPath);
      active.isDirty = false;
    } },
  };
  const context = vm.createContext({ vscode, path, setTimeout: callback => { callback(); return 0; } });
  vm.runInContext(executable, context);
  const instance = new context.Service();
  instance.outputChannel = { appendLine() {} };
  const ok = await instance.ensureActiveWorkbookIsSaved(target, allowSave);
  return { ok, saves, warnings, targetTab, otherTab, target, other };
}

const control = await scenario({ activeIsTarget: true });
assert.equal(control.ok, true);
assert.deepEqual(control.saves, [control.target.fsPath]);
assert.equal(control.otherTab.isDirty, true);

const dirtyRead = await scenario({ allowSave: false });
assert.equal(dirtyRead.ok, false);
assert.deepEqual(dirtyRead.saves, []);
assert.equal(dirtyRead.targetTab.isDirty, true);
const cleanRead = await scenario({ allowSave: false, initiallyDirty: false });
assert.equal(cleanRead.ok, true);
assert.deepEqual(cleanRead.saves, []);

const background = await scenario();
assert.deepEqual(background.saves, [background.target.fsPath], 'A pre-save must never save the active, unrelated VBA source');
assert.equal(background.ok, true);
assert.equal(background.otherTab.isDirty, true, 'Unrelated VBA source must retain its unsaved edits');

const duplicates = await scenario({ cleanFirst: true });
assert.equal(duplicates.ok, true);
assert.deepEqual(duplicates.saves, [duplicates.target.fsPath], 'A clean duplicate tab must not hide a dirty target tab');

const clean = await scenario({ initiallyDirty: false });
assert.equal(clean.ok, true);
assert.deepEqual(clean.saves, []);

for (const behavior of ['throw', 'cancel', 'wrong-result', 'closed', 'still-dirty']) {
  const result = await scenario({ behavior });
  assert.equal(result.ok, false, `Pre-save must fail closed for ${behavior}`);
  assert.equal(result.otherTab.isDirty, true);
  assert.deepEqual(result.saves, [result.target.fsPath]);
}

console.log('Workbook target-save regression checks passed (11 scenarios).');
