import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import vm from 'node:vm';
import ts from 'typescript';

// Exercise the actual panel implementation with synthetic editor/native boundaries.
// No workbook, VBA, personal data or filesystem write is executed by these mocks.
const source = await readFile(new URL('../src/excelAiVbaStudio/vbaStudioPanel.ts', import.meta.url), 'utf8');
const ast = ts.createSourceFile('vbaStudioPanel.ts', source, ts.ScriptTarget.Latest, true);
const code = ts.transpileModule(ast.statements.filter(node => !ts.isImportDeclaration(node))
  .map(node => node.getText(ast)).join('\n'), {
  compilerOptions: { target: ts.ScriptTarget.ES2022, module: ts.ModuleKind.CommonJS },
}).outputText;
const contextFor = name => ({
  workbookUri: { fsPath: `/synthetic/${name}.xlsm`, scheme: 'file' },
  paths: { vbaDirectory: `/synthetic/${name}/vba`, outputDirectory: `/synthetic/${name}` },
});
const A = contextFor('A');
const B = contextFor('B');
const sampleProject = {
  categories: [], worksheetNames: ['Sheet1'],
  interactions: {
    macros: [{ qualifiedName: 'Module1.Test', userFormsOpened: [] }],
    worksheetButtons: [{ sheetName: 'Sheet1', name: 'Button1' }],
    worksheetActiveXControls: [{ sheetName: 'Sheet1', name: 'Button1' }],
  },
};

async function harness() {
  const nativeCalls = [], edits = [], writes = [], messages = [], logs = [];
  const hooks = {};
  const invokeHook = async name => { if (hooks[name]) await hooks[name](); };
  const document = {
    uri: { fsPath: `${A.paths.vbaDirectory}/Module1.bas`, scheme: 'file' },
    isDirty: false, version: 1, lineCount: 1,
    getText: () => 'Option Explicit',
    lineAt: () => ({ lineNumber: 0, text: 'Option Explicit' }),
    save: async () => { await invokeHook('save'); return true; },
  };
  const vscode = {
    CancellationTokenSource: class {
      token = { isCancellationRequested: false };
      cancel() { this.token.isCancellationRequested = true; }
      dispose() {}
    },
    Uri: { file: fsPath => ({ fsPath, scheme: 'file' }) },
    ViewColumn: { Active: 1, Beside: 2 },
    WorkspaceEdit: class { replace(...args) { edits.push(args); } },
    Range: class {},
    workspace: {
      onDidChangeTextDocument: () => ({ dispose() {} }),
      onDidSaveTextDocument: () => ({ dispose() {} }),
      openTextDocument: async () => { await invokeHook('open'); return document; },
      applyEdit: async () => { await invokeHook('edit'); return true; },
      getConfiguration: (_name, uri) => ({ get: () => { hooks.configUri = uri; return []; } }),
    },
    window: {
      showWarningMessage: async (_text, _options, choice) => { await invokeHook('warning'); return choice; },
      showInputBox: async options => { await invokeHook('input'); return options.value || 'Example'; },
      showQuickPick: async choices => { await invokeHook('pick'); return choices[0]; },
      showTextDocument: async () => {},
    },
  };
  const sandbox = vm.createContext({
    exports: {}, path, vscode, Buffer,
    randomBytes: () => ({ toString: () => 'synthetic-nonce' }),
    errorMessage: error => error.message,
    assertNoReparsePointChain: async () => { await invokeHook('path'); },
    assertOwnedDirectory: async () => {},
    pathIsInside: (file, dir) => file.startsWith(`${dir}/`),
    buildVbaInteractionGraph: () => sampleProject.interactions,
    fs: { promises: {
      writeFile: async (...args) => { writes.push(args); await invokeHook('write'); },
      readFile: async () => { await invokeHook('read'); return 'Option Explicit'; },
    } },
  });
  vm.runInContext(code, sandbox);
  const panel = new sandbox.exports.VbaStudioPanel(
    { appendLine: line => logs.push(line) },
    {
      prepare: async () => { await invokeHook('prepare'); },
      applySource: async (...args) => {
        await invokeHook('queued');
        if (args[4]?.isCancellationRequested) throw new Error('queued source canceled');
        nativeCalls.push(['source', ...args]); await invokeHook('native'); return { changed: true };
      },
    },
    async (...args) => {
      await invokeHook('queued');
      if (args[2]?.isCancellationRequested) throw new Error('queued designer canceled');
      nativeCalls.push(['designer', ...args]); await invokeHook('native'); return {};
    },
    async () => {},
  );
  panel.panel = {
    reveal() {}, dispose() {},
    webview: { postMessage: async message => { messages.push(message); await invokeHook('status'); return true; } },
  };
  panel.postProject = async () => {};
  panel.buildProject = async () => { await invokeHook('project'); return sampleProject; };
  panel.listSourceFiles = async () => [];
  const switchTo = async target => {
    await panel.open(target);
    panel.componentFiles = new Map([['Module1.bas', `${target.paths.vbaDirectory}/Module1.bas`]]);
  };
  await switchTo(A);
  const send = message => panel.handleMessage({ generation: panel.contextGeneration, ...message });
  return { panel, hooks, switchTo, send, nativeCalls, edits, writes, messages, logs, document, sandbox };
}

// Legitimate source edits still reach the original workbook.
{
  const test = await harness();
  await test.panel.saveSource('Module1.bas', 'Option Explicit');
  assert.equal(test.nativeCalls.length, 1);
  assert.equal(test.nativeCalls[0][1], A);
}

// Changing the workbook while document.save waits must never redirect the write.
{
  const test = await harness();
  test.hooks.save = () => test.switchTo(B);
  await test.panel.saveSource('Module1.bas', 'Option Explicit');
  assert.equal(test.nativeCalls.length, 0, 'a stale save must stop before workbook injection');
}

const actions = [
  { type: 'save', file: 'Module1.bas', source: 'Option Explicit' },
  { type: 'assignFormButton', sheetName: 'Sheet1', controlName: 'Button1', macroName: 'Module1.Test' },
  { type: 'bindActiveX', sheetName: 'Sheet1', controlName: 'Button1', macroName: 'Module1.Test' },
  { type: 'createActiveX' },
  { type: 'create', kind: 'userform' },
  { type: 'create', kind: 'module' },
  { type: 'create', kind: 'class' },
  { type: 'addVisualControl', formName: 'UserForm1', control: {
    type: 'commandButton', name: 'Button1', left: 0, top: 0, width: 80, height: 20,
  } },
  { type: 'updateVisualControl', formName: 'UserForm1', controlName: 'Button1', changes: { caption: 'Example' } },
  { type: 'setUserFormEvent', formName: 'UserForm1', objectName: 'Button1', eventName: 'Click',
    procedureSource: 'Private Sub Button1_Click()\nEnd Sub', replaceExisting: true },
];
let scenarios = 2;
for (const action of actions) {
  const test = await harness();
  await test.send(action);
  assert.equal(test.nativeCalls.length, 1, `${action.type}/${action.kind || ''}: ordinary action remains available`);
  const target = test.nativeCalls[0][0] === 'source' ? test.nativeCalls[0][1].workbookUri : test.nativeCalls[0][1];
  assert.equal(target, A.workbookUri);
  scenarios++;
}

const interruptions = [
  [0, 'path'], [0, 'open'], [0, 'edit'], [0, 'save'],
  [1, 'project'], [1, 'warning'], [1, 'status'], [2, 'warning'],
  [3, 'project'], [3, 'pick', 1], [3, 'pick', 2], [3, 'pick', 3],
  [3, 'input', 1], [3, 'input', 2], [3, 'warning'],
  [4, 'project'], [4, 'input', 1], [4, 'input', 2], [4, 'status'],
  [5, 'path'], [5, 'write'], [5, 'prepare'], [6, 'prepare'],
  [7, 'status'], [8, 'status'], [9, 'warning'],
  [0, 'queued'], [1, 'queued'], [4, 'queued'], [5, 'queued'],
];
for (const [actionIndex, boundary, occurrence = 1] of interruptions) {
  const test = await harness();
  let visits = 0;
  test.hooks[boundary] = async () => { if (++visits === occurrence) await test.switchTo(B); };
  await test.send(actions[actionIndex]);
  assert.ok(visits >= occurrence, `the ${boundary} boundary must actually be reached`);
  assert.equal(test.nativeCalls.length, 0, `${actions[actionIndex].type}: switching during ${boundary}/${occurrence} blocks injection`);
  scenarios++;
}

// Disposal also cancels queued operations; cancellation does not mutate a workbook.
{
  const test = await harness();
  test.hooks.queued = () => test.panel.dispose();
  await test.send(actions[0]);
  assert.equal(test.nativeCalls.length, 0);
  scenarios++;
}

// Reopening the same context invalidates the old action, even with identical paths.
{
  const test = await harness();
  test.hooks.save = () => test.switchTo(A);
  await test.send(actions[0]);
  assert.equal(test.nativeCalls.length, 0);
  scenarios++;
}

// Old or untagged queued webview messages cannot address a same-named B component.
{
  const test = await harness();
  const generation = test.panel.contextGeneration;
  await test.switchTo(B);
  await test.panel.handleMessage({ ...actions[0], generation });
  await test.panel.handleMessage(actions[0]);
  await test.panel.handleMessage(null);
  assert.equal(test.edits.length, 0);
  assert.equal(test.nativeCalls.length, 0);
  scenarios++;
}

// A second mutation is rejected while a confirmation or native operation is pending.
{
  const test = await harness();
  let entered, resume;
  const waiting = new Promise(resolve => { entered = resolve; });
  test.hooks.warning = () => { entered(); return new Promise(resolve => { resume = resolve; }); };
  const first = test.send(actions[1]);
  await waiting;
  await test.send(actions[0]);
  assert.equal(test.edits.length, 0);
  assert.equal(test.nativeCalls.length, 0);
  resume();
  await first;
  assert.equal(test.nativeCalls.length, 1);
  scenarios++;
}

// An editor change during save is retained locally and must not be misreported as injected.
for (const changedText of [false, true]) {
  const test = await harness();
  test.hooks.save = () => {
    if (changedText) test.document.getText = () => 'Option Explicit\n\' newer editor change';
    else test.document.isDirty = true;
  };
  await test.send(actions[0]);
  assert.equal(test.nativeCalls.length, 0);
  assert.ok(test.messages.some(message => message.status === 'error'));
  scenarios++;
}

// Completion belongs to A; never clear B's dirty state or report a committed write as canceled.
for (const action of [actions[0], actions[1]]) {
  const test = await harness();
  test.hooks.native = () => test.switchTo(B);
  await test.send(action);
  assert.equal(test.nativeCalls.length, 1);
  assert.ok(!test.messages.some(message => message.status === 'saved' && message.generation === test.panel.contextGeneration));
  assert.ok(test.logs.some(line => line.includes(A.workbookUri.fsPath)));
  scenarios++;
}

// Refresh failure after a native commit must preserve the successful transaction outcome.
{
  const test = await harness();
  test.panel.postProject = async () => { throw new Error('synthetic refresh failure'); };
  await test.send(actions[1]);
  assert.equal(test.nativeCalls.length, 1);
  assert.ok(test.messages.some(message => message.status === 'saved'));
  assert.ok(!test.messages.some(message => message.status === 'error'));
  scenarios++;
}

// A service-reported refresh warning is displayed without publishing stale project data.
{
  const test = await harness();
  test.panel.designWorkbook = async () => ({ contextRefreshWarning: 'Synthetic committed refresh warning' });
  test.panel.postProject = async () => { throw new Error('stale project must not be published'); };
  await test.send(actions[1]);
  assert.ok(test.messages.some(message => message.status === 'saved'));
  assert.ok(test.messages.some(message => message.status === 'info' && message.message === 'Synthetic committed refresh warning'));
  assert.ok(!test.messages.some(message => message.status === 'error'));
  scenarios++;
}

// A stale asynchronous build must neither publish its project nor replace B's file map.
{
  const test = await harness();
  const actualBuild = Object.getPrototypeOf(test.panel).buildProject;
  test.panel.readManifest = async () => ({ status: 'extracted', modules: [] });
  test.panel.readWorkbookJson = async () => ({ workbook: {}, worksheets: [] });
  test.panel.listSourceFiles = async context => [`${context.paths.vbaDirectory}/Module1.bas`];
  let entered, resume;
  const waiting = new Promise(resolve => { entered = resolve; });
  test.hooks.read = () => { entered(); return new Promise(resolve => { resume = resolve; }); };
  const first = actualBuild.call(test.panel);
  await waiting;
  await test.switchTo(B);
  resume();
  assert.equal(await first, undefined);
  assert.equal(test.panel.componentFiles.get('Module1.bas'), `${B.paths.vbaDirectory}/Module1.bas`);
  scenarios++;
}

// Auto-save captures exactly the saved source; asynchronous preparation cannot inject newer unsaved text.
{
  const test = await harness();
  test.panel.componentFiles.clear();
  test.hooks.prepare = () => { test.document.getText = () => "' unsaved replacement"; };
  await test.panel.handleExternalDocumentSave(test.document);
  assert.equal(test.nativeCalls.length, 0);
  scenarios++;
}

// Windows case aliases must not bypass suppression of the panel's own save event.
{
  const test = await harness();
  test.panel.savingFiles.add(test.panel.sourceKey(test.document.uri.fsPath.toUpperCase()));
  await test.panel.handleExternalDocumentSave(test.document);
  assert.equal(test.nativeCalls.length, 0);
  scenarios++;
}

// Exercise the generated webview drag handler: a pointerup retained by window must
// keep the generation of its original form, not acquire the next workbook's token.
for (const stale of [false, true]) {
  const test = await harness();
  const html = test.panel.getHtml({});
  const script = /<script nonce="synthetic-nonce">([\s\S]*?)<\/script>/.exec(html)?.[1];
  assert.ok(script);
  assert.doesNotThrow(() => new vm.Script(script));
  const webAst = ts.createSourceFile('webview.js', script, ts.ScriptTarget.Latest, true);
  let dragSource, sendSource;
  const find = node => {
    if (ts.isFunctionDeclaration(node) && node.name?.text === 'bindDesignerDrag') dragSource = node.getText(webAst);
    if (ts.isVariableStatement(node) && node.declarationList.declarations.some(item => item.name.getText(webAst) === 'sendMessage')) sendSource = node.getText(webAst);
    ts.forEachChild(node, find);
  };
  find(webAst);
  assert.ok(dragSource && sendSource);
  const events = new Map(), sent = [];
  let down;
  const state = { generation: 1 };
  const element = {
    dataset: { name: 'Button1' }, style: { left: '4px', top: '8px' },
    addEventListener: (_name, handler) => { down = handler; },
  };
  const webContext = vm.createContext({
    state,
    vscode: { postMessage: message => sent.push(message) },
    designerView: { querySelectorAll: () => [element] },
    selectDesignControl() {},
    window: { addEventListener: (name, handler) => events.set(name, handler), removeEventListener: name => events.delete(name) },
  });
  vm.runInContext(`${sendSource}\n${dragSource}`, webContext);
  webContext.bindDesignerDrag({ name: 'UserForm1', controls: [{ name: 'Button1', left: 4, top: 8, width: 80, height: 20 }] }, {});
  down({ preventDefault() {}, target: { classList: { contains: () => false } }, clientX: 0, clientY: 0 });
  if (stale) state.generation = 2;
  events.get('pointerup')();
  assert.equal(sent.length, stale ? 0 : 1);
  if (!stale) assert.equal(sent[0].generation, 1);
  assert.equal(events.size, 0);
  scenarios++;
}

console.log(`VBA Studio context boundary checks passed (${scenarios} scenarios; editor/native APIs simulated).`);
