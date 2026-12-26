import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import test from 'node:test';
import { build } from 'esbuild';

// Use the three real webview receivers with synthetic VS Code / Windows boundaries.
const root = resolve(import.meta.dirname, '..');
const require = createRequire(import.meta.url);
const bundle = await build({
  stdin: {
    resolveDir: root,
    contents: `
      export { handleCommonEvent } from './src/provider/compress/commonHandler';
      export { VbaStudioPanel } from './src/excelAiVbaStudio/vbaStudioPanel';
      export { showUserFormPreview } from './src/excelAiVbaStudio/userFormPreview';
    `,
  },
  platform: 'node', format: 'cjs', bundle: true, write: false,
  external: ['vscode'],
  plugins: [{ name: 'synthetic-excel', setup(api) {
    api.onResolve({ filter: /\/(security|platformCapabilities|officeContent)$/ }, args => ({
      path: args.path.split('/').at(-1), namespace: 'stub',
    }));
    api.onLoad({ filter: /.*/, namespace: 'stub' }, ({ path }) => ({
      contents: {
        security: `
          export const canonicalizeWorkbookUri = uri => require('vscode').canonicalize(uri);
          export const assertNoReparsePointChain = async () => {};
          export const assertOwnedDirectory = async () => {};
          export const pathIsInside = () => true;
        `,
        platformCapabilities: `
          export const getPlatformCapabilities = () => ({ nativeExcel: true });
          export const NATIVE_EXCEL_UNAVAILABLE_MESSAGE = 'unavailable';
          export const PORTABLE_PRESERVATION_MESSAGE = 'preserve';
        `,
        officeContent: `
          export const isVirtualUri = () => false;
          export const supportsNativeMacroEditing = () => true;
          export const requiresNativeExcelForEditing = () => true;
          export const getEmbeddedSpreadsheetReadOnlyState = async () => ({ readOnly: false });
          export const assertUriOoxmlPackageUnsignedForMutation = async () => {};
          export const assertExistingUriOoxmlPackageUnsignedForMutation = async () => {};
          export const emitFileOfficeOpen = async () => 'a'.repeat(64);
          export const emitVirtualOfficeOpen = emitFileOfficeOpen;
          export const readUriBytes = async () => new Uint8Array();
        `,
      }[path],
    }));
  } }],
});
const load = new Function('module', 'exports', 'require', '__filename', '__dirname', bundle.outputFiles[0].text);
const file = name => ({ scheme: 'file', fsPath: resolve(name), toString() { return this.fsPath; } });
const source = file('budget.xlsm');
const target = file('Budget.xlsm');

async function fixture(kind) {
  const calls = [], prompts = [];
  const events = new Map();
  const state = { target, answer: async button => button };
  const panel = {
    active: true, visible: true,
    webview: {
      onDidReceiveMessage(fn) { events.set('message', fn); return { dispose() {} }; },
      postMessage: async () => true,
    },
    onDidDispose(fn) { events.set('dispose', fn); return { dispose() {} }; },
    onDidChangeViewState(fn) { events.set('view', fn); return { dispose() {} }; },
  };
  class TabInputCustom { uri = source; viewType = 'excelAiVbaStudio.officeViewer'; }
  const vscode = {
    TabInputCustom, ViewColumn: { Beside: 2 },
    workspace: { isTrusted: true },
    window: {
      tabGroups: { activeTabGroup: { activeTab: { input: new TabInputCustom() } } },
      createWebviewPanel: () => panel,
      showWarningMessage: async (title, options, button) => {
        prompts.push({ title, options, button });
        return state.answer(button);
      },
      showErrorMessage: async () => {},
    },
    canonicalize: async uri => {
      assert.equal(uri.fsPath, source.fsPath);
      return state.target;
    },
    commands: { executeCommand: async (...args) => { calls.push(args); } },
  };
  const mod = { exports: {} };
  load(mod, mod.exports, id => id === 'vscode' ? vscode : require(id), import.meta.filename, root);
  const { handleCommonEvent, VbaStudioPanel, showUserFormPreview } = mod.exports;
  const forged = { command: 'other', workbookUri: file('other.xlsm'), confirmed: true };
  let send, invalidate;
  if (kind === 'spreadsheet') {
    handleCommonEvent(source, { panel, on(type, fn) { events.set(type, fn); return this; }, emit() {} });
    await events.get('init')();
    send = type => events.get(type)(forged);
    invalidate = () => events.get('init')();
  } else if (kind === 'preview') {
    await showUserFormPreview(file('example.frm'), '', source);
    send = type => events.get('message')({ type, ...forged });
    invalidate = () => events.get('dispose')();
  } else {
    const studio = Object.assign(Object.create(VbaStudioPanel.prototype), {
      panel, currentContext: { workbookUri: source }, contextGeneration: 1,
      contextCancellation: { token: { isCancellationRequested: false } },
      openExcel: async (uri, vbe) => calls.push([vbe ? 'excelAiVbaStudio.openVbe' : 'excelAiVbaStudio.openExcel', uri]),
    });
    send = type => studio.handleMessage({ type, generation: 1, ...forged });
    invalidate = () => { studio.contextGeneration++; };
  }
  return { send, invalidate, calls, prompts, state, panel, vscode, events };
}

for (const kind of ['spreadsheet', 'studio', 'preview']) {
  for (const action of ['openExcel', 'openVbe']) {
    test(`${kind}: only a fresh host decision may dispatch ${action} to the canonical target`, async () => {
      const { send, prompts, calls } = await fixture(kind);
      await send(action);
      assert.equal(prompts.length, 1);
      assert.equal(prompts[0].options.modal, true);
      assert.ok(prompts[0].options.detail.includes(target.fsPath));
      assert.match(prompts[0].title, /Excel/);
      assert.equal(prompts[0].title.includes('VBE'), action === 'openVbe');
      assert.deepEqual(calls, [[`excelAiVbaStudio.${action}`, target]]);
      await send(action);
      assert.equal(prompts.length, 1, 'immediate replay is suppressed');
      assert.equal(calls.length, 1);
    });
  }

  test(`${kind}: denied, stale and background requests never launch Excel`, async () => {
    for (const reason of ['deny', 'background', 'untrusted', 'invalidate', 'retarget', 'hide', 'refocus']) {
      const { send, invalidate, calls, prompts, state, panel, vscode, events } = await fixture(kind);
      if (reason === 'background') panel.active = false;
      if (reason === 'untrusted') vscode.workspace.isTrusted = false;
      state.answer = async button => {
        if (reason === 'deny') return undefined;
        if (reason === 'invalidate') await invalidate();
        if (reason === 'retarget') state.target = file('Other.xlsm');
        if (reason === 'hide') panel.visible = false;
        if (reason === 'refocus') {
          panel.active = false;
          events.get('view')();
          panel.active = true;
        }
        return button;
      };
      await send('openVbe');
      assert.deepEqual(calls, [], reason);
      assert.equal(prompts.length, ['background', 'untrusted'].includes(reason) ? 0 : 1, reason);
    }
  });

  test(`${kind}: overlapping requests cannot queue a second approval or launch`, async () => {
    const { send, prompts, calls } = await fixture(kind);
    await Promise.all([send('openExcel'), send('openVbe')]);
    assert.equal(prompts.length, 1);
    assert.deepEqual(calls, [['excelAiVbaStudio.openExcel', target]]);
  });
}

test('a later request cannot reuse a prior host decision or an expired prompt', async t => {
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  const { send, prompts, calls, state } = await fixture('spreadsheet');
  await send('openExcel');
  now += 60_000;
  state.answer = () => prompts[0].button;
  await send('openExcel');
  assert.equal(prompts.length, 2);
  assert.equal(calls.length, 1);
  now += 60_000;
  state.answer = button => { now += 600_000; return button; };
  await send('openVbe');
  assert.equal(prompts.length, 3);
  assert.equal(calls.length, 1);
  now += 60_000;
  state.answer = button => button;
  await send('openVbe');
  assert.equal(prompts.length, 4);
  assert.deepEqual(calls.at(-1), ['excelAiVbaStudio.openVbe', target]);
});
