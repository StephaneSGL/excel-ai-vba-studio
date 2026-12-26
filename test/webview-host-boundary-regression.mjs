import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { dirname, resolve } from 'node:path';
import { build } from 'esbuild';

// Synthetic host and native bridges only. No workbook, Excel process or user file is opened.
const root = resolve(import.meta.dirname, '..');
const require = createRequire(import.meta.url);
const sourceHash = 'a'.repeat(64);
const uri = name => ({ scheme: 'file', fsPath: `/synthetic/${name}`, toString: () => `file:///synthetic/${name}` });
let receiveMessage;
let disposePanel;
let changeFile;
let changeDocument;
const nativeCalls = [];
const notices = [];
const state = { open: undefined, blockNative: undefined, disposedWatcher: 0, disposedDocument: 0, hostSaves: [] };
globalThis.__webviewBoundary = { state, uri, nativeCalls, notices, sourceHash,
  receive: fn => { receiveMessage = fn; },
  dispose: fn => { disposePanel = fn; },
  watch: fn => { changeFile = fn; },
  document: fn => { changeDocument = fn; },
};

const vscode = `
const test = globalThis.__webviewBoundary;
export class CancellationError extends Error { constructor() { super('Cancelled'); } }
export class CancellationTokenSource {
  token = { isCancellationRequested: false };
  cancel() { this.token.isCancellationRequested = true; }
  dispose() {}
}
export const Uri = { file: test.uri };
export class TabInputCustom {
  constructor(uri) { this.uri = uri; this.viewType = 'excelAiVbaStudio.officeViewer'; }
}
export const workspace = {
  save: async uri => { test.state.hostSaves.push(['save', uri.toString()]); return uri; },
  saveAs: async uri => { test.state.hostSaves.push(['saveAs', uri.toString()]); return uri; },
  getWorkspaceFolder: () => undefined,
  createFileSystemWatcher: () => ({
    onDidChange: test.watch,
    dispose: () => { test.state.disposedWatcher += 1; },
  }),
  onDidChangeTextDocument: fn => { test.document(fn); return { dispose() { test.state.disposedDocument += 1; } }; },
};
export const commands = { executeCommand: async command => {
  if (command.startsWith('workbench.action.files.save')) test.state.hostSaves.push([command]);
} };
export const window = {
  tabGroups: { activeTabGroup: { get activeTab() { return { input: new TabInputCustom(test.state.activeUri) }; } } },
  showErrorMessage: async value => test.notices.push(value),
  showWarningMessage: async (value, options, action) => {
    test.notices.push(value);
    if (options?.modal) return test.state.confirm?.(options, action);
  },
  createOutputChannel: () => ({ show() {}, appendLine() {} }),
};
`;

async function load(relative, common = false) {
  const result = await build({
    entryPoints: [resolve(root, relative)], bundle: true, write: false,
    format: 'cjs', platform: 'node', target: 'node20', logLevel: 'silent',
    plugins: [{ name: 'synthetic-host', setup(api) {
      api.onResolve({ filter: /^vscode$/ }, () => ({ path: 'vscode', namespace: 'synthetic' }));
      if (common) api.onResolve({ filter: /(?:officeContent|platformCapabilities|nativeExcelBridge|portableFileSave|ooxmlPackageSignature)$/ }, args => ({ path: args.path, namespace: 'synthetic' }));
      api.onLoad({ filter: /.*/, namespace: 'synthetic' }, args => {
        let contents = vscode;
        if (args.path.endsWith('officeContent')) contents = `
          const test = globalThis.__webviewBoundary;
          export const isVirtualUri = () => false;
          export const supportsNativeMacroEditing = () => true;
          export const requiresNativeExcelForEditing = () => true;
          export const getEmbeddedSpreadsheetReadOnlyState = async () => { await test.state.blockReadOnly; return { readOnly: false, readOnlyReason: 'native-excel-editing' }; };
          export const assertUriOoxmlPackageUnsignedForMutation = async () => {};
          export const assertExistingUriOoxmlPackageUnsignedForMutation = async () => {};
          export const emitFileOfficeOpen = async (handler, uri, options) => { test.state.open = options; return test.sourceHash; };
          export const emitVirtualOfficeOpen = async () => test.sourceHash;
          export const readUriBytes = async () => new Uint8Array();
        `;
        if (args.path.endsWith('platformCapabilities')) contents = `
          export const getPlatformCapabilities = () => ({ nativeExcel: true });
          export const NATIVE_EXCEL_UNAVAILABLE_MESSAGE = 'Native unavailable';
          export const PORTABLE_PRESERVATION_MESSAGE = 'Preservation required';
        `;
        if (args.path.endsWith('nativeExcelBridge')) contents = `
          export async function applyNativeExcelEdits(...args) {
            globalThis.__webviewBoundary.nativeCalls.push(args);
            await globalThis.__webviewBoundary.state.blockNative;
          }
        `;
        if (args.path.endsWith('portableFileSave')) contents = `
          export const createPortableFile = () => { throw new Error('Unexpected portable write'); };
          export const savePortableFile = () => { throw new Error('Unexpected portable write'); };
          export const saveWindowsFile = () => { throw new Error('Unexpected Windows write'); };
          export const getWindowsSaveIdentity = async () => 'synthetic';
        `;
        if (args.path.endsWith('ooxmlPackageSignature')) contents = `
          export const OOXML_PACKAGE_SIGNATURE_VERIFICATION_BLOCKED_MESSAGE = 'Unverified signature';
          export const OOXML_PACKAGE_SIGNATURE_WRITE_BLOCKED_MESSAGE = 'Signed package';
          export const getPortableXlsxPreservationIssue = async () => undefined;
        `;
        return { contents, loader: 'ts' };
      });
    } }],
  });
  const module = { exports: {} };
  const filename = resolve(root, relative);
  new Function('module', 'exports', 'require', '__filename', '__dirname', result.outputFiles[0].text)(module, module.exports, require, filename, dirname(filename));
  return module.exports;
}

function syntheticHandler() {
  const callbacks = new Map();
  return {
    panel: { title: '' }, events: [],
    on(event, callback) { callbacks.set(event, callback); return this; },
    emit(event, payload) { this.events.push({ event, payload }); return this; },
    call(event, payload) { return callbacks.get(event)(payload); },
  };
}

try {
  const { Handler } = await load('src/common/handler.ts');
  const counts = { init: 0, fileChange: 0, externalUpdate: 0, dispose: 0 };
  const panel = {
    onDidDispose: fn => { disposePanel = fn; },
    webview: { onDidReceiveMessage: fn => { receiveMessage = fn; }, postMessage: async () => {} },
  };
  const documentUri = uri('bound.xlsx');
  const handler = Handler.bind(panel, documentUri);
  for (const event of Object.keys(counts)) handler.on(event, () => { counts[event] += 1; });
  receiveMessage({ type: 'init' });
  assert.equal(counts.init, 1, 'ordinary webview initialization must still work');
  for (const event of ['dispose', 'fileChange', 'externalUpdate']) receiveMessage({ type: event });
  assert.deepEqual(counts, { init: 1, fileChange: 0, externalUpdate: 0, dispose: 0 }, 'webview cannot impersonate host lifecycle events');
  changeFile(documentUri);
  changeDocument({ document: { uri: documentUri }, contentChanges: [{}] });
  assert.equal(counts.fileChange, 1, 'real file watcher event is retained');
  assert.equal(counts.externalUpdate, 1, 'real document event is retained');
  disposePanel();
  receiveMessage({ type: 'init' });
  assert.deepEqual(counts, { init: 1, fileChange: 1, externalUpdate: 1, dispose: 1 }, 'disposed webview must not trigger host callbacks');
  assert.equal(state.disposedWatcher, 1);
  assert.equal(state.disposedDocument, 1);

  const { handleCommonEvent } = await load('src/provider/compress/commonHandler.ts', true);
  const common = syntheticHandler();
  let session;
  handleCommonEvent(uri('native.xlsm'), common, {
    markChanged() {}, registerSession(value) { session = value; return { dispose() {} }; },
  });
  await common.call('init');
  const generation = state.open.nativeLoadGeneration;
  const nativePayload = { operations: [{ kind: 'cell', sheet: 'Synthetic', address: 'A1', value: 'synthetic' }], expectedWorkbookSha256: sourceHash, nativeLoadGeneration: generation };
  await common.call('saveNative', nativePayload);
  assert.equal(nativeCalls.length, 0, 'a loaded snapshot alone does not authorize saving');
  common.panel.active = true;
  state.activeUri = uri('native.xlsm');
  await common.call('requestHostSave');
  assert.deepEqual(state.hostSaves, [], 'an active webview cannot issue its own save authorization');
  state.confirm = (options, action) => {
    assert.ok(options.detail.includes(state.activeUri.toString()));
    return action;
  };
  await common.call('requestHostSave');
  await common.call('requestHostSaveAs');
  assert.deepEqual(state.hostSaves, [['save', state.activeUri.toString()], ['saveAs', state.activeUri.toString()]]);
  state.confirm = (_options, action) => { state.activeUri = uri('unrelated.xlsx'); return action; };
  await common.call('requestHostSave');
  assert.equal(state.hostSaves.length, 2, 'an editor switch during confirmation cancels the command');
  state.confirm = undefined;
  const forgedSave = session.save().catch(error => error);
  const forgedId = common.events.at(-1).payload.requestId;
  await common.call('saveNative', { ...nativePayload, requestId: forgedId, expectedWorkbookSha256: 'b'.repeat(64) });
  assert.ok(await forgedSave instanceof Error);
  assert.equal(nativeCalls.length, 0, 'webview cannot replace the trusted source snapshot hash');
  const delayedTimer = session.save().catch(error => error);
  const delayedId = common.events.at(-1).payload.requestId;
  assert.notEqual(delayedId, forgedId);
  const now = Date.now;
  try {
    const late = now() + 120_001;
    Date.now = () => late;
    await common.call('saveNative', { ...nativePayload, requestId: delayedId });
  } finally { Date.now = now; }
  assert.match((await delayedTimer).message, /timed out|expired/i);
  assert.equal(nativeCalls.length, 0, 'the deadline holds even if the timer callback has not run yet');
  let releaseReload;
  state.blockReadOnly = new Promise(resolve => { releaseReload = resolve; });
  const reload = session.revert();
  await new Promise(resolve => setImmediate(resolve));
  const beforeReloadSave = common.events.length;
  try {
    await assert.rejects(session.save(), /snapshot|loading/i);
    await assert.rejects(session.saveAs(uri('copy.xlsx')), /snapshot|loading/i);
    assert.equal(common.events.length, beforeReloadSave, 'a reload cannot issue requests against a previous snapshot');
  } finally {
    releaseReload();
    await reload;
    state.blockReadOnly = undefined;
  }
  nativePayload.nativeLoadGeneration = state.open.nativeLoadGeneration;
  let releaseNative;
  state.blockNative = new Promise(resolve => { releaseNative = resolve; });
  const saveResult = session.save();
  nativePayload.requestId = common.events.at(-1).payload.requestId;
  const first = common.call('saveNative', nativePayload);
  for (let attempt = 0; attempt < 30 && nativeCalls.length === 0; attempt += 1) await new Promise(resolve => setImmediate(resolve));
  await common.call('saveNative', nativePayload);
  assert.equal(nativeCalls.length, 1, 'only one native save may use a loaded snapshot');
  releaseNative();
  await first;
  await saveResult;
  assert.equal(nativeCalls[0][0], '/synthetic/native.xlsm');
  assert.equal(nativeCalls[0][2], sourceHash);
  state.blockNative = undefined;
  const second = session.saveAs(uri('first.xlsx'));
  const secondResult = second.catch(error => error);
  assert.equal(session.saveAs(uri('first.xlsx')), second, 'same destination coalesces');
  const different = session.saveAs(uri('second.xlsx'));
  const differentResult = different.catch(error => error);
  // Release every pending promise even if a regression coalesces distinct destinations.
  await common.call('saveRejected', { requestId: common.events.at(-1).payload.requestId, message: 'Synthetic cleanup' });
  assert.match((await differentResult).message, /different|another.*destination/i, 'different Save As destinations must not share a completion');
  assert.match((await secondResult).message, /Synthetic cleanup/);
  const callerCancellation = () => {
    const callbacks = new Set();
    const token = { isCancellationRequested: false,
      onCancellationRequested(callback) { callbacks.add(callback); return { dispose() { callbacks.delete(callback); } }; },
    };
    return { token, callbacks, cancel() { token.isCancellationRequested = true; for (const callback of callbacks) callback(); } };
  };
  const waitingCancellation = callerCancellation();
  const waiting = session.save(waitingCancellation.token).catch(error => error);
  const waitingId = common.events.at(-1).payload.requestId;
  waitingCancellation.cancel();
  assert.match((await waiting).message, /Cancelled/);
  assert.equal(waitingCancellation.callbacks.size, 0, 'cancelled caller subscription is released');
  await common.call('saveNative', { ...nativePayload, requestId: waitingId });
  assert.equal(nativeCalls.length, 1, 'caller cancellation while awaiting serialization prevents the native bridge');
  const beforeCancelled = common.events.length;
  await assert.rejects(session.save(waitingCancellation.token), /Cancelled/);
  assert.equal(common.events.length, beforeCancelled, 'already-cancelled request emits nothing');
  let finishCancelledPreflight;
  state.blockReadOnly = new Promise(resolve => { finishCancelledPreflight = resolve; });
  const preflightCancellation = callerCancellation();
  const callerPreflightResult = session.save(preflightCancellation.token).catch(error => error);
  const callerPreflight = common.call('saveNative', {
    ...nativePayload, requestId: common.events.at(-1).payload.requestId,
    nativeLoadGeneration: state.open.nativeLoadGeneration,
  });
  preflightCancellation.cancel();
  finishCancelledPreflight();
  await callerPreflight;
  assert.match((await callerPreflightResult).message, /cancelled/);
  assert.equal(nativeCalls.length, 1, 'caller cancellation during preflight prevents native launch');
  assert.equal(preflightCancellation.callbacks.size, 0);
  state.blockReadOnly = undefined;

  const saveAsCancellation = callerCancellation();
  const cancelledSaveAs = session.saveAs(uri('cancelled.xlsx'), saveAsCancellation.token).catch(error => error);
  saveAsCancellation.cancel();
  assert.match((await cancelledSaveAs).message, /Cancelled/);

  const backup = session.backup().catch(error => error);
  await common.call('backupState', { requestId: common.events.at(-1).payload.requestId, sheets: [], sourceSha256: 'b'.repeat(64) });
  assert.match((await backup).message, /source.*match/, 'backup cannot forge a new source fingerprint');

  const realSetTimeout = globalThis.setTimeout;
  let expire;
  let timeoutResult;
  let timeoutId;
  try {
    globalThis.setTimeout = (callback, delay, ...args) => {
      if (delay !== 120_000) return realSetTimeout(callback, delay, ...args);
      expire = callback;
      return {};
    };
    timeoutResult = session.save().catch(error => error);
    timeoutId = common.events.at(-1).payload.requestId;
  } finally {
    globalThis.setTimeout = realSetTimeout;
  }
  expire();
  assert.match((await timeoutResult).message, /Timed out/);
  await common.call('saveNative', { ...nativePayload, requestId: timeoutId });
  assert.equal(nativeCalls.length, 1, 'response after simulated timeout cannot reach the native bridge');

  const expired = session.save().catch(error => error);
  const expiredId = common.events.at(-1).payload.requestId;
  await session.revert();
  assert.match((await expired).message, /cancelled by revert/);
  await common.call('saveNative', { ...nativePayload, requestId: expiredId });
  assert.equal(nativeCalls.length, 1, 'reverted native serialization cannot reach the native bridge');

  let releasePreflight;
  state.blockReadOnly = new Promise(resolve => { releasePreflight = resolve; });
  const preflightResult = session.save().catch(error => error);
  const preflight = common.call('saveNative', {
    ...nativePayload, requestId: common.events.at(-1).payload.requestId,
    nativeLoadGeneration: state.open.nativeLoadGeneration,
  });
  await common.call('dispose');
  releasePreflight();
  await preflight;
  assert.match((await preflightResult).message, /closed/);
  assert.equal(nativeCalls.length, 1, 'dispose during preflight prevents native launch');
  state.blockReadOnly = undefined;

  const closing = syntheticHandler();
  let closingSession;
  handleCommonEvent(uri('closing.xlsm'), closing, {
    markChanged() {}, registerSession(value) { closingSession = value; return { dispose() {} }; },
  });
  await closing.call('init');
  let finishStartedNative;
  state.blockNative = new Promise(resolve => { finishStartedNative = resolve; });
  const closingResult = closingSession.save().catch(error => error);
  const startedNative = closing.call('saveNative', {
    ...nativePayload, requestId: closing.events.at(-1).payload.requestId,
    nativeLoadGeneration: state.open.nativeLoadGeneration,
  });
  for (let attempt = 0; attempt < 30 && nativeCalls.length < 2; attempt += 1) await new Promise(resolve => setImmediate(resolve));
  assert.equal(nativeCalls.length, 2, 'synthetic native transaction started');
  const token = nativeCalls[1][3];
  await closing.call('dispose');
  assert.equal(token.isCancellationRequested, true, 'dispose forwards native cancellation');
  finishStartedNative();
  await startedNative;
  assert.match((await closingResult).message, /closed/);
  assert.equal(closing.events.some(event => event.event === 'saveDone'), false, 'completion must not mark a disposed editor clean');
  state.blockNative = undefined;

  const committed = syntheticHandler();
  let committedSession;
  handleCommonEvent(uri('committed.xlsm'), committed, {
    markChanged() {}, registerSession(value) { committedSession = value; return { dispose() {} }; },
  });
  await committed.call('init');
  let releaseCommitted;
  state.blockNative = new Promise(resolve => { releaseCommitted = resolve; });
  const committedCancellation = callerCancellation();
  const committedResult = committedSession.save(committedCancellation.token);
  const committedNative = committed.call('saveNative', {
    ...nativePayload, requestId: committed.events.at(-1).payload.requestId,
    nativeLoadGeneration: state.open.nativeLoadGeneration,
  });
  for (let attempt = 0; attempt < 30 && nativeCalls.length < 3; attempt += 1) await new Promise(resolve => setImmediate(resolve));
  assert.equal(nativeCalls.length, 3);
  committedCancellation.cancel();
  assert.equal(nativeCalls[2][3].isCancellationRequested, true);
  releaseCommitted();
  await committedNative;
  await committedResult;
  assert.ok(committed.events.some(event => event.event === 'saveDone'), 'a native transaction completed after dispatch reports its actual success');
  assert.equal(committedCancellation.callbacks.size, 0, 'completed caller subscription is released');
  state.blockNative = undefined;
  await committed.call('dispose');
  console.log('Webview host boundaries passed: trusted lifecycle, closed panel, source-bound native save, native concurrency and distinct Save As destinations (native bridge simulated).');
} finally {
  delete globalThis.__webviewBoundary;
}
