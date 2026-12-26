import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import { basename, join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';
import { build } from 'esbuild';

// Keep the real editor, webview shell, host message handlers and bounded reader.
// Only the VS Code API is supplied by the test.
const root = resolve(import.meta.dirname, '..');
class Uri {
  constructor(fsPath, scheme = 'file') { this.fsPath = fsPath; this.scheme = scheme; }
  static joinPath(uri, ...parts) { return new Uri(join(uri.fsPath, ...parts), uri.scheme); }
  toString() { return pathToFileURL(this.fsPath).href.replace(/^file:/, `${this.scheme}:`); }
}
const context = { extensionUri: new Uri(root), extensionMode: 1 };
const virtualBytes = Buffer.from('name,number\nexample,42');
const vscode = {
  Uri, ExtensionMode: { Development: 2 }, env: { language: 'en' },
  EventEmitter: class { event = () => {}; },
  Disposable: class { constructor(dispose) { this.dispose = dispose; } },
  workspace: {
    getConfiguration: () => ({}),
    getWorkspaceFolder: () => undefined,
    createFileSystemWatcher: () => ({ onDidChange() {}, dispose() {} }),
    onDidChangeTextDocument: () => ({ dispose() {} }),
    fs: {
      stat: async () => ({ size: virtualBytes.length }),
      async readFile(uri) {
        if (uri.scheme === 'memfs') return virtualBytes;
        assert.equal(uri.fsPath, join(root, 'out', 'webview', 'index.html'));
        return readFile(join(root, 'index.html'));
      },
    },
  },
};
const { outputFiles } = await build({
  stdin: {
    resolveDir: root,
    contents: `export { OfficeViewerProvider } from './src/provider/officeViewerProvider';
      export { ReactApp } from './src/common/reactApp';`,
  },
  bundle: true, write: false, platform: 'node', format: 'cjs', external: ['vscode'],
});
const require = createRequire(import.meta.url);
const module = { exports: {} };
new Function('module', 'exports', 'require', outputFiles[0].text)(
  module, module.exports, id => id === 'vscode' ? vscode : require(id),
);
const { OfficeViewerProvider, ReactApp } = module.exports;
ReactApp.init(context);

for (const uri of [
  new Uri(join(root, 'test', 'fixtures', 'Excel-AI-VBA-Studio-Demo-base.xlsx')),
  new Uri(join(root, 'test', 'fixtures', 'NativeEditingSynthetic.xlsm')),
  new Uri('/documents/workbook.csv', 'memfs'),
]) {
  test(`only packaged assets are accessible when opening ${uri.scheme}:${basename(uri.fsPath)}`, { timeout: 5000 }, async () => {
    const provider = new OfficeViewerProvider(context);
    const document = await provider.openCustomDocument(uri, {}, { isCancellationRequested: false });
    const opened = Promise.withResolvers();
    let receive;
    let dispose;
    const webview = {
      cspSource: 'https://webview.invalid',
      asWebviewUri: resource => `https://webview.invalid${pathToFileURL(resource.fsPath).pathname}`,
      onDidReceiveMessage: fn => { receive = fn; },
      postMessage: async message => { if (message.type === 'open') opened.resolve(message.content); },
    };
    await provider.resolveCustomEditor(document, { webview, onDidDispose: fn => { dispose = fn; } });
    try {
      assert.equal(webview.options.enableScripts, true);
      assert.match(webview.html, /<base href="https:\/\/webview\.invalid\/[^"]*out\/webview\/">/);
      receive({ type: 'init' });
      const payload = await opened.promise;
      assert.equal(payload.error, undefined);
      assert.equal(payload.path, uri.toString());
      const expected = uri.scheme === 'file' ? await readFile(uri.fsPath) : virtualBytes;
      assert.equal(payload.bufferBase64, expected.toString('base64'));
      assert.deepEqual(webview.options.localResourceRoots, [
        new Uri(join(root, 'out', 'webview')), new Uri(join(root, 'icons')),
      ], 'the document directory must not be a webview resource root');
    } finally {
      dispose();
      document.dispose();
    }
  });
}
