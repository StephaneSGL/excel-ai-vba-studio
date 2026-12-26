import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { build } from 'esbuild';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const editorPath = join(root, 'src/react/view/excel/x-spreadsheet/component/editor.js');
const directory = await mkdtemp(join(tmpdir(), 'editor-text-security-'));
const previousWindow = globalThis.window;

function harness(cell = null) {
  const measurement = { textContent: '' };
  Object.defineProperty(measurement, 'innerHTML', {
    set() { assert.fail('Cell text must never enter an HTML parser'); },
  });
  const textarea = {
    value: '', selectionStart: 0, selectionEnd: 0,
    focus() {}, blur() {},
    setSelectionRange(start, end) {
      this.selectionStart = start;
      this.selectionEnd = end;
    },
  };
  return {
    cell, areaOffset: null, referenceRange: null, inputText: '',
    textlineEl: {
      el: measurement,
      html(value) { measurement.innerHTML = value; },
    },
    textEl: { el: textarea, val(value) { textarea.value = value; } },
    suggest: { hide() {}, search() {} },
    change() {},
  };
}

try {
  await build({
    stdin: {
      contents: `${await readFile(editorPath, 'utf8')}\nexport { Editor, insertText, inputEventHandler, setText, updateEditorText };`,
      resolveDir: dirname(editorPath), sourcefile: editorPath, loader: 'js',
    },
    outfile: join(directory, 'editor.cjs'), bundle: true, platform: 'node',
    format: 'cjs', logLevel: 'silent',
  });
  globalThis.window = { devicePixelRatio: 1 };
  const { insertText, inputEventHandler, setText, updateEditorText, Editor } =
    await import(pathToFileURL(join(directory, 'editor.cjs')).href);
  const texts = [
    '  ordinary text & <comparison>\nsecond line\tend  ',
    '<style>body{visibility:hidden}</style>visible',
    '<img src="missing" onerror="alert(1)">',
    '&lt;b&gt;literal entity&lt;/b&gt;',
  ];
  for (const text of texts) {
    const editor = harness();
    setText.call(editor, text, text.length);
    assert.equal(editor.textlineEl.el.textContent, text);
    assert.equal(editor.textEl.el.value, text);
    updateEditorText(editor, text, text.length);
    assert.equal(editor.textlineEl.el.textContent, text);
    assert.equal(editor.inputText, text);
    for (const cell of [null, { text: '', editable: true }, { text: '' }]) {
      const input = harness(cell);
      inputEventHandler.call(input, { target: { value: text } });
      assert.equal(input.textlineEl.el.textContent, text);
      assert.equal(input.inputText, text);
    }
    const newline = harness();
    newline.textEl.el.value = text;
    newline.textEl.el.selectionEnd = text.length;
    insertText.call(newline, { target: newline.textEl.el }, '\n');
    assert.equal(newline.textlineEl.el.textContent, `${text}\n`);
    assert.equal(newline.textEl.el.value, `${text}\n`);
    const reference = harness();
    reference.textEl.el.value = '=';
    reference.textEl.el.selectionStart = 1;
    reference.textEl.el.selectionEnd = 1;
    Editor.prototype.setFormulaReference.call(reference, text);
    assert.equal(reference.textlineEl.el.textContent, `=${text}`);
  }
  const locked = harness({ text: 'original', editable: false });
  const target = { value: texts[1] };
  inputEventHandler.call(locked, { target });
  assert.equal(target.value, 'original');
  assert.equal(locked.textlineEl.el.textContent, '');
  console.log('Editor text security passed: edit, typing, newline and formula-reference paths preserve literal text without HTML parsing.');
} finally {
  if (previousWindow === undefined) delete globalThis.window;
  else globalThis.window = previousWindow;
  await rm(directory, { recursive: true, force: true });
}
