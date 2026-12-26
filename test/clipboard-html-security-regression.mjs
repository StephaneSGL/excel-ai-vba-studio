import assert from 'node:assert/strict';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { build } from 'esbuild';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const buildDirectory = await mkdtemp(join(tmpdir(), 'clipboard-html-security-'));
const outputPath = join(buildDirectory, 'clipboard-html.mjs');

function textNode(value) {
  return {
    nodeType: 3,
    nodeValue: value,
    childNodes: [],
  };
}

function element(tagName, children = []) {
  return {
    nodeType: 1,
    tagName,
    childNodes: children,
  };
}

function cell(value, attributes = {}, children = undefined) {
  return {
    ...element('TD', children ?? [textNode(value)]),
    getAttribute(name) {
      return Object.hasOwn(attributes, name) ? String(attributes[name]) : null;
    },
  };
}

function table(rowCells) {
  const result = element('TABLE');
  result.rows = rowCells.map((cells) => {
    const row = element('TR', cells);
    row.cells = cells;
    row.closest = selector => (selector === 'table' ? result : null);
    return row;
  });
  result.childNodes = result.rows;
  return result;
}

const computedStyle = Object.freeze({
  fontFamily: 'Arial',
  fontSize: '11pt',
  fontWeight: '400',
  fontStyle: 'normal',
  color: 'rgb(0, 0, 0)',
  backgroundColor: 'rgba(0, 0, 0, 0)',
  textDecorationLine: 'none',
  textAlign: 'left',
  verticalAlign: 'middle',
  whiteSpace: 'normal',
  borderTop: 'none',
  borderRight: 'none',
  borderBottom: 'none',
  borderLeft: 'none',
});

const previousWindow = globalThis.window;
try {
  await build({
    stdin: {
      resolveDir: join(root, 'src/react/view/excel/x-spreadsheet/core'),
      contents: `export * from './clipboard_html';
        export * from './clipboard_text';
        export { default as DataProxy } from './data_proxy';`,
    },
    outfile: outputPath,
    bundle: true,
    format: 'esm',
    platform: 'browser',
    logLevel: 'silent',
  });
  globalThis.window = { getComputedStyle: () => computedStyle };
  const {
    HtmlClipboardLimitError,
    formatHtmlClipboard,
    isHtmlClipboardDestinationInBounds,
    parseHtmlClipboardTable,
    parseTsvRows,
    formatTsvRows,
    DataProxy,
  } = await import(`${pathToFileURL(outputPath).href}?cache=${Date.now()}`);

  const range = { sri: 0, sci: 0, eri: 0, eci: 0 };
  const formatSingleCell = (style, text = 'ordinary\nsecond line & <value>') => formatHtmlClipboard({
    defaultStyle: () => ({ font: { name: 'Arial', size: 11 } }),
    merges: { getFirstIncludes: () => null },
    getCellStyleOrDefault: () => style,
    getCellTextOrDefault: () => text,
  }, range);
  const ordinaryHtml = formatSingleCell({ font: { name: 'Times New Roman', size: 12 }, textwrap: true });
  assert.match(ordinaryHtml, /font-size:12pt/);
  assert.match(ordinaryHtml, /white-space:pre-wrap/);
  assert.match(ordinaryHtml, /ordinary\nsecond line &amp; &lt;value&gt;/);
  for (const fontName of [
    'Arial"></td><td>INJECTED',
    "Arial';position:fixed;inset:0;/*",
    'A\\\";background-image:url(https://invalid.test/);/*',
    'A\nB\rC\fD',
  ]) {
    const html = formatSingleCell({ font: { name: fontName } });
    assert.equal((html.match(/<td(?:\s|>)/g) || []).length, 1, 'a font name cannot add clipboard cells');
    assert.equal((html.match(/<\/td>/g) || []).length, 1);
    assert.doesNotMatch(html, /style="[^\"]*"[\s\S]*<td/);
    assert.match(html, /font-family:&quot;/, 'font names must be CSS strings in an encoded HTML attribute');
  }

  const limits = {
    maxRows: 10,
    maxColumns: 10,
    maxCells: 12,
    maxDomNodes: 100,
  };

  const rectangular = parseHtmlClipboardTable(table([
    [cell('A'), cell('B')],
    [cell('C'), cell('D')],
  ]), limits);
  assert.deepEqual(rectangular.rows.map(row => row.map(item => item.text)), [
    ['A', 'B'],
    ['C', 'D'],
  ]);
  assert.equal(rectangular.height, 2);
  assert.equal(rectangular.width, 2);
  assert.deepEqual(rectangular.merges, []);

  for (const [fontFamily, expected] of [
    ['"Family, Name", sans-serif', 'Family, Name'],
    ['"A\\\"B"', 'A"B'],
    ['"A\\\\B"', 'A\\B'],
    ['"A\\a B"', 'A\nB'],
    ['Times New Roman, serif', 'Times New Roman'],
  ]) {
    globalThis.window = { getComputedStyle: () => ({ ...computedStyle, fontFamily }) };
    const parsed = parseHtmlClipboardTable(table([[cell('font')]]), limits);
    assert.equal(parsed.rows[0][0].style.font.name, expected);
  }
  globalThis.window = { getComputedStyle: () => computedStyle };

  const merged = parseHtmlClipboardTable(table([
    [cell('merged', { rowspan: 2, colspan: 3 }), cell('right')],
    [cell('below-right')],
  ]), { ...limits, maxCells: 8 });
  assert.deepEqual(merged.rows[0][0].merge, [1, 2]);
  assert.deepEqual(merged.merges, [{ sri: 0, sci: 0, eri: 1, eci: 2 }]);
  assert.equal(merged.rows[0][3].text, 'right');
  assert.equal(merged.rows[1][3].text, 'below-right');
  assert.equal(merged.height, 2);
  assert.equal(merged.width, 4);

  const exactBoundary = parseHtmlClipboardTable(table([
    [cell('exact', { rowspan: 2, colspan: 3 })],
  ]), { ...limits, maxCells: 6 });
  assert.equal(exactBoundary.height * exactBoundary.width, 6);

  let styleReads = 0;
  globalThis.window = {
    getComputedStyle: () => {
      styleReads += 1;
      return computedStyle;
    },
  };
  assert.throws(
    () => parseHtmlClipboardTable(table([
      [cell('blocked', { rowspan: 3, colspan: 3 })],
    ]), { ...limits, maxCells: 8 }),
    HtmlClipboardLimitError,
  );
  assert.equal(styleReads, 0, 'span overflow must be rejected before style work');

  assert.throws(
    () => parseHtmlClipboardTable(table([
      [cell('one', { rowspan: 2, colspan: 2 }), cell('two', { rowspan: 2, colspan: 2 })],
    ]), { ...limits, maxCells: 7 }),
    /expanded-cell budget/,
  );

  assert.throws(
    () => parseHtmlClipboardTable(table([
      [cell('wide', { colspan: 4 })],
      [cell('narrow')],
      [cell('narrow')],
    ]), { ...limits, maxCells: 8 }),
    /bounding-cell budget/,
  );

  for (const unsafe of ['999999999999999999999999', '11']) {
    assert.throws(
      () => parseHtmlClipboardTable(table([[cell('unsafe', { colspan: unsafe })]]), limits),
      HtmlClipboardLimitError,
    );
  }
  const normalizedInvalid = parseHtmlClipboardTable(table([[
    cell('invalid defaults to one', { colspan: '-4', rowspan: 'garbage' }),
  ]]), limits);
  assert.equal(normalizedInvalid.width, 1);
  assert.equal(normalizedInvalid.height, 1);

  const nestedCell = cell('outer', {}, [
    textNode('outer '),
    table([[cell('nested')]]),
  ]);
  const nested = parseHtmlClipboardTable(table([[nestedCell]]), limits);
  assert.equal(nested.rows.length, 1);
  assert.equal(nested.width, 1);
  assert.equal(nested.rows[0][0].text, 'outer nested');

  let deep = textNode('leaf');
  for (let index = 0; index < 20; index += 1) deep = element('SPAN', [deep]);
  assert.throws(
    () => parseHtmlClipboardTable(table([[cell('', {}, [deep])]]), {
      ...limits,
      maxDomNodes: 10,
    }),
    /DOM traversal budget/,
  );

  assert.equal(
    isHtmlClipboardDestinationInBounds(1_048_575, 16_383, 1, 1),
    true,
  );
  assert.equal(
    isHtmlClipboardDestinationInBounds(1_048_575, 16_383, 2, 1),
    false,
  );
  assert.equal(
    isHtmlClipboardDestinationInBounds(1_048_575, 16_383, 1, 2),
    false,
  );

  const quoted = [['a\tb', 'line one\r\nline two', 'a"b'], ['c', '', '']];
  assert.deepEqual(parseTsvRows(formatTsvRows(quoted)), quoted);
  const grid = new DataProxy('Clipboard');
  grid.pasteFromText('a\tb\r\nc\td\n');
  assert.equal(grid.rows.getCell(1, 1).text, 'd');
  const before = structuredClone(grid.getData());
  const undoCount = grid.history.undoItems.length;
  for (const source of [
    '\t'.repeat(16_384),
    'a\n'.repeat(100_001),
    ('\t'.repeat(499) + '\n').repeat(501),
    'a'.repeat(4 * 1024 * 1024 + 1),
  ]) {
    assert.equal(grid.pasteFromText(source), 'rejected');
  }
  grid.selector.range.sri = 99_999;
  grid.selector.range.sci = 16_383;
  assert.equal(grid.pasteFromText('one\ntwo'), 'rejected');
  assert.equal(grid.pasteFromText('one\ttwo'), 'rejected');
  assert.deepEqual(grid.getData(), before, 'a rejected paste must not change the worksheet');
  assert.equal(grid.history.undoItems.length, undoCount);
  grid.pasteFromText('"one\ttwo\nthree"\r\n');
  assert.equal(grid.rows.getCell(99_999, 16_383).text, 'one\ttwo\nthree');

  const previousNavigator = Object.getOwnPropertyDescriptor(globalThis, 'navigator');
  try {
    let input = 'one\ttwo';
    Object.defineProperty(globalThis, 'navigator', {
      configurable: true, value: { clipboard: { readText: async () => input } },
    });
    const system = new DataProxy('System');
    let resets = 0;
    let events = 0;
    let changes = 0;
    let rejections = 0;
    system.change = () => { changes++; };
    const paste = () => system.pasteFromSystemClipboard(() => { resets++; }, () => { events++; }, () => { rejections++; });
    system.selector.setIndexes(0, 16_383);
    await paste();
    assert.deepEqual([resets, events, changes], [0, 0, 0]);
    assert.equal(system.rows.getCell(0, 16_383), null);
    system.selector.setIndexes(0, 0);
    input = '\t'.repeat(16_384);
    await paste();
    assert.deepEqual([resets, events, changes], [0, 0, 0]);
    system.rows.setCell(0, 1, { text: 'locked', editable: false });
    input = 'one\ttwo\r\nthree\tfour';
    await paste();
    assert.equal(system.rows.getCell(0, 1).text, 'locked');
    assert.equal(system.rows.getCell(1, 1).text, 'four');
    assert.deepEqual([resets, events, changes], [1, 1, 1], 'one update per accepted paste');
    assert.equal(rejections, 2, 'both blocked pastes notify the caller');
  } finally {
    if (previousNavigator) Object.defineProperty(globalThis, 'navigator', previousNavigator);
    else delete globalThis.navigator;
  }
  console.log('HTML and plain-text clipboard security regression passed.');
} finally {
  if (previousWindow === undefined) delete globalThis.window;
  else globalThis.window = previousWindow;
  await rm(buildDirectory, { recursive: true, force: true });
}
