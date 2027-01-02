import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { mkdtemp, rm } from 'node:fs/promises';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import { chromium } from 'playwright-core';

// Reuse an existing VS Code/Electron executable in an isolated profile. This
// optional real-DOM regression does not install software or use user profiles.
const executable = process.env.EXCEL_VBA_SECURITY_BROWSER_EXECUTABLE;
assert.ok(executable, 'Set EXCEL_VBA_SECURITY_BROWSER_EXECUTABLE to an existing VS Code executable');
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const directory = await mkdtemp(join(tmpdir(), 'ui-browser-security-'));
const listener = createServer();
await new Promise(resolve => listener.listen(0, '127.0.0.1', resolve));
const port = listener.address().port;
await new Promise(resolve => listener.close(resolve));
const env = { ...process.env };
delete env.ELECTRON_RUN_AS_NODE;
let browser;
let child;
try {
  const result = await build({
    stdin: {
      contents: [
        "import './src/react/util/vscode.ts';",
        "export { default as Editor } from './src/react/view/excel/x-spreadsheet/component/editor.js';",
        "export * from './src/react/view/excel/x-spreadsheet/core/clipboard_html.js';",
        "export { default as DataProxy } from './src/react/view/excel/x-spreadsheet/core/data_proxy.js';",
        "export { default as FormulaCell } from './src/react/view/excel/x-spreadsheet/core/cell.js';",
        "export { default as Font } from './src/react/view/excel/x-spreadsheet/component/toolbar/font.js';",
        "export { default as FontSize } from './src/react/view/excel/x-spreadsheet/component/toolbar/font_size.js';",
        "export { excelJsCellToStyle } from './src/react/view/excel/excel_styles.ts';",
      ].join('\n'),
      resolveDir: root, loader: 'js',
    },
    bundle: true, write: false, platform: 'browser', format: 'iife',
    globalName: 'UiSecurity', logLevel: 'silent',
  });
  child = spawn(executable, [
    '--no-sandbox', '--disable-gpu', `--remote-debugging-port=${port}`,
    `--user-data-dir=${join(directory, 'profile')}`,
    `--extensions-dir=${join(directory, 'extensions')}`,
    '--skip-welcome', '--skip-release-notes', '--new-window', '--disable-extensions', '--headless=new',
  ], { env, stdio: ['ignore', 'ignore', 'pipe'] });
  let launchError;
  let diagnostics = '';
  child.on('error', error => { launchError = error; });
  child.stderr.on('data', data => { diagnostics = `${diagnostics}${data}`.slice(-3000); });
  for (let attempt = 0; attempt < 30 && !browser; attempt += 1) {
    if (launchError) throw launchError;
    try {
      browser = await chromium.connectOverCDP(`http://127.0.0.1:${port}`, { timeout: 500 });
    } catch {
      await new Promise(resolve => setTimeout(resolve, 500));
    }
  }
  assert.ok(browser, `Isolated browser did not start: ${diagnostics}`);
  let page;
  for (let attempt = 0; attempt < 30 && !page; attempt += 1) {
    page = browser.contexts()[0]?.pages()[0];
    if (!page) await new Promise(resolve => setTimeout(resolve, 200));
  }
  assert.ok(page, 'Isolated browser did not create a page');
  await page.goto('about:blank');
  await page.route('**/*', route => route.abort());
  await page.addScriptTag({ content: result.outputFiles[0].text });
  await page.evaluate(() => {
    const field = document.createElement('textarea');
    document.body.appendChild(field);
    for (const modifier of [{ ctrlKey: true }, { metaKey: true }]) {
      const event = new KeyboardEvent('keydown', {
        bubbles: true, cancelable: true, code: 'KeyV', key: 'v', ...modifier,
      });
      if (!field.dispatchEvent(event)) throw new Error('The webview canceled native text paste');
    }
    field.remove();
  });
  const checks = await page.evaluate(() => {
    const checks = [];
    const editor = new UiSecurity.Editor([], () => ({ width: 500, height: 500 }), 25);
    document.body.appendChild(editor.el.el);
    for (const text of ['first\nsecond', '<style>body{--security-probe:injected}</style>literal', '<img onerror="alert(1)">']) {
      editor.setText(text);
      checks.push(editor.textlineEl.el.textContent === text,
        editor.textlineEl.el.children.length === 0,
        getComputedStyle(editor.textlineEl.el).whiteSpace === 'pre-wrap');
      editor.textEl.el.value = text;
      editor.textEl.el.dispatchEvent(new Event('input'));
      checks.push(editor.textlineEl.el.textContent === text, editor.textlineEl.el.children.length === 0);
    }
    editor.cancel();
    document.body.replaceChildren();
    const clipboard = new DataTransfer();
    clipboard.setData('text/plain', 'A\t"two\nlines"\t\r\n');
    const sheet = new UiSecurity.DataProxy('Clipboard');
    checks.push(sheet.pasteFromText(clipboard.getData('text/plain')) === 'pasted',
      sheet.rows.getCell(0, 1).text === 'two\nlines', sheet.rows.getCell(0, 2).text === '');
    clipboard.setData('text/plain', '\t'.repeat(16_384));
    checks.push(sheet.pasteFromText(clipboard.getData('text/plain')) === 'rejected',
      sheet.rows.getCell(0, 0).text === 'A');
    const literal = { text: '=1+2', sourceScalar: { kind: 'string', text: '=1+2', value: '=1+2' } };
    sheet.rows.setCell(0, 0, literal);
    sheet.copyToSystemClipboard({ clipboardData: clipboard, preventDefault() {} });
    const rich = new DOMParser().parseFromString(clipboard.getData('text/html'), 'text/html');
    checks.push(clipboard.getData('text/plain') === "'=1+2", rich.querySelector('td')?.textContent === "'=1+2");
    const preview = cell => UiSecurity.FormulaCell.render(cell, {}, () => '1');
    checks.push(preview(literal) === '=1+2', preview('=1+2') === 3,
      preview({ text: '=A1', formulaResult: 0 }) === 0, preview('="incomplete') === '="incomplete');
    const fontItem = new UiSecurity.Font();
    const fontSizeItem = new UiSecurity.FontSize();
    document.body.append(fontItem.el.el, fontSizeItem.el.el);
    for (const font of ['Times New Roman', 'A & <B> "quoted"', '<style>body{--toolbar-security-probe:injected}</style>Arial', '<b data-security-probe>Arial</b>']) {
      // Use the same imported style and toolbar state path as workbook selection.
      const style = UiSecurity.excelJsCellToStyle({ font: { name: font, size: 12 } });
      fontItem.setState(style.font.name);
      fontSizeItem.setState(style.font.size);
      checks.push(fontItem.dd.title.el.textContent === font,
        fontItem.dd.title.el.children.length === 0,
        fontSizeItem.dd.title.el.textContent === '12',
        getComputedStyle(document.body).getPropertyValue('--toolbar-security-probe') === '');
    }
    let selectedFont;
    fontItem.change = (tag, value) => { selectedFont = { tag, value }; };
    fontItem.dd.contentEl.el.querySelector('.x-spreadsheet-item:not(.divider)').click();
    checks.push(selectedFont?.tag === 'font-name', typeof selectedFont?.value === 'string',
      fontItem.dd.title.el.children.length === 0, fontItem.dd.title.el.textContent.length > 0);
    document.body.replaceChildren();
    for (const font of ['Times New Roman', 'A"B', 'A\\B', 'Family, Name', 'Arial"></td><td>INJECTED', 'A;position:fixed', 'A\nB']) {
      const html = UiSecurity.formatHtmlClipboard({
        defaultStyle: () => ({ font: { name: 'Arial' } }),
        merges: { getFirstIncludes: () => null },
        getCellStyleOrDefault: () => ({ font: { name: font }, textwrap: true }),
        getCellTextOrDefault: () => 'first\nsecond',
      }, { sri: 0, sci: 0, eri: 0, eci: 0 });
      const template = document.createElement('template');
      template.innerHTML = html;
      const td = template.content.querySelector('td');
      checks.push(template.content.querySelectorAll('td').length === 1,
        td.style.position === '', td.textContent === 'first\nsecond', td.style.fontFamily.length > 0);
      const pasted = UiSecurity.parseHtmlClipboard(html);
      checks.push(pasted.rows[0][0].style.font.name === font);
    }
    const originalAppend = document.body.appendChild;
    document.body.appendChild = function (node) {
      checks.push(node.querySelectorAll('style,script,img,iframe,object,svg,math,a,[href],[onerror],[onclick],[src]').length === 0,
        node.querySelectorAll('[style*="position"],[style*="background-image"]').length === 0);
      return originalAppend.call(this, node);
    };
    try {
      const parsed = UiSecurity.parseHtmlClipboard('<style>body{--security-probe:injected}</style><table><tr><td style="font-family:Times New Roman;font-size:12pt;color:rgb(1,2,3);font-weight:bold;position:fixed;background-image:url(https://invalid.test/)"><style>body{--security-probe:injected}</style><img src="https://invalid.test/" onerror="globalThis.injected=true"><svg onload="globalThis.injected=true"></svg>literal<br>second</td><td>right</td></tr></table>');
      checks.push(parsed.rows[0][0].text === 'literal\nsecond', parsed.width === 2,
        parsed.rows[0][0].style.font.name === 'Times New Roman',
        parsed.rows[0][0].style.font.size === 12, parsed.rows[0][0].style.font.bold === true,
        parsed.rows[0][0].style.color === '#010203');
      const merged = UiSecurity.parseHtmlClipboard('<table><tr><td rowspan="2" colspan="2">merged</td><td>right</td></tr><tr><td>below</td></tr></table>');
      checks.push(merged.height === 2, merged.width === 3, merged.merges.length === 1,
        merged.rows[1][2].text === 'below');
      const labels = UiSecurity.parseHtmlClipboard(
        '<table><tr><td><a href="https://invalid.test/" onclick="globalThis.injected=true" style="color:red">'
        + '<strong>Quarterly &amp; annual</strong><br>report<style>ignored</style></a></td>'
        + '<td><code>H<sub>2</sub>O</code> (m<sup>2</sup>)</td></tr></table>',
      );
      checks.push(labels.rows[0][0].text === 'Quarterly & annual\nreport',
        labels.rows[0][1].text === 'H2O (m2)', labels.width === 2);
    } finally {
      document.body.appendChild = originalAppend;
    }
    checks.push(!globalThis.injected, getComputedStyle(document.body).getPropertyValue('--security-probe') === '');
    return checks;
  });
  assert.ok(checks.every(Boolean), `Real DOM security regression failed: ${JSON.stringify(checks)}`);
  console.log(`Browser UI security passed (${checks.length} checks): literal cell editing and toolbar fonts, encoded clipboard fonts, safe rich paste and preserved formatting/merges.`);
} finally {
  await browser?.close();
  child?.kill('SIGTERM');
  if (child && child.exitCode === null) {
    await Promise.race([
      new Promise(resolve => child.once('exit', resolve)),
      new Promise(resolve => setTimeout(resolve, 2000)),
    ]);
  }
  // Chromium helpers may finish flushing the temporary profile after parent exit.
  await rm(directory, { recursive: true, force: true, maxRetries: 5, retryDelay: 150 });
}
