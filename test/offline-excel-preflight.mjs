import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import JSZip from 'jszip';

// Real package parser on synthetic metadata. No Excel instance or network access.
export async function verifyOfflinePreflight(root, powershell) {
  const temp = await mkdtemp(join(tmpdir(), 'excel-offline-policy-'));
  try {
    const source = await readFile(join(root, 'test/fixtures/Excel-AI-VBA-Studio-Demo-base.xlsx'));
    const rels = 'xl/_rels/workbook.xml.rels';
    for (const [label, part, change] of [
      ['connections', 'xl/connections.xml', '<connections/>'],
      ['query', 'xl/queryTables/queryTable1.xml', '<queryTable/>'],
      ['cache', 'xl/pivotCache/pivotCacheDefinition1.xml', '<pivotCacheDefinition/>'],
      ['external', 'xl/externalLinks/externalLink1.xml', '<externalLink/>'],
      ['refresh', 'xl/worksheets/sheet1.xml', s => s.replace(/<\/(?:x:)?worksheet>/, '<metadata refreshOnLoad="true"/>$&')],
      ['mashup', 'xl/other.xml', '<DataMashup/>'],
      ['model', 'xl/model/item.data', 'model'],
      ['malformed', 'xl/other.xml', '<truncated>'],
      ['contentType', '[Content_Types].xml', s => s.replace('spreadsheetml.worksheet+xml', 'spreadsheetml.queryTable+xml')],
      ['relation', rels, s => s.replace('relationships/worksheet"', 'relationships/connections"')],
      ['externalRelation', rels, s => s.replace('<Relationship ', '<Relationship TargetMode="External" ')],
    ]) {
      const zip = await JSZip.loadAsync(source);
      const old = await zip.file(part)?.async('string');
      const value = typeof change === 'string' ? change : change(old);
      assert.notEqual(old, value, label);
      zip.file(part, value);
      await writeFile(join(temp, label + '.xlsx'), await zip.generateAsync({ type: 'nodebuffer' }));
    }
    await writeFile(join(temp, 'opaque.xlsb'), source);
    const script = [
      "$ErrorActionPreference = 'Stop'",
      'Add-Type -AssemblyName System.IO.Compression.FileSystem',
      ". (Join-Path $env:PREFLIGHT_ROOT 'scripts/ooxml-package-signature.ps1')",
      "Assert-OoxmlOfflineAutomation (Join-Path $env:PREFLIGHT_ROOT 'test/fixtures/Excel-AI-VBA-Studio-Demo-base.xlsx')",
      "Assert-OoxmlOfflineAutomation (Join-Path $env:PREFLIGHT_ROOT 'test/fixtures/DemoExcelUserForm.xlsm')",
      'foreach ($file in Get-ChildItem -LiteralPath $env:PREFLIGHT_TEMP) {',
      '  try { Assert-OoxmlOfflineAutomation $file.FullName } catch { continue }',
      '  throw ("Unexpected acceptance of " + $file.Name)',
      '}',
      "Write-Output 'Offline preflight passed'",
    ].join('\n');
    const result = spawnSync(powershell, ['-NoLogo', '-NoProfile', '-NonInteractive', '-Command', script], {
      env: { ...process.env, PREFLIGHT_ROOT: root, PREFLIGHT_TEMP: temp },
      encoding: 'utf8', timeout: 60000, windowsHide: true,
    });
    assert.equal(result.status, 0, result.stderr);
    assert.match(result.stdout, /Offline preflight passed/);
    console.log('Offline Excel preflight passed on 2 ordinary workbooks and 12 protected cases.');
  } finally { await rm(temp, { recursive: true, force: true }); }
}
