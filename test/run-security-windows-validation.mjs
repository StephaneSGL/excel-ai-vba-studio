import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { statSync } from 'node:fs';
import { resolve } from 'node:path';

// An opt-in native qualification gate. General Linux validation intentionally
// skips these tests; this command must never turn a skip into a Windows pass.
assert.equal(process.platform, 'win32', 'Native qualification requires Windows');
assert.equal(process.arch, 'x64', 'Bundled native helper requires Windows x64');
assert.ok(process.env.EXCEL_VBA_SYNTHETIC_FIXTURE, 'Generate a synthetic fixture and set EXCEL_VBA_SYNTHETIC_FIXTURE first');
assert.ok(statSync(resolve(process.env.EXCEL_VBA_SYNTHETIC_FIXTURE)).isFile());
const root = resolve(import.meta.dirname, '..');
for (const test of [
  'vba-bootstrap-integration.mjs', 'vba-writeback-regression.mjs',
  'vba-designer-ads-security.mjs', 'vba-designer-integration.mjs', 'vba-userform-inventory.mjs', 'native-xlsm-integration.mjs',
]) {
  const result = spawnSync(process.execPath, [resolve(root, 'test', test)], {
    cwd: root, env: process.env, encoding: 'utf8', shell: false,
    // Let each test own its process deadlines and finally/COM cleanup. Killing
    // this parent earlier than its sequential native operations can leak Excel.
    maxBuffer: 4 * 1024 * 1024,
  });
  process.stdout.write(result.stdout ?? '');
  process.stderr.write(result.stderr ?? '');
  if (result.error) throw result.error;
  assert.equal(result.status, 0, `${test} failed`);
  assert.doesNotMatch(`${result.stdout}\n${result.stderr}`, /\bskip(?:ped)?\b|Office policy blocked insertion/i,
    `${test} is blocked/incomplete, not qualified; inspect Excel/ActiveX policy without changing it automatically`);
}
console.log('Native Windows/Excel security qualification passed; manual UI and signing checks remain separate.');
