import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';
import { build } from 'esbuild';
import * as XLSX from 'xlsx';

const root = fileURLToPath(new URL('..', import.meta.url));
const bundled = await build({ entryPoints: [`${root}/src/react/view/excel/cfb_limits.ts`],
  bundle: true, platform: 'node', format: 'cjs', write: false, logLevel: 'silent' });
const module = { exports: {} };
new Function('module', 'exports', 'require', bundled.outputFiles[0].text)(module, module.exports, createRequire(import.meta.url));
const { assertCfbBounds } = module.exports;
let checks = 0;

function fragmentedContainer(descending, dataLast = 733) {
  const sectorSize = 512, sectors = dataLast + 7;
  const bytes = new Uint8Array((sectors + 1) * sectorSize), v = new DataView(bytes.buffer);
  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
  v.setUint16(26, 3, true); v.setUint16(28, 0xfffe, true);
  v.setUint16(30, 9, true); v.setUint16(32, 6, true);
  v.setUint32(44, 6, true); v.setInt32(48, 0, true); v.setUint32(56, 4096, true);
  v.setInt32(60, -2, true); v.setInt32(68, -2, true);
  for (let i = 0; i < 109; i++) v.setInt32(76 + i * 4, i < 6 ? dataLast + 1 + i : -1, true);
  const fatOffset = (dataLast + 2) * sectorSize;
  for (let i = 0; i < 6 * 128; i++) v.setInt32(fatOffset + i * 4, -1, true);
  v.setInt32(fatOffset, -2, true);
  for (let i = 1; i <= dataLast; i++) v.setInt32(fatOffset + i * 4,
    descending ? (i === 1 ? -2 : i - 1) : (i === dataLast ? -2 : i + 1), true);
  for (let i = dataLast + 1; i < sectors; i++) v.setInt32(fatOffset + i * 4, -3, true);
  const entry = (index, name, type, head, size, child = -1) => {
    const p = sectorSize + index * 128;
    for (let i = 0; i < name.length; i++) v.setUint16(p + i * 2, name.charCodeAt(i), true);
    v.setUint16(p + 64, (name.length + 1) * 2, true); v.setUint8(p + 66, type);
    for (const field of [68, 72]) v.setInt32(p + field, -1, true);
    v.setInt32(p + 76, child, true); v.setInt32(p + 116, head, true); v.setUint32(p + 120, size, true);
  };
  entry(0, 'Root Entry', 5, -2, 0, 1);
  entry(1, 'Workbook', 2, descending ? dataLast : 1, dataLast * sectorSize);
  return bytes.buffer;
}
// Only 371 KiB of inert synthetic container data. The descending allocation
// would ask the dependency to concatenate >128 MiB; NEVER execute that parser.
assertCfbBounds(fragmentedContainer(false));
assertCfbBounds(fragmentedContainer(true, 98));
assert.throws(() => assertCfbBounds(fragmentedContainer(true)), /sector concatenation work/);
checks += 3;

for (const rowCount of [1, 500]) {
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(Array.from({ length: rowCount }, (_, i) => ['synthetic', i])), 'Control');
  const bytes = new Uint8Array(XLSX.write(workbook, { type: 'array', bookType: 'biff8' }));
  assertCfbBounds(bytes.buffer);
  assert.equal(XLSX.read(bytes, { type: 'array' }).Sheets.Control.A1.v, 'synthetic');
  checks++;
  const view = new DataView(bytes.buffer), sectorSize = 2 ** view.getUint16(30, true);
  const sectorOffset = id => (id + 1) * sectorSize;
  const directoryOffset = sectorOffset(view.getInt32(48, true));
  const fatOffset = sectorOffset(view.getInt32(76, true));
  const rejectMutation = mutate => {
    const copy = bytes.slice(), modified = new DataView(copy.buffer);
    mutate(modified);
    // Malformed allocation graphs are NEVER passed to SheetJS. This is a
    // bounded synthetic preflight check, not a hang/OOM proof by execution.
    assert.throws(() => assertCfbBounds(copy.buffer), /legacy XLS container/);
    checks++;
  };
  rejectMutation(v => v.setInt32(fatOffset + view.getInt32(48, true) * 4, view.getInt32(48, true), true));
  rejectMutation(v => v.setInt32(directoryOffset + 76, 0, true));
  rejectMutation(v => v.setUint32(directoryOffset + 124, 1, true));
  rejectMutation(v => v.setUint32(72, bytes.length, true));
  rejectMutation(v => v.setInt32(76, bytes.length, true));
  const mini = view.getInt32(60, true);
  if (mini >= 0) rejectMutation(v => v.setInt32(sectorOffset(mini), 0, true));
  assert.throws(() => assertCfbBounds(bytes.slice(0, -1).buffer), /partial sector/);
  checks++;
}
console.log(`Legacy XLS container bounds passed (${checks} checks): ordinary short/long streams, cyclic FAT/miniFAT/directory, invalid sizes/pointers, and truncation.`);
