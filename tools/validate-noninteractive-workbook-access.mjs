import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

const root = resolve(import.meta.dirname, '..');
const security = readFileSync(
  resolve(root, 'src/excelAiVbaStudio/security.ts'),
  'utf8',
);
const workbookService = readFileSync(
  resolve(root, 'src/excelAiVbaStudio/workbookService.ts'),
  'utf8',
);
const manifest = JSON.parse(readFileSync(resolve(root, 'package.json'), 'utf8'));

assert.match(security, /export async function canonicalizeWorkbookUri/);
assert.match(security, /await assertLocalDrive\(uri\.fsPath\)/);
assert.match(security, /await fs\.promises\.realpath\(uri\.fsPath\)/);
assert.match(security, /await assertLocalDrive\(canonicalPath\)/);
const tools = readFileSync(resolve(root, 'src/excelAiVbaStudio/languageModelTool.ts'), 'utf8');
assert.match(workbookService, /canonicalizeWorkbookUri/);
assert.match(tools, /readConsent\.authorize\(input/);
assert.match(workbookService, /readApproval\?\.assertUnchanged\(\)/);
assert.equal(
  manifest.capabilities?.untrustedWorkspaces?.supported,
  false,
  'native workbook automation must remain disabled in untrusted workspaces',
);

console.log(
  'Workbook access validation passed: AI read approval, canonical local-path and Workspace Trust checks remain.',
);
