import { createHash } from 'crypto';
import { createReadStream, promises as fs } from 'fs';
import * as path from 'path';
import * as vscode from 'vscode';
import { assertOoxmlPackageUnsignedForMutation } from '../common/ooxmlPackageSignature';
import {
	assertNoReparsePointChain, assertNotManagedBackupPath,
	canonicalizeWorkbookUri, pathIsInside
} from './security';
import type { ExcelAiVbaWorkbookService } from './workbookService';

export type ToolMutationKind = 'module' | 'vbaDesign' | 'workbookDesign';
export interface ToolMutationAuthorization {
	readonly workbookUri: vscode.Uri;
	readonly workbookSha256: string;
	readonly targetPath: string;
	assertUnchanged(): Promise<void>;
}

function digest(value: unknown): string {
	return createHash('sha256').update(JSON.stringify(value)).digest('hex');
}

async function hashWorkbook(filePath: string): Promise<string> {
	const hash = createHash('sha256');
	for await (const chunk of createReadStream(filePath)) hash.update(chunk as Buffer);
	return hash.digest('hex');
}

function requireSaved(uri: vscode.Uri): void {
	// Match the service's Windows path-alias handling, including diff/merge tabs.
	const matches = (candidate?: vscode.Uri) => candidate?.scheme === 'file'
		&& !candidate.authority && typeof candidate.fsPath === 'string'
		&& path.resolve(candidate.fsPath).toLocaleLowerCase('en-US') === path.resolve(uri.fsPath).toLocaleLowerCase('en-US');
	const dirty = vscode.workspace.textDocuments.some(document => document.isDirty && matches(document.uri))
		|| vscode.window.tabGroups.all.some(group => group.tabs.some(tab => {
			const input = tab.input as Record<string, vscode.Uri> | undefined;
			return tab.isDirty && ['uri', 'modified', 'original', 'result', 'base', 'input1', 'input2'].some(key => matches(input?.[key]));
		}));
	if (dirty) throw new Error('Enregistrez le classeur ciblé avant de confirmer une modification IA.');
}

/** A preview is not consent. VS Code can auto-approve LM tools, so invoke also
 * requires a per-call modal decision, bound to the exact previewed operation.
 * Never persist consent or infer it from workbook/model text. */
export class ToolMutationConsent {
	private readonly prepared = new Map<string, {
		binding: string; expires: number; message: string;
	}>();

	constructor(private readonly service: ExcelAiVbaWorkbookService, private readonly kind: ToolMutationKind) {}

	private async snapshot(input: { workbookPath?: string }, payload: unknown): Promise<{
		authorization: ToolMutationAuthorization; binding: string; message: string;
	}> {
		if (!vscode.workspace.isTrusted) throw new Error('Un espace de travail approuvé est requis pour modifier un classeur.');
		const resolved = await this.service.resolveToolWorkbookUri(input);
		if (!resolved) throw new Error('Aucun classeur local unique ne peut recevoir la modification.');
		await assertNoReparsePointChain(resolved.fsPath);
		const workbookUri = await canonicalizeWorkbookUri(resolved);
		const sourcePath = workbookUri.fsPath;
		assertNotManagedBackupPath(sourcePath);
		requireSaved(workbookUri);
		const extension = path.extname(sourcePath).toLowerCase();
		const allowed = this.kind === 'module' ? ['.xlsx', '.xlsm', '.xlam']
			: this.kind === 'vbaDesign' ? ['.xlsm'] : ['.xlsx', '.xlsm'];
		if (!allowed.includes(extension)) throw new Error('Ce format ne permet pas cette modification IA.');
		await assertOoxmlPackageUnsignedForMutation(sourcePath);
		const workbookSha256 = await hashWorkbook(sourcePath);
		const targetPath = this.kind === 'module' && extension === '.xlsx'
			? path.join(path.dirname(sourcePath), `${path.basename(sourcePath, path.extname(sourcePath))}.xlsm`)
			: sourcePath;
		const checkTarget = async () => {
			await assertNoReparsePointChain(targetPath);
			assertNotManagedBackupPath(targetPath);
			if (targetPath !== sourcePath) {
				try {
					await fs.lstat(targetPath);
				} catch (error) {
					if ((error as NodeJS.ErrnoException).code === 'ENOENT') return;
					throw error;
				}
				throw new Error('La copie XLSM cible existe déjà. Ciblez explicitement ce fichier pour le modifier.');
			}
		};
		await checkTarget();
		const insideWorkspace = (vscode.workspace.workspaceFolders ?? []).some(folder =>
			folder.uri.scheme === 'file' && !folder.uri.authority && pathIsInside(sourcePath, folder.uri.fsPath));
		const operation = payload as { componentFile?: string; source?: string; operations?: Array<Record<string, unknown> & { kind: string }> };
		const operationLabels = operation.operations?.map(item => {
			const names = ['sheetName', 'name', 'userFormName', 'formName', 'controlName', 'eventName']
				.filter(key => typeof item[key] === 'string')
				.map(key => `${key}=${JSON.stringify(item[key])}`);
			for (const key of ['control', 'table', 'chart']) {
				const object = item[key] as { name?: string } | undefined;
				if (object?.name) names.push(`${key}=${JSON.stringify(object.name)}`);
			}
			return `${item.kind} (${names.join(', ')})`;
		});
		const summary = this.kind === 'module'
			? `Code VBA : ${JSON.stringify(operation.componentFile)} (${operation.source?.length ?? 0} caractères).`
			: `${operationLabels?.length ?? 0} opération(s) :\n${operationLabels?.join('\n')}.`;
		const binding = digest({ kind: this.kind, sourcePath, targetPath, workbookSha256, payload });
		const message = [summary, `Source : ${JSON.stringify(sourcePath)}`, `Destination : ${JSON.stringify(targetPath)}`,
			targetPath !== sourcePath ? 'Création d’une nouvelle copie XLSM ; le fichier XLSX original est conservé.' : 'Modification du classeur avec sauvegarde transactionnelle.',
			insideWorkspace ? 'Cible dans l’espace de travail.' : 'Attention : cible hors de l’espace de travail.',
			'Le code VBA peut s’exécuter plus tard dans Excel. Aucune macro n’est exécutée par cet outil.',
			`Empreinte de la demande : ${binding}`].join('\n\n');
		const authorization: ToolMutationAuthorization = {
			workbookUri, workbookSha256, targetPath,
			async assertUnchanged() {
				if (!vscode.workspace.isTrusted) throw new Error('L’espace de travail n’est plus approuvé.');
				requireSaved(workbookUri);
				await assertNoReparsePointChain(resolved.fsPath);
				const current = await canonicalizeWorkbookUri(resolved);
				if (current.fsPath !== sourcePath || await hashWorkbook(sourcePath) !== workbookSha256) {
					throw new Error('Le classeur a changé depuis la préparation. Relancez la demande pour confirmer son nouvel état.');
				}
				await checkTarget();
			}
		};
		await authorization.assertUnchanged();
		return { authorization, binding, message };
	}

	async prepare(input: { workbookPath?: string }, payload: unknown) {
		const snapshot = await this.snapshot(input, payload);
		const now = Date.now();
		for (const [key, entry] of this.prepared) if (entry.expires < now) this.prepared.delete(key);
		if (this.prepared.size >= 32) this.prepared.delete(this.prepared.keys().next().value!);
		this.prepared.set(digest({ input, payload }), { binding: snapshot.binding, message: snapshot.message, expires: now + 10 * 60_000 });
		return {
			invocationMessage: `Modification IA de ${path.basename(snapshot.authorization.targetPath)}`,
			confirmationMessages: { title: 'Confirmer la modification du classeur', message: snapshot.message }
		};
	}

	async authorize(input: { workbookPath?: string }, payload: unknown, token?: vscode.CancellationToken): Promise<ToolMutationAuthorization> {
		const key = digest({ input, payload });
		const prepared = this.prepared.get(key);
		this.prepared.delete(key); // Single use, including cancellation and failed validation.
		if (token?.isCancellationRequested) throw new vscode.CancellationError();
		if (!prepared || prepared.expires < Date.now()) throw new Error('Préparez à nouveau cette modification avant de la confirmer.');
		const current = await this.snapshot(input, payload);
		if (current.binding !== prepared.binding) throw new Error('La cible ou la demande a changé depuis la préparation. Relancez la demande.');
		if (token?.isCancellationRequested) throw new vscode.CancellationError();
		const choice = await vscode.window.showWarningMessage(
			'Autoriser cette modification IA du classeur ?',
			{ modal: true, detail: prepared.message }, 'Appliquer cette modification'
		);
		if (choice !== 'Appliquer cette modification' || token?.isCancellationRequested) throw new vscode.CancellationError();
		const authorization: ToolMutationAuthorization = {
			...current.authorization,
			async assertUnchanged() {
				if (token?.isCancellationRequested) throw new vscode.CancellationError();
				await current.authorization.assertUnchanged();
				if (token?.isCancellationRequested) throw new vscode.CancellationError();
			}
		};
		await authorization.assertUnchanged();
		return authorization;
	}
}
