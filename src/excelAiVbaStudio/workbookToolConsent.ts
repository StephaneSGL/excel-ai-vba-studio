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
import { BUILTIN_MSFORMS_PROG_IDS, type VbaDesignToolInput } from './types';

type WorkbookToolKind = 'read' | 'module' | 'vbaDesign' | 'workbookDesign';
export interface ToolMutationAuthorization {
	readonly workbookUri: vscode.Uri;
	readonly workbookSha256: string;
	readonly targetPath: string;
	assertUnchanged(): Promise<void>;
}

function digest(value: unknown): string {
	return createHash('sha256').update(JSON.stringify(value)).digest('hex');
}

function describeControlCreation({ operations }: VbaDesignToolInput): string[] {
	const descriptions: string[] = [];
	for (const op of operations) {
		if (op.kind !== 'createUserForm' && op.kind !== 'addUserFormControl' && op.kind !== 'createWorksheetActiveXControl') continue;
		const controls = op.kind === 'createUserForm' ? op.controls ?? [] : [op.control];
		const target = op.kind === 'createWorksheetActiveXControl' ? op.sheetName
			: op.kind === 'createUserForm' ? op.name : op.formName;
		for (const control of controls) {
			if (control.type === 'customActiveX' || control.progId !== undefined || !Object.hasOwn(BUILTIN_MSFORMS_PROG_IDS, control.type)) {
				throw new Error("Les outils IA acceptent uniquement les contrôles MSForms intégrés sans ProgID fourni.");
			}
			const action = op.kind === 'createWorksheetActiveXControl' ? 'OLEObjects.Add' : 'Controls.Add';
			descriptions.push(`${JSON.stringify(target)}.${control.name} - ${control.type} (${BUILTIN_MSFORMS_PROG_IDS[control.type]}) via ${action}`);
		}
	}
	return descriptions.length ? [
		"Excel créera immédiatement ces contrôles ActiveX. Leur code natif peut s'exécuter dès la création.",
		descriptions.join('\n')
	] : [];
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
	if (dirty) throw new Error('Enregistrez le classeur ciblé avant de confirmer la demande IA.');
}

/** A preview is not consent. VS Code can auto-approve LM tools, so invoke also
 * requires a per-call modal decision, bound to the exact previewed operation.
 * Never persist consent or infer it from workbook/model text. */
export class WorkbookToolConsent {
	private readonly prepared = new Map<string, {
		binding: string; expires: number; message: string;
	}>();

	constructor(private readonly service: ExcelAiVbaWorkbookService, private readonly kind: WorkbookToolKind) {}

	private async snapshot(input: { workbookPath?: string }, payload: unknown): Promise<{
		authorization: ToolMutationAuthorization; binding: string; message: string;
	}> {
		if (!vscode.workspace.isTrusted) throw new Error('Un espace de travail approuvé est requis pour accéder au classeur.');
		const resolved = await this.service.resolveToolWorkbookUri(input);
		if (!resolved) throw new Error('Choisissez un classeur local unique.');
		await assertNoReparsePointChain(resolved.fsPath);
		const workbookUri = await canonicalizeWorkbookUri(resolved);
		const sourcePath = workbookUri.fsPath;
		assertNotManagedBackupPath(sourcePath);
		requireSaved(workbookUri);
		const extension = path.extname(sourcePath).toLowerCase();
		const read = this.kind === 'read';
		const allowed = read ? ['.xlsx', '.xlsm', '.xls', '.xlsb'] : this.kind === 'module' ? ['.xlsx', '.xlsm', '.xlam']
			: this.kind === 'vbaDesign' ? ['.xlsm'] : ['.xlsx', '.xlsm'];
		if (!allowed.includes(extension)) throw new Error('Ce format ne permet pas cette demande IA.');
		if (!read) await assertOoxmlPackageUnsignedForMutation(sourcePath);
		const workbookSha256 = await hashWorkbook(sourcePath);
		const targetPath = this.kind === 'module' && extension === '.xlsx'
			? path.join(path.dirname(sourcePath), `${path.basename(sourcePath, path.extname(sourcePath))}.xlsm`)
			: sourcePath;
		const checkTarget = async () => {
			if (targetPath === sourcePath) return;
			await assertNoReparsePointChain(targetPath);
			assertNotManagedBackupPath(targetPath);
			try {
				await fs.lstat(targetPath);
			} catch (error) {
				if ((error as NodeJS.ErrnoException).code === 'ENOENT') return;
				throw error;
			}
			throw new Error('La copie XLSM cible existe déjà. Ciblez explicitement ce fichier pour le modifier.');
		};
		await checkTarget();
		const inWorkspace = () => (vscode.workspace.workspaceFolders ?? []).some(folder =>
			folder.uri.scheme === 'file' && !folder.uri.authority && pathIsInside(sourcePath, folder.uri.fsPath));
		const insideWorkspace = inWorkspace();
		const operation = payload as { includeVba?: boolean; format?: string; componentFile?: string; source?: string; operations?: Array<Record<string, unknown> & { kind: string }> };
		const operationLabels = operation.operations?.map(item => {
			const names = ['sheetName', 'name', 'userFormName', 'formName', 'controlName', 'objectName', 'eventName', 'macroName']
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
		const binding = digest({ kind: this.kind, sourcePath, targetPath, insideWorkspace, workbookSha256, payload });
		const scope = insideWorkspace ? 'Cible dans l’espace de travail.' : 'Attention : cible hors de l’espace de travail.';
		const message = read ? [
			`Classeur : ${JSON.stringify(sourcePath)}`, scope,
			`Valeurs, formules et métadonnées ${operation.includeVba ? 'avec VBA (code et références)' : 'sans VBA'} au format ${operation.format}.`,
			"Le modèle IA qui appelle cet outil recevra ces données. Son fournisseur peut les traiter à distance. Vérifiez le modèle sélectionné dans la conversation."
		].join('\n\n') : [
			...(this.kind === 'vbaDesign' ? describeControlCreation(payload as VbaDesignToolInput) : []),
			summary, `Source : ${JSON.stringify(sourcePath)}`, `Destination : ${JSON.stringify(targetPath)}`,
			targetPath !== sourcePath ? 'Création d’une nouvelle copie XLSM ; le fichier XLSX original est conservé.' : 'Modification du classeur avec sauvegarde transactionnelle.',
			scope,
			'Le code VBA peut s’exécuter plus tard dans Excel. Aucune macro n’est exécutée par cet outil.',
			`Empreinte de la demande : ${binding}`].join('\n\n');
		const authorization: ToolMutationAuthorization = {
			workbookUri, workbookSha256, targetPath,
			async assertUnchanged() {
				if (!vscode.workspace.isTrusted) throw new Error('L’espace de travail n’est plus approuvé.');
				requireSaved(workbookUri);
				await assertNoReparsePointChain(resolved.fsPath);
				const current = await canonicalizeWorkbookUri(resolved);
				if (current.fsPath !== sourcePath || inWorkspace() !== insideWorkspace || await hashWorkbook(sourcePath) !== workbookSha256) {
					throw new Error('Le classeur a changé depuis la préparation. Relancez la demande pour confirmer son nouvel état.');
				}
				await checkTarget();
			}
		};
		return { authorization, binding, message };
	}

	async prepare(input: { workbookPath?: string }, payload: unknown) {
		const snapshot = await this.snapshot(input, payload);
		const now = Date.now();
		for (const [key, entry] of this.prepared) if (entry.expires < now) this.prepared.delete(key);
		if (this.prepared.size >= 32) this.prepared.delete(this.prepared.keys().next().value!);
		this.prepared.set(digest({ input, payload }), { binding: snapshot.binding, message: snapshot.message, expires: now + 10 * 60_000 });
		return {
			invocationMessage: `${this.kind === 'read' ? 'Lecture' : 'Modification'} IA de ${path.basename(snapshot.authorization.targetPath)}`,
			confirmationMessages: { title: this.kind === 'read' ? 'Partager le contexte du classeur avec le modèle IA ?' : 'Confirmer la modification du classeur', message: snapshot.message }
		};
	}

	async authorize(input: { workbookPath?: string }, payload: unknown, token?: vscode.CancellationToken): Promise<ToolMutationAuthorization> {
		const key = digest({ input, payload });
		const prepared = this.prepared.get(key);
		this.prepared.delete(key); // Single use, including cancellation and failed validation.
		if (token?.isCancellationRequested) throw new vscode.CancellationError();
		if (!prepared || prepared.expires < Date.now()) throw new Error('Préparez à nouveau cette demande avant de la confirmer.');
		const current = await this.snapshot(input, payload);
		if (current.binding !== prepared.binding) throw new Error('La cible ou la demande a changé depuis la préparation. Relancez la demande.');
		if (token?.isCancellationRequested) throw new vscode.CancellationError();
		const read = this.kind === 'read';
		const allow = read ? 'Partager ce contexte' : 'Appliquer cette modification';
		const choice = await vscode.window.showWarningMessage(
			read ? 'Partager les données de ce classeur avec le modèle IA ?' : 'Autoriser cette modification IA du classeur ?',
			{ modal: true, detail: prepared.message }, allow
		);
		if (choice !== allow || token?.isCancellationRequested) throw new vscode.CancellationError();
		if (prepared.expires < Date.now()) throw new Error('La confirmation a expiré. Relancez la demande.');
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
