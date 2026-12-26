import { createHash } from 'crypto';
import * as fs from 'fs';
import * as vscode from 'vscode';
import { errorMessage } from '../common/errorMessage';
import { canonicalizeWorkbookUri } from './security';

type LaunchCommand = 'excelAiVbaStudio.openExcel' | 'excelAiVbaStudio.openVbe';
const nextRequest = new WeakMap<vscode.WebviewPanel, number>();
const DUPLICATE_WINDOW_MS = 1_500;
const CONFIRMATION_LIFETIME_MS = 120_000;

type WebviewAction = {
	readonly title: string;
	readonly detail: string;
	readonly label: string;
} & (
	| { readonly target: 'nativeWorkbook' | 'editor' }
	| { readonly target: 'studioWorkbook'; readonly expectedWorkbookSha256: string }
);

interface WebviewApproval {
	readonly workbookUri: vscode.Uri;
	readonly workbookSha256?: string;
	isCurrent(): boolean;
	assertUnchanged(): Promise<void>;
}

async function currentWorkbookHash(uri: vscode.Uri): Promise<string> {
	const hash = createHash('sha256');
	let bytes = 0;
	for await (const chunk of fs.createReadStream(uri.fsPath)) {
		bytes += chunk.length;
		if (bytes > 512 * 1024 * 1024) throw new Error('Le classeur dépasse la limite de 512 Mio.');
		hash.update(chunk as Buffer);
	}
	return hash.digest('hex');
}

/** Only a fresh host decision may dispatch a single action. Never serialize
 * the MessageItem, the approval, or the dispatch callback to the renderer. */
export async function requestWebviewAction(
	panel: vscode.WebviewPanel,
	uri: vscode.Uri,
	isCurrent: () => boolean,
	action: WebviewAction,
	dispatch: (approval: WebviewApproval) => PromiseLike<unknown>
): Promise<void> {
	let deactivated = false;
	const live = () => !deactivated && vscode.workspace.isTrusted && isCurrent() &&
		panel.active && panel.visible;
	if (!live() || Date.now() < (nextRequest.get(panel) ?? 0)) return;
	nextRequest.set(panel, Infinity);
	const listener = panel.onDidChangeViewState(() => {
		if (!panel.active || !panel.visible) deactivated = true;
	});
	try {
		// New files, text editor handoff and links also work on portable/virtual documents.
		const resolve = () => action.target === 'editor' ? uri : canonicalizeWorkbookUri(uri);
		const workbookUri = await resolve();
		if (!live()) return;
		const workbookSha256 = action.target === 'studioWorkbook' ? action.expectedWorkbookSha256 : undefined;
		if (action.target === 'studioWorkbook' && (
			workbookUri.fsPath !== uri.fsPath || !workbookSha256 ||
			await currentWorkbookHash(workbookUri) !== workbookSha256
		)) {
			throw new Error('Le classeur a changé. Rouvrez le Studio VBA depuis le classeur.');
		}
		if (!live()) return;
		const approval = { title: action.label };
		const expires = Date.now() + CONFIRMATION_LIFETIME_MS;
		const valid = () => live() && Date.now() < expires;
		const detail = [
			action.target === 'editor' ? uri.toString() : workbookUri.fsPath,
			...(workbookSha256 ? [`SHA-256 du classeur  ${workbookSha256}`] : []),
			action.detail
		].join('\n\n');
		const choice = await vscode.window.showWarningMessage(action.title, { modal: true, detail }, approval);
		if (choice !== approval || !valid()) return;
		const assertUnchanged = async () => {
			if (!valid() || (await resolve()).fsPath !== workbookUri.fsPath ||
				(workbookSha256 && await currentWorkbookHash(workbookUri) !== workbookSha256) || !valid()) {
				throw new Error("Le classeur ou le panneau a changé, ou la confirmation a expiré. Relancez l'action.");
			}
		};
		await assertUnchanged();
		if (valid()) await dispatch({ workbookUri, workbookSha256, isCurrent: valid, assertUnchanged });
	} catch (error) {
		if (live()) void vscode.window.showErrorMessage(errorMessage(error));
	} finally {
		deactivated = true;
		listener.dispose();
		nextRequest.set(panel, Date.now() + DUPLICATE_WINDOW_MS);
	}
}

export async function requestWebviewLaunch(
	panel: vscode.WebviewPanel,
	uri: vscode.Uri,
	command: LaunchCommand,
	isCurrent: () => boolean,
	open?: (target: vscode.Uri, showVbe: boolean) => Promise<void>
): Promise<void> {
	const showVbe = command === 'excelAiVbaStudio.openVbe';
	await requestWebviewAction(panel, uri, isCurrent, {
		target: 'nativeWorkbook',
		title: showVbe ? "Ouvrir le classeur dans Excel et afficher l'éditeur VBA (VBE) ?"
			: 'Ouvrir le classeur dans Microsoft Excel ?',
		label: showVbe ? 'Ouvrir Excel et le VBE' : 'Ouvrir Excel',
		detail: [
			"Les modifications en attente de ce classeur seront enregistrées avant l'ouverture.",
			"Excel peut exécuter des macros à l'ouverture selon vos paramètres de sécurité."
		].join('\n\n')
	}, ({ workbookUri }) => open ? open(workbookUri, showVbe) : vscode.commands.executeCommand(command, workbookUri));
}
