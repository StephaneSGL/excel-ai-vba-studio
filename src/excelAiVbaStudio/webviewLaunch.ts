import * as vscode from 'vscode';
import { errorMessage } from '../common/errorMessage';
import { canonicalizeWorkbookUri } from './security';

type LaunchCommand = 'excelAiVbaStudio.openExcel' | 'excelAiVbaStudio.openVbe';
const nextRequest = new WeakMap<vscode.WebviewPanel, number>();
const DUPLICATE_WINDOW_MS = 1_500;
const CONFIRMATION_LIFETIME_MS = 120_000;

/** Webview messages can request a prompt. Only the host can authorize a launch. */
export async function requestWebviewLaunch(
	panel: vscode.WebviewPanel,
	uri: vscode.Uri,
	command: LaunchCommand,
	isCurrent: () => boolean,
	open?: (target: vscode.Uri, showVbe: boolean) => Promise<void>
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
		const target = await canonicalizeWorkbookUri(uri);
		if (!live()) return;
		const showVbe = command === 'excelAiVbaStudio.openVbe';
		// The MessageItem itself is the one-use interaction token. It stays in
		// this invocation and is never serialized to or accepted from the webview.
		const approval = { title: showVbe ? 'Ouvrir Excel et le VBE' : 'Ouvrir Excel' };
		const expires = Date.now() + CONFIRMATION_LIFETIME_MS;
		const choice = await vscode.window.showWarningMessage(
			showVbe ? "Ouvrir le classeur dans Excel et afficher l'éditeur VBA (VBE) ?"
				: 'Ouvrir le classeur dans Microsoft Excel ?',
			{
				modal: true,
				detail: [
					target.fsPath,
					"Les modifications en attente de ce classeur seront enregistrées avant l'ouverture.",
					"Excel peut exécuter des macros à l'ouverture selon vos paramètres de sécurité."
				].join('\n\n')
			},
			approval
		);
		if (choice !== approval || !live() || Date.now() >= expires) return;
		const current = await canonicalizeWorkbookUri(uri);
		if (!live() || Date.now() >= expires || current.fsPath !== target.fsPath) return;
		if (open) await open(target, showVbe);
		else await vscode.commands.executeCommand(command, target);
	} catch (error) {
		if (live()) void vscode.window.showErrorMessage(errorMessage(error));
	} finally {
		listener.dispose();
		nextRequest.set(panel, Date.now() + DUPLICATE_WINDOW_MS);
	}
}
