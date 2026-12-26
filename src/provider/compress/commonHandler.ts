import { Handler } from '@/common/handler';
import type { NativeExcelEditOperation } from '@/common/nativeExcelEdits';
import {
    OOXML_PACKAGE_SIGNATURE_VERIFICATION_BLOCKED_MESSAGE,
    OOXML_PACKAGE_SIGNATURE_WRITE_BLOCKED_MESSAGE,
    getPortableXlsxPreservationIssue,
} from '@/common/ooxmlPackageSignature';
import { getPlatformCapabilities, NATIVE_EXCEL_UNAVAILABLE_MESSAGE, PORTABLE_PRESERVATION_MESSAGE } from '@/common/platformCapabilities';
import { createPortableFile, getWindowsSaveIdentity, savePortableFile, saveWindowsFile } from '@/provider/portableFileSave';
import { parseSafeExternalUri } from '@/common/webviewUri';
import { requestWebviewAction, requestWebviewLaunch } from '@/excelAiVbaStudio/webviewLaunch';
import { applyNativeExcelEdits } from '@/provider/nativeExcelBridge';
import {
    assertExistingUriOoxmlPackageUnsignedForMutation,
    assertUriOoxmlPackageUnsignedForMutation,
    emitFileOfficeOpen,
    emitVirtualOfficeOpen,
    getEmbeddedSpreadsheetReadOnlyState,
    isVirtualUri,
    requiresNativeExcelForEditing,
    supportsNativeMacroEditing,
    readUriBytes,
    type EmbeddedSpreadsheetReadOnlyReason,
} from '@/provider/handlers/officeContent';
import { createHash, randomUUID } from 'crypto';
import { basename, extname } from 'path';
import * as vscode from 'vscode';
import { Uri, workspace } from 'vscode';

const fileSaveTimes: Record<string, number> = {};
const INTERNAL_SAVE_CHANGE_WINDOW_MS = 1500;
const SAVE_RESPONSE_TIMEOUT_MS = 120_000;
const MACRO_WRITE_BLOCKED_MESSAGE =
    'Protection VBA : les anciens classeurs .xls restent en lecture seule dans l’éditeur intégré afin de préserver leurs macros et données héritées. Ouvrez le fichier dans Microsoft Excel pour le modifier.';
const NATIVE_BINARY_WRITE_BLOCKED_MESSAGE =
    'La sauvegarde XLSM complète est bloquée pour préserver le projet VBA. Utilisez la sauvegarde native ciblée de l’extension.';
const SAVE_FORMATS = new Set(['xlsx', 'xlsm', 'xls', 'ods', 'csv', 'tsv']);

interface SaveRequest {
    requestId: string;
    expiresAt: number;
    loadVersion: number;
    nativeGeneration: string | undefined;
    sourceSha256: string | undefined;
    destination?: Uri;
    promise: Promise<void>;
    resolve: () => void;
    reject: (error: Error) => void;
    timer: ReturnType<typeof setTimeout>;
    cancellation: vscode.CancellationTokenSource;
    cancellationSubscription?: vscode.Disposable;
    completion?: Promise<void>;
    finish?: () => void;
}

export interface OfficeEditorSession {
    save(cancellation?: vscode.CancellationToken): Promise<void>;
    saveAs(destination: Uri, cancellation?: vscode.CancellationToken): Promise<void>;
    revert(): Promise<void>;
    backup(): Promise<OfficeEditorBackup>;
}

export interface OfficeEditorBackup {
    sheets: unknown;
    sourceSha256: string;
}

export interface OfficeDocumentLifecycle {
    readonly restoredSheets?: unknown;
    readonly restoredSourceSha256?: string;
    markChanged(): void;
    registerSession(session: OfficeEditorSession): vscode.Disposable;
}

export function shouldSkipFileChange(uri: Uri): boolean {
    const lastSaveTime = fileSaveTimes[uri.toString()];
    return Boolean(
        lastSaveTime &&
        Date.now() - lastSaveTime < INTERNAL_SAVE_CHANGE_WINDOW_MS
    );
}

function toBytes(content: unknown): Uint8Array {
    if (Array.isArray(content)) {
        if (content.length > 128 * 1024 * 1024 || content.some(value => !Number.isInteger(value) || value < 0 || value > 255)) {
            throw new Error('Invalid or oversized spreadsheet save payload.');
        }
        return new Uint8Array(content);
    }
    if (typeof content === 'string') {
        if (content.length > 128 * 1024 * 1024) throw new Error('Oversized spreadsheet save payload.');
        const bytes = new TextEncoder().encode(content);
        if (bytes.length > 128 * 1024 * 1024) throw new Error('Oversized spreadsheet save payload.');
        return bytes;
    }
    throw new Error('Invalid spreadsheet save payload.');
}

function supportsNativeWorkbookObjectEditing(uri: Uri): boolean {
    return getPlatformCapabilities().nativeExcel && uri.scheme === 'file' && ['.xlsx', '.xlsm'].includes(
        extname(uri.fsPath).toLowerCase()
    );
}

function notifyMacroWriteBlocked(handler: Handler): void {
    handler.emit('writeBlocked', {
        reason: 'macro-preservation',
        message: MACRO_WRITE_BLOCKED_MESSAGE,
    });
    void vscode.window.showWarningMessage(MACRO_WRITE_BLOCKED_MESSAGE);
}

function notifyNativeBinaryWriteBlocked(handler: Handler): void {
    handler.emit('writeBlocked', {
        reason: 'native-excel-editing',
        message: NATIVE_BINARY_WRITE_BLOCKED_MESSAGE,
    });
    void vscode.window.showWarningMessage(NATIVE_BINARY_WRITE_BLOCKED_MESSAGE);
}

function packageSignatureBlockedMessage(
    reason?: EmbeddedSpreadsheetReadOnlyReason
): string {
    return reason === 'package-signature-verification'
        ? OOXML_PACKAGE_SIGNATURE_VERIFICATION_BLOCKED_MESSAGE
        : OOXML_PACKAGE_SIGNATURE_WRITE_BLOCKED_MESSAGE;
}

function notifyPackageSignatureWriteBlocked(
    handler: Handler,
    reason?: EmbeddedSpreadsheetReadOnlyReason
): void {
    const message = packageSignatureBlockedMessage(reason);
    handler.emit('writeBlocked', {
        reason,
        message,
    });
    void vscode.window.showWarningMessage(message);
}

export function handleCommonEvent(
    uri: Uri,
    handler: Handler,
    lifecycle?: OfficeDocumentLifecycle
): void {
    let nativeLoadGeneration: string | undefined;
    let loadedSourceSha256: string | undefined;
    let windowsSaveIdentity: string | undefined;
    const nativeExcel = getPlatformCapabilities().nativeExcel;
    let sendQueue: Promise<void> = Promise.resolve();
    let restoredSheets = lifecycle?.restoredSheets;
    let restoredSourceSha256 = lifecycle?.restoredSourceSha256;
    let hasUnsavedChanges = restoredSheets !== undefined;
    let externalChangePrompt: Promise<void> | undefined;
    let disposed = false;
    let loadVersion = 0;
    let pendingSave: SaveRequest | undefined;
    let pendingSaveAs: SaveRequest | undefined;
    let activeSave: SaveRequest | undefined;
    let pendingBackup:
        | {
              requestId: string;
              promise: Promise<OfficeEditorBackup>;
              resolve: (state: OfficeEditorBackup) => void;
              reject: (error: Error) => void;
              timer: ReturnType<typeof setTimeout>;
          }
        | undefined;
    let readOnlyReason: EmbeddedSpreadsheetReadOnlyReason | undefined =
        supportsNativeMacroEditing(uri)
            ? 'native-excel-editing'
            : requiresNativeExcelForEditing(uri)
              ? 'macro-preservation'
              : undefined;

    const refreshReadOnlyState = async () => {
        const state = await getEmbeddedSpreadsheetReadOnlyState(uri);
        readOnlyReason = state.readOnlyReason;
        return state;
    };

    const assertPortableSourceUnchanged = async (): Promise<void> => {
        if (!loadedSourceSha256) {
            throw new Error('Reopen the workbook before saving: its source snapshot is missing.');
        }
        const current = createHash('sha256').update(await readUriBytes(uri)).digest('hex');
        if (current !== loadedSourceSha256) {
            throw new Error('The workbook changed on disk. Reopen it before saving to avoid overwriting newer data.');
        }
    };

    const assertPortableOutput = async (bytes: Uint8Array, extension: string): Promise<void> => {
        if (!['.xlsx', '.csv', '.tsv', '.ods'].includes(extension)) {
            throw new Error('This format cannot be written by the portable editor.');
        }
        if (extension === '.xlsx' && await getPortableXlsxPreservationIssue(bytes)) {
            throw new Error(PORTABLE_PRESERVATION_MESSAGE);
        }
    };

    const currentEditor = () => {
        const version = loadVersion;
        const hash = loadedSourceSha256;
        return () => {
            if (disposed || version !== loadVersion || !hash || hash !== loadedSourceSha256) return false;
            const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input;
            return input instanceof vscode.TabInputCustom &&
                input.viewType === 'excelAiVbaStudio.officeViewer' &&
                input.uri.toString() === uri.toString();
        };
    };

    const launchExcel = (command: 'excelAiVbaStudio.openExcel' | 'excelAiVbaStudio.openVbe') => {
        if (!nativeExcel) throw new Error(NATIVE_EXCEL_UNAVAILABLE_MESSAGE);
        return requestWebviewLaunch(handler.panel, uri, command, currentEditor());
    };

    const requestWorkbookCommand = (
        command: 'excelAiVbaStudio.openVbaDeveloper' | 'excelAiVbaStudio.openVbaExplorer' |
            'excelAiVbaStudio.exportWorkbook' | 'excelAiVbaStudio.askCopilotAboutWorkbook',
        title: string, detail: string, request?: string
    ) => {
        if (!nativeExcel) throw new Error(NATIVE_EXCEL_UNAVAILABLE_MESSAGE);
        return requestWebviewAction(handler.panel, uri, currentEditor(), {
            target: 'nativeWorkbook', title, label: 'Continuer',
            detail: [
                "Les modifications en attente peuvent être enregistrées avant l'export local du classeur et de son code VBA.",
                detail,
                ...(request ? [`Demande transmise à Copilot\n${JSON.stringify(request)}`] : [])
            ].join('\n\n'),
        }, async approval => {
            await assertPortableSourceUnchanged();
            if (!approval.isCurrent()) return;
            const uri = approval.workbookUri;
            await vscode.commands.executeCommand(command, command === 'excelAiVbaStudio.askCopilotAboutWorkbook'
                ? { resourceUri: uri, request } : uri);
        });
    };

    const updateDirty = (dirty: boolean): void => {
        hasUnsavedChanges = dirty;
        handler.panel.title = basename(uri.fsPath);
        if (dirty) {
            lifecycle?.markChanged();
        }
    };

    const send = (force = false): Promise<void> => {
        const queuedSend = sendQueue.then(async () => {
            if (!force && shouldSkipFileChange(uri)) {
                return;
            }
            if (disposed) return;
            failPendingSave(new Error('Save cancelled because the spreadsheet is reloading.'));
            loadVersion += 1;
            loadedSourceSha256 = undefined;
            windowsSaveIdentity = undefined;
            nativeLoadGeneration = undefined;
            await refreshReadOnlyState();
            if (disposed) return;
            if (isVirtualUri(uri)) {
                loadedSourceSha256 = await emitVirtualOfficeOpen(handler, uri, {
                    backupSheets: restoredSheets,
                    backupSourceSha256: restoredSourceSha256,
                });
                restoredSheets = undefined;
                restoredSourceSha256 = undefined;
                return;
            }
            nativeLoadGeneration = supportsNativeWorkbookObjectEditing(uri)
                ? randomUUID()
                : undefined;
            // A linked/read-only source may still be viewed or exported to a
            // new name. Never authorize in-place persistence without its ID.
            const probeIdentity = async () => process.platform === 'win32' && uri.scheme === 'file'
                ? getWindowsSaveIdentity(uri.fsPath).catch(() => undefined) : undefined;
            const before = await probeIdentity();
            const openedSha = await emitFileOfficeOpen(handler, uri, {
                nativeLoadGeneration,
                backupSheets: restoredSheets,
                backupSourceSha256: restoredSourceSha256,
            });
            if (before && before === await probeIdentity()) windowsSaveIdentity = before;
            loadedSourceSha256 = openedSha;
            restoredSheets = undefined;
            restoredSourceSha256 = undefined;
        });
        sendQueue = queuedSend.catch(() => undefined);
        return queuedSend;
    };

    const isPendingSave = (request: SaveRequest): boolean =>
        !disposed && (pendingSave === request || pendingSaveAs === request);

    const failPendingSave = (error: Error, only?: SaveRequest): void => {
        for (const request of [pendingSave, pendingSaveAs]) {
            if (request && (!only || request === only)) {
                clearTimeout(request.timer);
                request.cancellation.cancel();
                if (activeSave !== request) {
                    request.cancellationSubscription?.dispose();
                    request.cancellation.dispose();
                }
                request.reject(error);
                if (pendingSave === request) pendingSave = undefined;
                if (pendingSaveAs === request) pendingSaveAs = undefined;
            }
        }
    };

    const assertCurrentSave = (request: SaveRequest): void => {
        // The event loop may deliver a response before a delayed timeout callback.
        if (Date.now() >= request.expiresAt) {
            throw new Error('Spreadsheet save authorization expired.');
        }
        if (!isPendingSave(request) || request.cancellation.token.isCancellationRequested
            || request.loadVersion !== loadVersion || request.nativeGeneration !== nativeLoadGeneration
            || !request.sourceSha256 || request.sourceSha256 !== loadedSourceSha256) {
            throw new Error('Spreadsheet save was cancelled or its loaded version changed.');
        }
    };

    const takeSaveRequest = (payload: unknown, saveAs = false): SaveRequest | undefined => {
        const request = saveAs ? pendingSaveAs : pendingSave;
        if (!request || disposed || activeSave || !payload || typeof payload !== 'object'
            || (payload as { requestId?: unknown }).requestId !== request.requestId) return undefined;
        // Claim the nonce synchronously before any await. The deadline is also
        // checked at dispatch, but never interrupts an already started write.
        clearTimeout(request.timer);
        activeSave = request;
        request.completion = new Promise(resolve => { request.finish = resolve; });
        return request;
    };

    const finishSave = (request: SaveRequest): void => {
        if (activeSave === request) activeSave = undefined;
        request.cancellationSubscription?.dispose();
        request.cancellation.dispose();
        request.finish?.();
    };

    const completeSave = (request: SaveRequest): boolean => {
        if (!isPendingSave(request) || request.loadVersion !== loadVersion) return false;
        if (pendingSave === request) pendingSave = undefined;
        if (pendingSaveAs === request) pendingSaveAs = undefined;
        clearTimeout(request.timer);
        updateDirty(false);
        request.resolve();
        return true;
    };

    const createSaveRequest = (destination?: Uri, cancellation?: vscode.CancellationToken): SaveRequest => {
        let resolveRequest!: () => void;
        let rejectRequest!: (error: Error) => void;
        const promise = new Promise<void>((resolvePromise, rejectPromise) => {
            resolveRequest = resolvePromise;
            rejectRequest = rejectPromise;
        });
        const request: SaveRequest = {
            requestId: randomUUID(), loadVersion, sourceSha256: loadedSourceSha256,
            expiresAt: Date.now() + SAVE_RESPONSE_TIMEOUT_MS, nativeGeneration: nativeLoadGeneration,
            destination, promise, resolve: resolveRequest, reject: rejectRequest,
            cancellation: new vscode.CancellationTokenSource(),
            timer: setTimeout(() => {
                failPendingSave(new Error('Timed out while waiting for the spreadsheet save.'), request);
                handler.emit('writeBlocked', { requestId: request.requestId, message: 'Spreadsheet save timed out.' });
            }, SAVE_RESPONSE_TIMEOUT_MS),
        };
        request.cancellationSubscription = cancellation?.onCancellationRequested(() => {
            request.cancellation.cancel();
            // A transaction already dispatched to Excel reports its actual result.
            // Before dispatch, native and portable writers check this token again.
            if (isPendingSave(request) && activeSave !== request) {
                failPendingSave(new vscode.CancellationError(), request);
                handler.emit('writeBlocked', { requestId: request.requestId, message: 'Spreadsheet save was cancelled.' });
            }
        });
        return request;
    };

    const requestSave = (cancellation?: vscode.CancellationToken): Promise<void> => {
        if (cancellation?.isCancellationRequested) return Promise.reject(new vscode.CancellationError());
        if (pendingSave) return pendingSave.promise;
        if (disposed || activeSave) return Promise.reject(new Error('The spreadsheet editor is closed or a previous save is finishing.'));
        if (pendingSaveAs) return Promise.reject(new Error('A Save As operation is already running.'));
        if (!loadedSourceSha256) return Promise.reject(new Error('Spreadsheet source snapshot is not available.'));
        const request = createSaveRequest(undefined, cancellation);
        pendingSave = request;
        handler.emit('requestSave', { requestId: request.requestId });
        return request.promise;
    };

    const requestSaveAs = (destination: Uri, cancellation?: vscode.CancellationToken): Promise<void> => {
        if (cancellation?.isCancellationRequested) return Promise.reject(new vscode.CancellationError());
        if (pendingSaveAs) {
            return pendingSaveAs.destination?.toString() === destination.toString()
                ? pendingSaveAs.promise
                : Promise.reject(new Error('A Save As operation to a different destination is already running.'));
        }
        if (disposed || activeSave) return Promise.reject(new Error('The spreadsheet editor is closed or a previous save is finishing.'));
        if (pendingSave) return Promise.reject(new Error('A save operation is already running.'));
        if (!loadedSourceSha256) return Promise.reject(new Error('Spreadsheet source snapshot is not available.'));
        const request = createSaveRequest(destination, cancellation);
        pendingSaveAs = request;
        handler.emit('requestSaveAs', {
            requestId: request.requestId,
            ext: extname(destination.fsPath).replace(/^\./, '').toLowerCase(),
        });
        return request.promise;
    };

    const requestBackup = (): Promise<OfficeEditorBackup> => {
        if (disposed) return Promise.reject(new Error('Spreadsheet editor was closed.'));
        if (pendingBackup) {
            return pendingBackup.promise;
        }
        const requestId = randomUUID();
        let resolveRequest!: (state: OfficeEditorBackup) => void;
        let rejectRequest!: (error: Error) => void;
        const promise = new Promise<OfficeEditorBackup>((resolvePromise, rejectPromise) => {
            resolveRequest = resolvePromise;
            rejectRequest = rejectPromise;
        });
        const request = {
            requestId,
            promise,
            resolve: resolveRequest,
            reject: rejectRequest,
            timer: setTimeout(() => {
                if (pendingBackup === request) {
                    pendingBackup = undefined;
                    rejectRequest(new Error('Timed out while backing up the spreadsheet.'));
                }
            }, 30_000),
        };
        pendingBackup = request;
        handler.emit('requestBackup', { requestId });
        return promise;
    };

    const assertActiveDocument = (): void => {
        const activeTab = vscode.window.tabGroups.activeTabGroup.activeTab;
        const input = activeTab?.input;
        if (
            disposed || !handler.panel.active ||
            !(input instanceof vscode.TabInputCustom) ||
            input.viewType !== 'excelAiVbaStudio.officeViewer' ||
            input.uri.toString() !== uri.toString()
        ) {
            throw new Error(
                'Save refused because this spreadsheet is no longer the active editor.'
            );
        }
    };

    // A renderer message is not a trusted save gesture. Save As already has a
    // host file picker. VS Code's own Save command enters requestSave directly.
    let confirmingSave = false;
    const requestEditorSave = async (saveAs: boolean): Promise<void> => {
        if (confirmingSave || pendingSave || pendingSaveAs || !loadedSourceSha256) return;
        assertActiveDocument();
        if (saveAs) {
            await workspace.saveAs(uri);
            return;
        }
        const version = loadVersion;
        const hash = loadedSourceSha256;
        const save = 'Enregistrer';
        confirmingSave = true;
        try {
            const choice = await vscode.window.showWarningMessage(
                'Enregistrer les modifications de ce classeur ?',
                { modal: true, detail: uri.toString() },
                save
            );
            if (choice !== save || version !== loadVersion || hash !== loadedSourceSha256) return;
            assertActiveDocument();
            await workspace.save(uri);
        } finally {
            confirmingSave = false;
        }
    };

    const sessionRegistration = lifecycle?.registerSession({
        save: requestSave,
        saveAs: requestSaveAs,
        revert: async () => {
            failPendingSave(new Error('Save cancelled by revert.'));
            activeSave?.cancellation.cancel();
            await activeSave?.completion;
            restoredSheets = undefined;
            restoredSourceSha256 = undefined;
            updateDirty(false);
            await send(true);
        },
        backup: requestBackup,
    });

    handler
        .on('editInVSCode', (full: boolean) => {
            const side = full === true ? vscode.ViewColumn.Active : vscode.ViewColumn.Beside;
            return requestWebviewAction(handler.panel, uri, currentEditor(), {
                target: 'editor', title: "Ouvrir ce fichier dans l'éditeur de texte de VS Code ?",
                label: 'Ouvrir', detail: full === true ? 'Dans le groupe actif.' : 'Dans un groupe adjacent.',
            }, () => vscode.commands.executeCommand('vscode.openWith', uri, 'default', side));
        })
        .on('init', () => send())
        .on('fileChange', () => {
            if (shouldSkipFileChange(uri)) {
                return;
            }
            if (!hasUnsavedChanges) {
                return send();
            }
            if (externalChangePrompt) {
                return externalChangePrompt;
            }
            const pendingPrompt = (async () => {
                const reload = 'Recharger le fichier';
                const keep = 'Conserver mes modifications';
                const choice = await vscode.window.showWarningMessage(
                    'Le fichier a changé sur le disque pendant que vous avez des modifications non sauvegardées.',
                    {
                        modal: true,
                        detail:
                            'Recharger abandonne les modifications de la grille. ' +
                            'Les conserver empêche tout rechargement automatique.',
                    },
                    reload,
                    keep
                );
                if (choice === reload) {
                    try {
                        assertActiveDocument();
                        await vscode.commands.executeCommand('workbench.action.files.revert');
                    } catch (error) {
                        void vscode.window.showWarningMessage(
                            error instanceof Error
                                ? error.message
                                : String(error)
                        );
                    }
                }
            })();
            externalChangePrompt = pendingPrompt.finally(() => {
                externalChangePrompt = undefined;
            });
            return externalChangePrompt;
        })
        .on('change', () => {
            if (readOnlyReason === 'portable-preservation') {
                handler.emit('writeBlocked', { message: PORTABLE_PRESERVATION_MESSAGE });
                return;
            }
            if (readOnlyReason === 'macro-preservation') {
                notifyMacroWriteBlocked(handler);
                return;
            }
            if (
                readOnlyReason === 'package-signature' ||
                readOnlyReason === 'package-signature-verification'
            ) {
                notifyPackageSignatureWriteBlocked(handler, readOnlyReason);
                return;
            }
            updateDirty(true);
        })
        .on('save', async (payload: { requestId?: string; content?: unknown }) => {
            const request = takeSaveRequest(payload);
            if (!request) return;
            try {
                assertCurrentSave(request);
                const state = await refreshReadOnlyState();
                assertCurrentSave(request);
                if (state.readOnlyReason === 'portable-preservation') throw new Error(PORTABLE_PRESERVATION_MESSAGE);
                if (state.readOnlyReason === 'macro-preservation') {
                    notifyMacroWriteBlocked(handler);
                    throw new Error(MACRO_WRITE_BLOCKED_MESSAGE);
                }
                if (state.readOnlyReason === 'native-excel-editing') {
                    notifyNativeBinaryWriteBlocked(handler);
                    throw new Error(NATIVE_BINARY_WRITE_BLOCKED_MESSAGE);
                }
                if (
                    state.readOnlyReason === 'package-signature' ||
                    state.readOnlyReason === 'package-signature-verification'
                ) {
                    notifyPackageSignatureWriteBlocked(
                        handler,
                        state.readOnlyReason
                    );
                    throw new Error(
                        packageSignatureBlockedMessage(state.readOnlyReason)
                    );
                }
                const bytes = toBytes(payload.content);
                if (state.readOnly) {
                    throw new Error('Read-only spreadsheets must be saved to a new file.');
                }
                await assertUriOoxmlPackageUnsignedForMutation(uri);
                await assertPortableSourceUnchanged();
                await assertPortableOutput(bytes, extname(uri.fsPath).toLowerCase());
                assertCurrentSave(request);
                fileSaveTimes[uri.toString()] = Date.now();
                if (uri.scheme === 'file' && process.platform === 'win32') {
                    loadedSourceSha256 = await saveWindowsFile(uri.fsPath, bytes, request.sourceSha256!, windowsSaveIdentity, () => assertCurrentSave(request));
                } else if (uri.scheme === 'file') {
                    loadedSourceSha256 = await savePortableFile(uri.fsPath, bytes, request.sourceSha256!, () => assertCurrentSave(request));
                } else {
                    await workspace.fs.writeFile(uri, bytes);
                    loadedSourceSha256 = createHash('sha256').update(bytes).digest('hex');
                }
                fileSaveTimes[uri.toString()] = Date.now();
                if (completeSave(request)) handler.emit('saveDone', {
                    requestId: request.requestId,
                    sourceSha256: createHash('sha256')
                        .update(bytes)
                        .digest('hex'),
                });
            } catch (error) {
                const saveError =
                    error instanceof Error ? error : new Error(String(error));
                const current = isPendingSave(request);
                failPendingSave(saveError, request);
                if (current) handler.emit('writeBlocked', {
                    requestId: request.requestId,
                    message: saveError.message,
                });
                throw saveError;
            } finally {
                finishSave(request);
            }
        })
        .on('saveAs', async (payload: { requestId?: string; content: number[]; ext?: string }) => {
            const request = takeSaveRequest(payload, true);
            if (!request) return;
            try {
                assertCurrentSave(request);
                const state = await refreshReadOnlyState();
                assertCurrentSave(request);
                if (state.readOnlyReason === 'portable-preservation') throw new Error(PORTABLE_PRESERVATION_MESSAGE);
                if (state.readOnlyReason === 'macro-preservation') {
                    notifyMacroWriteBlocked(handler);
                    throw new Error(MACRO_WRITE_BLOCKED_MESSAGE);
                }
                if (state.readOnlyReason === 'native-excel-editing') {
                    notifyNativeBinaryWriteBlocked(handler);
                    throw new Error(NATIVE_BINARY_WRITE_BLOCKED_MESSAGE);
                }
                if (
                    state.readOnlyReason === 'package-signature' ||
                    state.readOnlyReason === 'package-signature-verification'
                ) {
                    notifyPackageSignatureWriteBlocked(
                        handler,
                        state.readOnlyReason
                    );
                    throw new Error(
                        packageSignatureBlockedMessage(state.readOnlyReason)
                    );
                }
                const ext = (payload?.ext ?? 'xlsx').toLowerCase();
                if (!SAVE_FORMATS.has(ext) || !Array.isArray(payload?.content)) {
                    throw new Error(`Unsupported spreadsheet save format: ${ext}`);
                }

                const bytes = toBytes(payload.content);
                const target = request.destination;
                if (!target) throw new Error('Save As is missing its selected destination.');

                await assertUriOoxmlPackageUnsignedForMutation(uri);
                await assertPortableSourceUnchanged();
                if (
                    extname(target.fsPath).toLowerCase() !== `.${ext}`
                ) {
                    throw new Error('Save As requires a file matching the selected format.');
                }
                await assertPortableOutput(bytes, extname(target.fsPath).toLowerCase());
                if (target.toString() !== uri.toString()) {
                    await assertExistingUriOoxmlPackageUnsignedForMutation(target);
                }

                assertCurrentSave(request);
                fileSaveTimes[target.toString()] = Date.now();
                if (target.scheme === 'file' && target.toString() !== uri.toString()) {
                    await createPortableFile(target.fsPath, bytes, () => assertCurrentSave(request));
                } else if (target.scheme === 'file' && process.platform === 'win32') {
                    loadedSourceSha256 = await saveWindowsFile(target.fsPath, bytes, request.sourceSha256!, windowsSaveIdentity, () => assertCurrentSave(request));
                } else if (target.scheme === 'file') {
                    loadedSourceSha256 = await savePortableFile(target.fsPath, bytes, request.sourceSha256!, () => assertCurrentSave(request));
                } else {
                    await workspace.fs.writeFile(target, bytes);
                    if (target.toString() === uri.toString()) loadedSourceSha256 = createHash('sha256').update(bytes).digest('hex');
                }
                fileSaveTimes[target.toString()] = Date.now();
                if (completeSave(request)) handler.emit('saveDone', {
                    requestId: request.requestId,
                    sourceSha256: createHash('sha256')
                        .update(bytes)
                        .digest('hex'),
                });
            } catch (error) {
                const saveError =
                    error instanceof Error ? error : new Error(String(error));
                const current = isPendingSave(request);
                failPendingSave(saveError, request);
                if (current) handler.emit('writeBlocked', {
                    requestId: request.requestId,
                    message: saveError.message,
                });
                throw saveError;
            } finally {
                finishSave(request);
            }
        })
        .on('saveNative', async (payload: {
            requestId?: string;
            operations: NativeExcelEditOperation[];
            expectedWorkbookSha256: string;
            nativeLoadGeneration: string;
        }) => {
            const request = takeSaveRequest(payload);
            if (!request) return;
            try {
                assertCurrentSave(request);
                if (!nativeExcel) throw new Error(NATIVE_EXCEL_UNAVAILABLE_MESSAGE);
                const state = await refreshReadOnlyState();
                assertCurrentSave(request);
                if (
                    state.readOnlyReason === 'package-signature' ||
                    state.readOnlyReason === 'package-signature-verification'
                ) {
                    notifyPackageSignatureWriteBlocked(
                        handler,
                        state.readOnlyReason
                    );
                    throw new Error(
                        packageSignatureBlockedMessage(state.readOnlyReason)
                    );
                }
                if (
                    state.readOnly ||
                    uri.scheme !== 'file' ||
                    !supportsNativeWorkbookObjectEditing(uri) ||
                    (
                        state.readOnlyReason !== 'native-excel-editing' &&
                        extname(uri.fsPath).toLowerCase() !== '.xlsx'
                    )
                ) {
                    notifyNativeBinaryWriteBlocked(handler);
                    throw new Error(NATIVE_BINARY_WRITE_BLOCKED_MESSAGE);
                }

                if (
                    !nativeLoadGeneration ||
                    payload?.nativeLoadGeneration !== nativeLoadGeneration ||
                    !request.sourceSha256 ||
                    payload.expectedWorkbookSha256 !== request.sourceSha256 ||
                    request.sourceSha256 !== loadedSourceSha256
                ) {
                    throw new Error(
                        'La sauvegarde native est refusée : une version plus récente est en cours de chargement.'
                    );
                }

                await assertUriOoxmlPackageUnsignedForMutation(uri);

                assertCurrentSave(request);
                fileSaveTimes[uri.toString()] = Date.now();
                await applyNativeExcelEdits(
                    uri.fsPath,
                    payload.operations,
                    request.sourceSha256,
                    request.cancellation.token
                );
                nativeLoadGeneration = undefined;
                fileSaveTimes[uri.toString()] = Date.now();
                if (completeSave(request)) {
                    handler.emit('saveDone', { requestId: request.requestId });
                    await send(true);
                }
            } catch (error) {
                const message =
                    error instanceof Error
                        ? error.message
                        : 'La sauvegarde native Excel a échoué.';
                const current = isPendingSave(request);
                failPendingSave(error instanceof Error ? error : new Error(message), request);
                if (current) {
                    handler.emit('writeBlocked', {
                        requestId: request.requestId,
                        reason: 'native-excel-editing', message,
                    });
                    void vscode.window.showErrorMessage(message);
                }
            } finally {
                finishSave(request);
            }
        })
        .on('clean', (payload?: { requestId?: string }) => {
            const request = takeSaveRequest(payload);
            if (!request) return;
            try {
                assertCurrentSave(request);
                if (completeSave(request)) handler.emit('saveDone', { requestId: request.requestId });
            } catch (error) {
                failPendingSave(error instanceof Error ? error : new Error(String(error)), request);
            } finally {
                finishSave(request);
            }
        })
        .on('saveRejected', (payload?: { requestId?: string; message?: string }) => {
            const request = [pendingSave, pendingSaveAs].find(candidate => candidate?.requestId === payload?.requestId);
            if (!request || activeSave === request) return;
            failPendingSave(new Error(typeof payload?.message === 'string' ? payload.message : 'Spreadsheet save was refused.'), request);
        })
        .on('requestHostSave', async () => {
            try {
                await requestEditorSave(false);
            } catch (error) {
                handler.emit('writeBlocked', {
                    message:
                        error instanceof Error
                            ? error.message
                            : String(error),
                });
            }
        })
        .on('requestHostSaveAs', async () => {
            try {
                await requestEditorSave(true);
            } catch (error) {
                handler.emit('writeBlocked', {
                    message:
                        error instanceof Error
                            ? error.message
                            : String(error),
                });
            }
        })
        .on('backupState', (payload?: {
            requestId?: string;
            sheets?: unknown;
            sourceSha256?: string;
            error?: string;
        }) => {
            if (
                !pendingBackup ||
                payload?.requestId !== pendingBackup.requestId
            ) {
                return;
            }
            const request = pendingBackup;
            pendingBackup = undefined;
            clearTimeout(request.timer);
            if (payload?.error) {
                request.reject(new Error(payload.error));
            } else if (
                !/^[0-9a-f]{64}$/.test(payload?.sourceSha256 ?? '') ||
                payload?.sourceSha256 !== loadedSourceSha256
            ) {
                request.reject(
                    new Error('Spreadsheet backup source does not match the loaded workbook.')
                );
            } else {
                request.resolve({
                    sheets: payload?.sheets,
                    sourceSha256: payload.sourceSha256!,
                });
            }
        })
        .on('newWorkbook', () => requestWebviewAction(handler.panel, uri, currentEditor(), {
            target: 'editor', title: 'Créer un nouveau classeur ?', label: 'Choisir la destination',
            detail: 'VS Code vous demandera où enregistrer le nouveau fichier.',
        }, () => vscode.commands.executeCommand('excelAiVbaStudio.newWorkbook')))
        .on('openVbaDeveloper', () => requestWorkbookCommand(
            'excelAiVbaStudio.openVbaDeveloper', 'Ouvrir le mode Développeur VBA ?',
            'Une nouvelle fenêtre VS Code ouvrira le dossier VBA généré, avec les instructions Copilot.'
        ))
        .on('openExcel', () => launchExcel('excelAiVbaStudio.openExcel'))
        .on('openVbe', () => launchExcel('excelAiVbaStudio.openVbe'))
        .on('exportWorkbookContext', () => requestWorkbookCommand(
            'excelAiVbaStudio.exportWorkbook', 'Exporter le contexte du classeur ?',
            'VS Code enregistrera les données localement et ouvrira le contexte du classeur.'
        ))
        .on('openVbaExplorer', () => requestWorkbookCommand(
            'excelAiVbaStudio.openVbaExplorer', 'Ouvrir le Studio VBA ?',
            'Le dossier VBA généré et les instructions Copilot seront ajoutés à votre espace de travail.'
        ))
        .on('askCopilotAboutWorkbook', (request?: string) => requestWorkbookCommand(
            'excelAiVbaStudio.askCopilotAboutWorkbook', 'Demander une analyse du classeur à Copilot ?',
            "Le dossier VBA sera ajouté à votre espace de travail. Copilot peut envoyer les données et le code à un service distant. En cas d'échec, la demande sera copiée dans le presse-papiers.",
            typeof request === 'string' ? request.trim().slice(0, 4000) : undefined
        ))
        .on('openExternal', (url: string) => {
            const externalUri = parseSafeExternalUri(url);
            if (!externalUri) return;
            return requestWebviewAction(handler.panel, uri, currentEditor(), {
                target: 'editor', title: 'Ouvrir ce lien dans une application externe ?', label: 'Ouvrir le lien',
                detail: JSON.stringify(externalUri.toString()),
            }, () => vscode.env.openExternal(externalUri));
        })
        .on('dispose', () => {
            disposed = true;
            activeSave?.cancellation.cancel();
            sessionRegistration?.dispose();
            failPendingSave(new Error('Spreadsheet editor was closed.'));
            if (pendingBackup) {
                clearTimeout(pendingBackup.timer);
                pendingBackup.reject(
                    new Error('Spreadsheet editor was closed before backup.')
                );
                pendingBackup = undefined;
            }
            delete fileSaveTimes[uri.toString()];
        });
}
