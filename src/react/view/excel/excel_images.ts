import type * as ExcelJS from '@cweijan/exceljs';
import { scanMarkup } from './ooxml_namespace';
import { assertImageAnchor, SpreadsheetBudget, SPREADSHEET_LIMITS, spreadsheetLimit } from './spreadsheet_limits';

export interface SheetImageAnchor {
    /** 0-based，可为小数（表示在单元格内的偏移） */
    col: number;
    row: number;
    /** oneCell + ext 锚点的宽高（像素，96dpi） */
    width?: number;
    height?: number;
    /** twoCell 锚点右下角 */
    brCol?: number;
    brRow?: number;
    editAs?: string;
}

export interface SheetImage {
    id: string;
    imageId: number;
    extension: 'jpeg' | 'png' | 'gif';
    base64: string;
    anchor: SheetImageAnchor;
}

export interface SheetBackgroundImage {
    imageId: number;
    extension: 'jpeg' | 'png' | 'gif';
    base64: string;
}

type ImageMedia = ExcelJS.Image;

function normalizeExtension(ext?: string): 'jpeg' | 'png' | 'gif' {
    const lower = (ext || 'png').toLowerCase();
    if (lower === 'jpg' || lower === 'jpeg') return 'jpeg';
    if (lower === 'gif') return 'gif';
    return 'png';
}

function bytesToBase64(bytes: Uint8Array): string {
    let binary = '';
    for (let i = 0; i < bytes.length; i += 1) {
        binary += String.fromCharCode(bytes[i]);
    }
    return btoa(binary);
}

function base64ToBytes(base64: string): Uint8Array {
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i += 1) {
        bytes[i] = binary.charCodeAt(i);
    }
    return bytes;
}

export function mediaToSheetImageData(media: ImageMedia, budget = new SpreadsheetBudget()): { extension: 'jpeg' | 'png' | 'gif'; base64: string } | null {
    if (media.base64) {
        budget.metadataSize(media.base64.length);
        const dataUrl = media.base64.match(/^data:image\/(\w+);base64,(.+)$/i);
        if (dataUrl) {
            return {
                extension: normalizeExtension(dataUrl[1]),
                base64: dataUrl[2],
            };
        }
        return {
            extension: normalizeExtension(media.extension),
            base64: media.base64,
        };
    }
    if (media.buffer) {
        const raw = media.buffer as ArrayBuffer | Uint8Array | { buffer: ArrayBuffer };
        const bytes = raw instanceof Uint8Array
            ? raw
            : raw instanceof ArrayBuffer
                ? new Uint8Array(raw)
                : new Uint8Array((raw as { buffer: ArrayBuffer }).buffer);
        budget.metadataSize(4 * Math.ceil(bytes.byteLength / 3));
        return {
            extension: normalizeExtension(media.extension),
            base64: bytesToBase64(bytes),
        };
    }
    return null;
}

// ExcelJS parses integers permissively and converts missing/NaN coordinates to
// zero. Require complete, non-negative markers before that conversion.
export function inspectDrawingAnchors(xml: string): void {
    let marker: Set<string> | undefined;
    let field: string | undefined;
    let offset = 0;
    const valid = scanMarkup(xml, (start, end, closing) => {
        const tag = xml.slice(start, end + 1);
        const name = /^<\/?(?:[\w.-]+:)?([\w.-]+)(?=[\s/>])/.exec(tag)?.[1];
        if (field) {
            const value = xml.slice(offset, start).trim();
            if (!closing || name !== field || !/^\d+$/.test(value) || !Number.isSafeInteger(Number(value))) {
                spreadsheetLimit('invalid drawing coordinate');
            }
            field = undefined;
        } else if (name === 'from' || name === 'to') {
            if (closing) {
                if (!marker?.has('row') || !marker.has('col')) spreadsheetLimit('missing drawing coordinate');
                marker = undefined;
            } else {
                if (marker) spreadsheetLimit('nested drawing marker');
                marker = new Set();
            }
        } else if (marker && !closing && ['row', 'col', 'rowOff', 'colOff'].includes(name)) {
            if (marker.has(name)) spreadsheetLimit('duplicate drawing coordinate');
            marker.add(name);
            field = name;
            offset = end + 1;
        }
    });
    if (!valid || marker || field) spreadsheetLimit('invalid drawing markup');
}

type ImagePoint = { col: number; row: number } & Partial<ExcelJS.IAnchor>;

function checkNativePoint(point: ImagePoint): void {
    // The fractional getters call getColumn/getRow, which may allocate rows
    // and columns. Check the underlying integer indices before touching them.
    for (const [value, limit] of [
        [point.nativeCol, SPREADSHEET_LIMITS.columns],
        [point.nativeRow, SPREADSHEET_LIMITS.rows],
    ]) {
        if (value !== undefined && (!Number.isSafeInteger(value) || value < 0 || value >= limit)) {
            spreadsheetLimit('invalid image position');
        }
    }
    for (const offset of [point.nativeColOff, point.nativeRowOff]) {
        if (offset !== undefined && (!Number.isSafeInteger(offset) || offset < 0
            || offset > SPREADSHEET_LIMITS.imagePixelsPerSide * 9525)) spreadsheetLimit('invalid image offset');
    }
}

function readImageAnchor(range: {
    tl: ImagePoint;
    br?: ImagePoint;
    ext?: { width: number; height: number };
    editAs?: string;
}): SheetImageAnchor {
    if (!range?.tl) spreadsheetLimit('missing image anchor');
    checkNativePoint(range.tl);
    if (range.br) checkNativePoint(range.br);
    const anchor: SheetImageAnchor = {
        col: range.tl.col,
        row: range.tl.row,
    };
    if (range.ext) {
        anchor.width = range.ext.width;
        anchor.height = range.ext.height;
    }
    if (range.br) {
        anchor.brCol = range.br.col;
        anchor.brRow = range.br.row;
    }
    if (range.editAs) anchor.editAs = range.editAs;
    return anchor;
}

export function readWorksheetImages(
    worksheet: ExcelJS.Worksheet,
    workbook: ExcelJS.Workbook,
    budget = new SpreadsheetBudget(),
): SheetImage[] {
    const items = worksheet.getImages();
    const images: SheetImage[] = [];
    for (let i = 0; i < items.length; i += 1) {
        const item = items[i];
        const anchor = readImageAnchor(item.range);
        budget.image(anchor);
        const imageId = Number(item.imageId);
        if (Number.isNaN(imageId)) continue;
        const media = workbook.getImage(imageId);
        const payload = mediaToSheetImageData(media, budget);
        if (!payload) continue;
        images.push({
            id: `img_${i}`,
            imageId,
            extension: payload.extension,
            base64: payload.base64,
            anchor,
        });
    }
    return images;
}

export function readWorksheetBackgroundImage(
    worksheet: ExcelJS.Worksheet,
    workbook: ExcelJS.Workbook,
    budget = new SpreadsheetBudget(),
): SheetBackgroundImage | undefined {
    const bgId = worksheet.getBackgroundImageId();
    if (bgId == null || bgId === '') return undefined;
    const imageId = Number(bgId);
    if (Number.isNaN(imageId)) return undefined;
    const media = workbook.getImage(imageId);
    const payload = mediaToSheetImageData(media, budget);
    if (!payload) return undefined;
    return {
        imageId,
        extension: payload.extension,
        base64: payload.base64,
    };
}

export function buildExcelJsImageRange(anchor: SheetImageAnchor) {
    assertImageAnchor(anchor);
    if (anchor.width != null && anchor.height != null) {
        return {
            tl: { col: anchor.col, row: anchor.row },
            ext: { width: anchor.width, height: anchor.height },
            ...(anchor.editAs ? { editAs: anchor.editAs } : {}),
        };
    }
    return {
        tl: { col: anchor.col, row: anchor.row },
        br: { col: anchor.brCol, row: anchor.brRow },
        ...(anchor.editAs ? { editAs: anchor.editAs } : {}),
    };
}

export function writeWorksheetImages(
    worksheet: ExcelJS.Worksheet,
    workbook: ExcelJS.Workbook,
    images?: SheetImage[],
    backgroundImage?: SheetBackgroundImage,
) {
    if (backgroundImage) {
        const bgBuffer = base64ToBytes(backgroundImage.base64);
        const bgId = workbook.addImage({
            buffer: bgBuffer,
            extension: backgroundImage.extension,
        });
        worksheet.addBackgroundImage(bgId);
    }
    if (!images?.length) return;
    for (let i = 0; i < images.length; i += 1) {
        const img = images[i];
        const buffer = base64ToBytes(img.base64);
        const imageId = workbook.addImage({
            buffer,
            extension: img.extension,
        });
        worksheet.addImage(imageId, buildExcelJsImageRange(img.anchor));
    }
}

export function sheetImageDataUrl(image: Pick<SheetImage, 'extension' | 'base64'>): string {
    return `data:image/${image.extension};base64,${image.base64}`;
}
