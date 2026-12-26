import { scanMarkup } from './ooxml_namespace';

// Keep the validator usable in both the extension host and webview without
// importing the browser grid (even as a type-only compilation dependency).
interface BudgetSheet {
    rows?: { len?: number; [key: string]: number | { cells?: Record<string, { text?: unknown; style?: number }> } };
    cols?: { len?: number; [key: string]: unknown };
    styles?: unknown[];
    merges?: string[];
    images?: Array<{ anchor?: unknown }>;
    validations?: Array<{ refs?: string[] }>;
}

// These are editor budgets, not Excel's file-format limits. Refuse the whole
// import with an explanation; never truncate data that could later be saved.
export const SPREADSHEET_LIMITS = Object.freeze({
    sheets: 128,
    rows: 100_000,
    columns: 16_384,
    rangeArea: 2_000_000,
    cells: 250_000,
    merges: 10_000,
    mergedCells: 250_000,
    images: 512,
    imagePixelsPerSide: 16_384,
    imageCoordinateSteps: 1_000_000,
    decodedCharacters: 16 * 1024 * 1024,
    stateCharacters: 64 * 1024 * 1024,
    stateNodes: 2_000_000,
});

export function spreadsheetLimit(reason: string): never {
    throw new Error(`Spreadsheet editor limit exceeded: ${reason}. Open this workbook in Excel instead; no data was imported or truncated.`);
}

function checkCount(value: number, maximum: number, label: string): void {
    if (!Number.isSafeInteger(value) || value < 0 || value > maximum) {
        spreadsheetLimit(`${label} must be between 0 and ${maximum}`);
    }
}

export function assertSpreadsheetDimensions(rows: number, columns: number): void {
    checkCount(rows, SPREADSHEET_LIMITS.rows, 'rows');
    checkCount(columns, SPREADSHEET_LIMITS.columns, 'columns');
}

export function assertImageSize(width: number, height: number): void {
    for (const size of [width, height]) {
        if (!Number.isFinite(size) || size <= 0 || size > SPREADSHEET_LIMITS.imagePixelsPerSide) {
            spreadsheetLimit('invalid image dimensions');
        }
    }
}

// Coordinates are zero-based, with a possible fractional offset inside a cell.
// Charge the number of row/column visits made by getImageDisplayRect per redraw.
export function assertImageAnchor(anchor: unknown): number {
    if (!anchor || typeof anchor !== 'object' || Array.isArray(anchor)) spreadsheetLimit('invalid image anchor');
    const { col, row, brCol, brRow, width, height } = anchor as Record<string, number>;
    function steps(c: number, r: number): number {
        if (!Number.isFinite(c) || !Number.isFinite(r) || c < 0 || r < 0
            || c >= SPREADSHEET_LIMITS.columns || r >= SPREADSHEET_LIMITS.rows) {
            spreadsheetLimit('invalid image position');
        }
        return Math.floor(c) + Math.floor(r) + 2;
    }
    const origin = steps(col, row);
    if (brCol !== undefined || brRow !== undefined) {
        const corner = steps(brCol, brRow);
        if (brCol <= col || brRow <= row || width !== undefined || height !== undefined) {
            spreadsheetLimit('invalid image corners');
        }
        return origin + corner;
    }
    assertImageSize(width, height);
    return origin;
}

export function spreadsheetAddress(address: string): { r: number; c: number } {
    const match = /^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$/i.exec(address);
    if (!match) return spreadsheetLimit('invalid cell address');
    let column = 0;
    for (const letter of match[1].toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
    const row = Number(match[2]);
    checkCount(row, SPREADSHEET_LIMITS.rows, 'row index');
    checkCount(column, SPREADSHEET_LIMITS.columns, 'column index');
    return { r: row - 1, c: column - 1 };
}

export function spreadsheetRange(ref: string): { s: { r: number; c: number }; e: { r: number; c: number }; area: number } {
    const separator = ref.indexOf(':');
    if (separator !== ref.lastIndexOf(':')) return spreadsheetLimit('invalid cell range');
    const s = spreadsheetAddress(separator < 0 ? ref : ref.slice(0, separator));
    const e = separator < 0 ? s : spreadsheetAddress(ref.slice(separator + 1));
    if (e.r < s.r || e.c < s.c) return spreadsheetLimit('reversed cell range');
    const area = (e.r - s.r + 1) * (e.c - s.c + 1);
    // Sparse dimensions are not a promise to materialize the whole rectangle.
    assertSpreadsheetDimensions(e.r + 1, e.c + 1);
    return { s, e, area };
}

export class SpreadsheetBudget {
    private sheets = 0;
    private cells = 0;
    private characters = 0;
    private merges = 0;
    private mergedCells = 0;
    private imageCount = 0;
    private imageSteps = 0;
    private expandedCells = 0;
    private expandedMetadataCharacters = 0;
    private metadataCosts = new WeakMap<object, number>();

    sheet(): void { checkCount(++this.sheets, SPREADSHEET_LIMITS.sheets, 'worksheets'); }
    image(anchor: unknown): void {
        checkCount(++this.imageCount, SPREADSHEET_LIMITS.images, 'images');
        this.imageSteps += assertImageAnchor(anchor);
        checkCount(this.imageSteps, SPREADSHEET_LIMITS.imageCoordinateSteps, 'image layout work');
    }
    images(items: Array<{ anchor?: unknown }> = []): void {
        if (!Array.isArray(items)) spreadsheetLimit('invalid worksheet images');
        for (const item of items) this.image(item?.anchor);
    }
    cell(text = ''): void {
        checkCount(++this.cells, SPREADSHEET_LIMITS.cells, 'cells');
        this.text(text);
    }
    text(text: string): void {
        this.textSize(text.length);
    }
    textSize(characters: number): void {
        checkCount(characters, SPREADSHEET_LIMITS.decodedCharacters, 'decoded characters');
        this.characters += characters;
        checkCount(this.characters, SPREADSHEET_LIMITS.decodedCharacters, 'decoded characters');
    }
    merge(ref: string): void {
        const range = spreadsheetRange(ref);
        checkCount(range.area, SPREADSHEET_LIMITS.rangeArea, 'merged range area');
        checkCount(++this.merges, SPREADSHEET_LIMITS.merges, 'merged ranges');
        this.mergedCells += range.area;
        checkCount(this.mergedCells, SPREADSHEET_LIMITS.mergedCells, 'merged cells');
    }
    expand(count: number, label: string): void {
        checkCount(count, SPREADSHEET_LIMITS.cells, label);
        this.expandedCells += count;
        checkCount(this.expandedCells, SPREADSHEET_LIMITS.cells, 'expanded metadata cells');
    }
    metadataSize(characters: number): void {
        checkCount(characters, SPREADSHEET_LIMITS.stateCharacters, 'metadata representation');
        this.expandedMetadataCharacters += characters;
        checkCount(this.expandedMetadataCharacters, SPREADSHEET_LIMITS.stateCharacters, 'expanded metadata characters');
    }
    metadata(value: unknown): void {
        // A style may be shared in the source yet serialized separately for
        // each cell. Charge every use, caching only the measurement itself.
        const measure = (item: unknown, depth: number): number => {
            if (depth > 64) return spreadsheetLimit('metadata complexity');
            if (typeof item === 'string') return item.length + 2;
            if (!item || typeof item !== 'object') return 16;
            const cached = this.metadataCosts.get(item);
            if (cached !== undefined) return cached;
            let characters = 2;
            for (const key of Object.keys(item)) {
                characters += key.length + 4 + measure(item[key], depth + 1);
                checkCount(characters, SPREADSHEET_LIMITS.stateCharacters, 'metadata representation');
            }
            this.metadataCosts.set(item, characters);
            return characters;
        };
        if (value) this.metadataSize(measure(value, 0));
    }
}

export function xmlAttribute(tag: string, name: string, sheetJsNames = false, decode = true): string | undefined {
    // Walk attributes rather than searching their contents: a quoted value
    // may itself contain text such as " ref='A1'".
    let cursor = /^<[^\s/>]+/.exec(tag)?.[0].length ?? 0;
    let result: string | undefined;
    const attribute = /([^\s=/>]+)\s*=\s*(["'])([\s\S]*?)\2/y;
    while (cursor < tag.length) {
        while (/\s/.test(tag[cursor] ?? '')) cursor += 1;
        if (tag[cursor] === '/' || tag[cursor] === '>') break;
        attribute.lastIndex = cursor;
        const match = attribute.exec(tag);
        if (!match) return spreadsheetLimit('invalid XML attribute');
        const attributeName = sheetJsNames
            ? (match[1].includes(':') ? match[1].split(':').at(-1)! : match[1].replace(/_.*/, '')).toLowerCase()
            : match[1];
        if (attributeName === name) {
            if (result !== undefined) spreadsheetLimit('duplicate XML attribute');
            result = match[3];
        }
        cursor = attribute.lastIndex;
    }
    if (result === undefined) return undefined;
    return decode ? decodeXmlText(result) : result;
}

function decodeXmlText(text: string): string {
    return text.replace(/&(?:#(x[0-9a-f]+|[0-9]+)|amp|lt|gt|quot|apos);/gi, (entity, value?: string) => {
        if (value === undefined) return ({ '&amp;': '&', '&lt;': '<', '&gt;': '>', '&quot;': '"', '&apos;': "'" })[entity] ?? entity;
        const point = value[0].toLowerCase() === 'x' ? parseInt(value.slice(1), 16) : Number(value);
        return point > 0 && point <= 0x10ffff ? String.fromCodePoint(point) : '\0';
    });
}

function inspectDefinedNameRange(item: string, budget: SpreadsheetBudget): void {
    if (!/[$](\w+)[$](\d+)(:[$](\w+)[$](\d+))?/.test(item.slice(item.lastIndexOf('!') + 1))) return;
    // Match the pinned ExcelJS col-cache lexer, which ignores leading '$' and
    // other punctuation. A stricter A1 regex here would miss its permissive
    // references; rejecting every formula name would break normal workbooks.
    const reference = /(?:(?:(?:'((?:[^']|'')*)')|([^'^ !]*))!)?(.*)/.exec(item)?.[3] ?? '';
    const address = (value: string): { row: number; column: number } | undefined => {
        let row = 0;
        let column = 0;
        let hasRow = false;
        let hasColumn = false;
        for (const char of value) {
            if (!hasRow && char >= 'A' && char <= 'Z') {
                hasColumn = true;
                column = column * 26 + char.charCodeAt(0) - 64;
            } else if (char >= '0' && char <= '9') {
                hasRow = true;
                row = row * 10 + Number(char);
            } else if (hasRow && hasColumn && char !== '$') break;
        }
        // ExcelJS extractRanges discards addresses whose column is invalid.
        if (!hasColumn || !hasRow || column > 16_384) return undefined;
        return { row, column };
    };
    const parts = reference.split(':', 2);
    const first = address(parts[0]);
    const last = address(parts[1] ?? parts[0]);
    if (!first || !last) return;
    assertSpreadsheetDimensions(Math.max(first.row, last.row), Math.max(first.column, last.column));
    budget.expand((Math.abs(last.row - first.row) + 1) * (Math.abs(last.column - first.column) + 1), 'defined-name cells');
}

// ExcelJS materializes each ordinary defined-name range in a CellMatrix.
export function inspectWorkbookSemantics(xml: string, budget: SpreadsheetBudget): void {
    budget.text(xml);
    if (/<!DOCTYPE|<!ENTITY/i.test(xml)) spreadsheetLimit('XML declarations are not supported');
    let definition: { start: number; name: string } | undefined;
    const valid = scanMarkup(xml, (start, end, closing) => {
        const tag = xml.slice(start, end + 1);
        const name = /^<\/?(?:[\w.-]+:)?([\w.-]+)(?=[\s/>])/.exec(tag)?.[1];
        if (name !== 'definedName') return;
        if (!closing) {
            if (definition) spreadsheetLimit('nested defined name');
            if (!/\/\s*>$/.test(tag)) definition = { start: end + 1, name: xmlAttribute(tag, 'name') ?? '' };
            return;
        }
        if (!definition) spreadsheetLimit('invalid defined name');
        // These two built-ins are converted to page setup, not cell matrices.
        if (definition.name !== '_xlnm.Print_Area' && definition.name !== '_xlnm.Print_Titles') {
            const raw = xml.slice(definition.start, start);
            let text = '';
            let cursor = 0;
            const markup = /<!\[CDATA\[([\s\S]*?)\]\]>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>/g;
            for (const match of raw.matchAll(markup)) {
                text += decodeXmlText(raw.slice(cursor, match.index));
                if (match[1] !== undefined) text += match[1];
                cursor = match.index! + match[0].length;
            }
            text += decodeXmlText(raw.slice(cursor));
            // Commas inside quoted worksheet names are not range separators.
            let quoted = false;
            let from = 0;
            for (let index = 0; index <= text.length; index++) {
                if (text[index] === "'") quoted = !quoted;
                if (index !== text.length && (text[index] !== ',' || quoted)) continue;
                const item = text.slice(from, index);
                from = index + 1;
                inspectDefinedNameRange(item, budget);
            }
        }
        definition = undefined;
    });
    if (!valid || definition) spreadsheetLimit('unterminated workbook markup');
}

// Inspect before ExcelJS expands merge ranges or constructs dense row arrays.
// Count local tag names conservatively, including prefixed/extension variants.
export function inspectWorksheetSemantics(xml: string, budget: SpreadsheetBudget): void {
    budget.sheet();
    budget.text(xml);
    if (/<!DOCTYPE|<!ENTITY/i.test(xml)) spreadsheetLimit('XML declarations are not supported');
    let rows = 0;
    let columns = 0;
    const valid = scanMarkup(xml, (start, end, closing) => {
        if (closing) return;
        const tag = xml.slice(start, end + 1);
        const name = /^<(?:[\w.-]+:)?([\w.-]+)(?=[\s/>])/.exec(tag)?.[1];
        if (name === 'c') {
            budget.cell();
            const address = xmlAttribute(tag, 'r');
            if (address) spreadsheetAddress(address);
        } else if (name === 'row') {
            checkCount(++rows, SPREADSHEET_LIMITS.rows, 'row records');
            const row = xmlAttribute(tag, 'r');
            if (row) checkCount(Number(row), SPREADSHEET_LIMITS.rows, 'row index');
        } else if (name === 'col') {
            checkCount(++columns, SPREADSHEET_LIMITS.columns, 'column records');
            const min = Number(xmlAttribute(tag, 'min'));
            const max = Number(xmlAttribute(tag, 'max'));
            checkCount(min, SPREADSHEET_LIMITS.columns, 'column index');
            checkCount(max, SPREADSHEET_LIMITS.columns, 'column index');
            if (min < 1 || max < min) spreadsheetLimit('invalid column range');
        } else if (name === 'mergeCell') {
            budget.merge(xmlAttribute(tag, 'ref') ?? '');
        } else if (name === 'dataValidation') {
            const refs = xmlAttribute(tag, 'sqref') ?? '';
            for (const match of refs.matchAll(/\S+/g)) {
                budget.expand(spreadsheetRange(match[0]).area, 'validation cells');
            }
        } else if (name === 'dimension') {
            const ref = xmlAttribute(tag, 'ref');
            if (ref) spreadsheetRange(ref);
        }
    });
    if (!valid) spreadsheetLimit('unterminated worksheet markup');
}

// Applies equally to fresh imports, normalized grid state, and recovery data.
// The bounded walk also covers styles, comments and images before JSON cloning.
export function assertSpreadsheetState(sheets: unknown[]): void {
    checkCount(sheets.length, SPREADSHEET_LIMITS.sheets, 'worksheets');
    assertSpreadsheetSerializationState(sheets);
    const budget = new SpreadsheetBudget();
    for (const sourceSheet of sheets) {
        if (!sourceSheet || typeof sourceSheet !== 'object' || Array.isArray(sourceSheet)) spreadsheetLimit('invalid worksheet state');
        const sheet = sourceSheet as BudgetSheet;
        budget.sheet();
        budget.images(sheet.images);
        const rows = sheet.rows ?? { len: 0 };
        assertSpreadsheetDimensions(rows.len ?? 0, sheet.cols?.len ?? 0);
        for (const column in sheet.cols ?? {}) {
            if (column !== 'len' && Object.prototype.hasOwnProperty.call(sheet.cols, column)) {
                if (!/^(0|[1-9][0-9]*)$/.test(column)) spreadsheetLimit('invalid column index');
                checkCount(Number(column) + 1, SPREADSHEET_LIMITS.columns, 'column index');
            }
        }
        for (const key in rows) {
            if (!Object.prototype.hasOwnProperty.call(rows, key) || key === 'len') continue;
            const row = rows[key];
            if (!/^(0|[1-9][0-9]*)$/.test(key)) spreadsheetLimit('invalid row index');
            checkCount(Number(key) + 1, SPREADSHEET_LIMITS.rows, 'row index');
            if (!row || typeof row !== 'object') continue;
            for (const column in row.cells ?? {}) {
                if (!Object.prototype.hasOwnProperty.call(row.cells, column)) continue;
                if (!/^(0|[1-9][0-9]*)$/.test(column)) spreadsheetLimit('invalid column index');
                checkCount(Number(column) + 1, SPREADSHEET_LIMITS.columns, 'column index');
                budget.cell(String(row.cells[column]?.text ?? ''));
                const styleIndex = row.cells[column]?.style;
                if (styleIndex != null) budget.metadata(sheet.styles?.[styleIndex]);
            }
        }
        for (const merge of sheet.merges ?? []) budget.merge(merge);
        for (const validation of sheet.validations ?? []) {
            for (const ref of validation.refs ?? []) {
                budget.expand(spreadsheetRange(ref).area, 'validation cells');
            }
        }
    }
}

function assertSpreadsheetSerializationState(sheets: unknown[]): void {
    let nodes = 0;
    let characters = 0;
    const ancestors = new Set<object>();
    const visit = (value: unknown, depth: number): void => {
        if (++nodes > SPREADSHEET_LIMITS.stateNodes || depth > 64) spreadsheetLimit('state complexity');
        if (typeof value === 'string') characters += value.length;
        if (characters > SPREADSHEET_LIMITS.stateCharacters) spreadsheetLimit('state characters');
        if (!value || typeof value !== 'object') return;
        if (ancestors.has(value)) spreadsheetLimit('cyclic state');
        const array = Array.isArray(value);
        // JSON emits null for every array hole, even though for..in does not
        // visit it. Charge those slots before any clone or semantic iteration.
        if (array) {
            nodes += value.length;
            if (nodes > SPREADSHEET_LIMITS.stateNodes) spreadsheetLimit('state array length');
        }
        ancestors.add(value);
        for (const key in value) {
            if (!Object.prototype.hasOwnProperty.call(value, key)) continue;
            if (array && /^(0|[1-9][0-9]*)$/.test(key) && Number(key) < value.length) nodes -= 1;
            characters += key.length;
            visit(value[key], depth + 1);
        }
        ancestors.delete(value);
    };
    visit(sheets, 0);
}
