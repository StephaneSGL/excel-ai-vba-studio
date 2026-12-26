import type { SheetData } from './x-spreadsheet/index';
import { scanMarkup } from './ooxml_namespace';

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
    const parts = ref.split(':');
    if (parts.length > 2) return spreadsheetLimit('invalid cell range');
    const s = spreadsheetAddress(parts[0]);
    const e = spreadsheetAddress(parts[1] ?? parts[0]);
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

    sheet(): void { checkCount(++this.sheets, SPREADSHEET_LIMITS.sheets, 'worksheets'); }
    cell(text = ''): void {
        checkCount(++this.cells, SPREADSHEET_LIMITS.cells, 'cells');
        this.text(text);
    }
    text(text: string): void {
        this.characters += text.length;
        checkCount(this.characters, SPREADSHEET_LIMITS.decodedCharacters, 'decoded characters');
    }
    merge(ref: string): void {
        const range = spreadsheetRange(ref);
        checkCount(range.area, SPREADSHEET_LIMITS.rangeArea, 'merged range area');
        checkCount(++this.merges, SPREADSHEET_LIMITS.merges, 'merged ranges');
        this.mergedCells += range.area;
        checkCount(this.mergedCells, SPREADSHEET_LIMITS.mergedCells, 'merged cells');
    }
}

function xmlAttribute(tag: string, name: string): string | undefined {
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
        if (match[1] === name) {
            if (result !== undefined) spreadsheetLimit('duplicate XML attribute');
            result = match[3];
        }
        cursor = attribute.lastIndex;
    }
    if (result === undefined) return undefined;
    return result.replace(/&#(x[0-9a-f]+|[0-9]+);/gi, (_, value: string) => {
        const point = value[0].toLowerCase() === 'x' ? parseInt(value.slice(1), 16) : Number(value);
        return point > 0 && point <= 0x10ffff ? String.fromCodePoint(point) : '\0';
    });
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
        } else if (name === 'dimension') {
            const ref = xmlAttribute(tag, 'ref');
            if (ref) spreadsheetRange(ref);
        }
    });
    if (!valid) spreadsheetLimit('unterminated worksheet markup');
}

// Applies equally to fresh imports, normalized grid state, and recovery data.
// The bounded walk also covers styles, comments and images before JSON cloning.
export function assertSpreadsheetState(sheets: SheetData[]): void {
    checkCount(sheets.length, SPREADSHEET_LIMITS.sheets, 'worksheets');
    const budget = new SpreadsheetBudget();
    for (const sheet of sheets) {
        budget.sheet();
        const rows = sheet.rows ?? { len: 0 };
        assertSpreadsheetDimensions(rows.len ?? 0, sheet.cols?.len ?? 0);
        for (const column in sheet.cols ?? {}) {
            if (column !== 'len' && Object.prototype.hasOwnProperty.call(sheet.cols, column)) {
                checkCount(Number(column) + 1, SPREADSHEET_LIMITS.columns, 'column index');
            }
        }
        for (const key in rows) {
            if (!Object.prototype.hasOwnProperty.call(rows, key) || key === 'len') continue;
            const row = rows[key];
            checkCount(Number(key) + 1, SPREADSHEET_LIMITS.rows, 'row index');
            if (!row || typeof row !== 'object') continue;
            for (const column in row.cells ?? {}) {
                if (!Object.prototype.hasOwnProperty.call(row.cells, column)) continue;
                checkCount(Number(column) + 1, SPREADSHEET_LIMITS.columns, 'column index');
                budget.cell(String(row.cells[column]?.text ?? ''));
            }
        }
        for (const merge of sheet.merges ?? []) budget.merge(merge);
    }
    let nodes = 0;
    let characters = 0;
    const ancestors = new Set<object>();
    const visit = (value: unknown, depth: number): void => {
        if (++nodes > SPREADSHEET_LIMITS.stateNodes || depth > 64) spreadsheetLimit('state complexity');
        if (typeof value === 'string') characters += value.length;
        if (characters > SPREADSHEET_LIMITS.stateCharacters) spreadsheetLimit('state characters');
        if (!value || typeof value !== 'object') return;
        if (ancestors.has(value)) spreadsheetLimit('cyclic state');
        ancestors.add(value);
        for (const key in value) {
            if (!Object.prototype.hasOwnProperty.call(value, key)) continue;
            characters += key.length;
            visit(value[key], depth + 1);
        }
        ancestors.delete(value);
    };
    visit(sheets, 0);
}
