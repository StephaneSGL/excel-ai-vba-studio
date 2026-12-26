import { SPREADSHEET_LIMITS, SpreadsheetBudget, assertSpreadsheetDimensions, spreadsheetLimit } from './spreadsheet_limits';

// Constant-memory delimiter detection on the first logical, nonempty row.
// Retain the existing tab, pipe, semicolon, comma preference.
function detectDelimiter(text: string): string {
    const delimiters = new Set<string>();
    let quoted = false;
    let fieldStart = true;
    let nonempty = false;
    for (let index = 0; index < text.length; index += 1) {
        const ch = text[index];
        if (quoted) {
            if (ch === '"') {
                if (text[index + 1] === '"') index += 1;
                else quoted = false;
            }
            continue;
        }
        if (ch === '"' && fieldStart) { quoted = true; nonempty = true; continue; }
        if (ch === '\r' || ch === '\n') {
            if (nonempty) break;
            continue;
        }
        if ('\t|;,'.includes(ch)) { delimiters.add(ch); fieldStart = true; }
        else fieldStart = false;
        nonempty = true;
    }
    return ['\t', '|', ';', ','].find(ch => delimiters.has(ch)) ?? ',';
}

export function parseBoundedDelimited(
    text: string,
    onRow: (row: string[], index: number) => void,
): { delimiter: string; rowCount: number; columnCount: number } {
    if (text.length > SPREADSHEET_LIMITS.decodedCharacters) spreadsheetLimit('decoded characters');
    const delimiter = detectDelimiter(text);
    const budget = new SpreadsheetBudget();
    let row: string[] = [];
    let rowCount = 0;
    let columnCount = 0;
    let index = 0;
    let leading = true;
    const emitRow = (): void => {
        assertSpreadsheetDimensions(rowCount + 1, row.length);
        columnCount = Math.max(columnCount, row.length);
        onRow(row, rowCount++);
        row = [];
    };
    while (index < text.length) {
        // Preserve leading blank lines, and retain the previous parser's
        // treatment of subsequent completely empty lines as separators.
        if (row.length === 0 && (text[index] === '\r' || text[index] === '\n')) {
            if (leading) emitRow();
            if (text[index++] === '\r' && text[index] === '\n') index += 1;
            continue;
        }
        leading = false;
        if (row.length >= SPREADSHEET_LIMITS.columns) spreadsheetLimit('columns');
        let value: string;
        if (text[index] === '"') {
            const start = ++index;
            let end = index;
            let closed = false;
            while (index < text.length) {
                if (text[index] !== '"') { index += 1; continue; }
                if (text[index + 1] === '"') {
                    index += 2;
                } else {
                    end = index;
                    index += 1;
                    closed = true;
                    break;
                }
            }
            if (!closed) throw new Error('Delimited text contains an unterminated quoted field.');
            value = text.slice(start, end).replace(/""/g, '"');
            if (index < text.length && text[index] !== delimiter && text[index] !== '\r' && text[index] !== '\n') {
                throw new Error('Delimited text contains unexpected characters after a quoted field.');
            }
        } else {
            const start = index;
            while (index < text.length && text[index] !== delimiter && text[index] !== '\r' && text[index] !== '\n') index += 1;
            value = text.slice(start, index);
        }
        budget.cell(value);
        row.push(value);
        if (text[index] === delimiter) {
            index += 1;
            if (index === text.length) {
                if (row.length >= SPREADSHEET_LIMITS.columns) spreadsheetLimit('columns');
                budget.cell();
                row.push('');
                emitRow();
            }
        } else {
            emitRow();
            if (text[index++] === '\r' && text[index] === '\n') index += 1;
        }
    }
    return { delimiter, rowCount, columnCount };
}
