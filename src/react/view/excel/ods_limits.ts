import { scanMarkup } from './ooxml_namespace';
import { SpreadsheetBudget, SPREADSHEET_LIMITS, assertSpreadsheetDimensions, spreadsheetLimit, xmlAttribute } from './spreadsheet_limits';

export class OdsSemanticBudget {
    private readonly budget = new SpreadsheetBudget();
    private readonly formats = new Map<string, number>();
    private readonly styles = new Map<string, string>();

    inspect(xml: string): void {
        this.budget.text(xml);
        // SheetJS removes comments before tokenizing, even inside malformed
        // names. Its regex tokenizer also interprets tags inside CDATA/PI;
        // refuse those ambiguous constructs instead of overlooking them.
        xml = xml.replace(/<!--[\s\S]*?-->/g, '').replace(/^\s*<\?xml[^<>]*\?>/, '');
        if (/<!|<\?/i.test(xml)) spreadsheetLimit('unsupported ODS XML declaration');
        let inTable = false;
        let inRow = false;
        let nextRow = 0;
        let row = 0;
        let rowRepeat = 1;
        let column = 0;
        let arrayFormulas = 0;
        let arrayFormulaChecks = 0;
        let cell: { start: number; copies: number; spaces: number; format: number } | undefined;
        let format: { start: number; name: string; extra: number } | undefined;
        // SheetJS keeps entity spelling in names/style references. Preserve
        // that identity so two distinct names cannot collapse in the budget.
        const attr = (tag: string, name: string) => xmlAttribute(tag, name, true, false);
        const count = (tag: string, name: string, fallback = 1, allowZero = false): number => {
            const raw = attr(tag, name);
            if (raw === undefined) return fallback;
            if (!/^\+?[0-9]+$/.test(raw)) spreadsheetLimit(`invalid ODS ${name}`);
            const value = Number(raw);
            if (!Number.isSafeInteger(value) || value < (allowZero ? 0 : 1)) spreadsheetLimit(`invalid ODS ${name}`);
            return value;
        };
        const add = (left: number, right: number): number => {
            const value = left + right;
            if (!Number.isSafeInteger(value)) spreadsheetLimit('ODS coordinates');
            return value;
        };
        const formatTags = new Set(['number-style', 'currency-style', 'percentage-style', 'date-style', 'time-style', 'text-style', 'boolean-style']);
        const valid = scanMarkup(xml, (start, end, closing) => {
            const tag = xml.slice(start, end + 1);
            if (tag.slice(1).includes('<')) spreadsheetLimit('invalid ODS markup');
            const qualified = /^<\/?([^\s/>]+)/.exec(tag)?.[1] ?? '';
            // The pinned SheetJS parser recognizes local names and discards
            // underscore suffixes, including the older UOS aliases below.
            const name = qualified.split(':').at(-1)!.replace(/_.*/, '');
            const selfClosing = /\/\s*>$/.test(tag);
            if (formatTags.has(name)) {
                if (closing) {
                    if (!format) spreadsheetLimit('invalid ODS number format');
                    const length = (end + 1 - format.start) * 2 + format.extra;
                    this.budget.textSize(length);
                    this.formats.set(format.name, length);
                    format = undefined;
                } else if (!selfClosing) {
                    if (format) spreadsheetLimit('nested ODS number format');
                    format = { start, name: attr(tag, 'name') ?? '', extra: 0 };
                }
            }
            if (!closing) {
                let digits = 0;
                for (const key of ['decimal-places', 'min-decimal-places', 'min-integer-digits', 'min-exponent-digits', 'min-numerator-digits', 'min-denominator-digits']) {
                    digits = add(digits, count(tag, key, 0, true));
                }
                // Numeric format constructors can use a count more than once.
                if (digits) this.budget.textSize(digits * 2);
                if (format) {
                    format.extra = add(format.extra, digits * 2);
                    if (format.extra > SPREADSHEET_LIMITS.decodedCharacters) spreadsheetLimit('ODS number format expansion');
                }
                if (name === 'map') {
                    const mapped = (this.formats.get(attr(tag, 'apply-style-name') ?? '') ?? 9) + 1;
                    this.budget.textSize(mapped);
                    if (format) format.extra = add(format.extra, mapped);
                }
                if (name === 'style' && attr(tag, 'data-style-name')) this.styles.set(attr(tag, 'name') ?? '', attr(tag, 'data-style-name')!);
                if (name === 's') {
                    const spaces = count(tag, 'c');
                    this.budget.textSize(spaces);
                    if (cell) cell.spaces = add(cell.spaces, spaces);
                }
            }
            if (name === 'table' || name === '工作表') {
                if (closing) {
                    if (!inTable || inRow || cell) spreadsheetLimit('invalid ODS worksheet structure');
                    inTable = false;
                }
                else if (!selfClosing) {
                    if (inTable) spreadsheetLimit('nested ODS worksheet');
                    this.budget.sheet(); inTable = true; nextRow = 0; arrayFormulas = 0;
                }
            } else if (name === 'table-row' || name === '行') {
                if (!inTable) spreadsheetLimit('ODS row outside worksheet');
                if (closing) {
                    if (!inRow || cell) spreadsheetLimit('invalid ODS row structure');
                    inRow = false; return;
                }
                if (inRow) spreadsheetLimit('nested ODS row');
                row = attr(tag, '行号') === undefined ? nextRow : count(tag, '行号') - 1;
                rowRepeat = count(tag, 'number-rows-repeated');
                nextRow = add(row, rowRepeat);
                column = 0;
                inRow = !selfClosing;
            } else if (name === 'covered-table-cell') {
                if (!inTable || !inRow) spreadsheetLimit('ODS cell outside row');
                if (!closing) column = add(column, count(tag, 'number-columns-repeated'));
            } else if (name === 'table-cell' || name === '数据') {
                if (!inTable || !inRow) spreadsheetLimit('ODS cell outside row');
                if (closing) {
                    if (!cell) spreadsheetLimit('invalid ODS cell structure');
                    this.budget.textSize((end + 1 - cell.start + cell.spaces + cell.format) * cell.copies);
                    cell = undefined;
                    return;
                }
                if (cell) spreadsheetLimit('nested ODS cell');
                const repeated = count(tag, 'number-columns-repeated');
                const endColumn = add(column, repeated);
                // LibreOffice commonly emits enormous trailing EMPTY repeat
                // runs. They advance coordinates without allocating cells.
                const materializes = !selfClosing || (attr(tag, 'value-type') ?? attr(tag, '数据类型')) === 'string';
                if (materializes) {
                    assertSpreadsheetDimensions(nextRow, endColumn);
                    const copies = rowRepeat * repeated;
                    this.budget.expand(copies, 'ODS repeated cells');
                    const matrixRows = count(tag, 'number-matrix-rows-spanned');
                    const matrixColumns = count(tag, 'number-matrix-columns-spanned');
                    assertSpreadsheetDimensions(add(row, matrixRows), add(column, matrixColumns));
                    if (attr(tag, 'number-matrix-rows-spanned') && attr(tag, 'number-matrix-columns-spanned')) arrayFormulas++;
                    if (!attr(tag, 'formula')) {
                        arrayFormulaChecks += arrayFormulas * copies;
                        if (arrayFormulaChecks > SPREADSHEET_LIMITS.stateNodes) spreadsheetLimit('ODS array-formula lookup work');
                    }
                    const style = this.styles.get(attr(tag, 'style-name') ?? '');
                    const formatCost = style ? this.formats.get(style) ?? 0 : 0;
                    if (selfClosing) this.budget.textSize((tag.length + formatCost) * copies);
                    else cell = { start, copies, spaces: 0, format: formatCost };
                    const spanRows = count(tag, 'number-rows-spanned');
                    const spanColumns = count(tag, 'number-columns-spanned');
                    assertSpreadsheetDimensions(add(row, spanRows), add(column, spanColumns));
                    this.budget.expand((spanRows * spanColumns - 1) * copies, 'ODS spanned cells');
                }
                column = endColumn;
            }
        });
        if (!valid || cell || format || inTable || inRow) spreadsheetLimit('unterminated ODS markup');
    }
}
