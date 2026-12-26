/** Excel / WPS clipboard TSV: tab-separated, quoted fields may contain newlines. */
import { SPREADSHEET_LIMITS } from '../../spreadsheet_limits';

const MAX_TEXT_CLIPBOARD_CHARACTERS = 4 * 1024 * 1024;

// CSV, TSV and clipboard consumers infer formulas even in quoted fields.
// Only typed workbook output can opt into writing an executable formula.
export function typelessCellText(cell) {
  const text = cell && typeof cell === 'object' ? cell.text : cell;
  const scalar = cell?.sourceScalar;
  if (scalar?.kind === 'number' && scalar.text === text && Number.isFinite(scalar.value)) {
    return String(scalar.value);
  }
  if (Number.isFinite(text)) return String(text);
  const value = String(text ?? '');
  return /^[\s\p{Cc}\p{Cf}]*[=+\-@]/u.test(value) ? "'" + value : value;
}

function needsTsvQuoting(text) {
  return /[\t\r\n"]/.test(text);
}

function escapeTsvField(value) {
  const text = typelessCellText(value);
  if (!needsTsvQuoting(text)) return text;
  return `"${text.replace(/"/g, '""')}"`;
}

export function formatTsvRows(rows) {
  const lines = [];
  for (let i = 0; i < rows.length; i += 1) {
    const row = rows[i];
    const cells = [];
    for (let j = 0; j < row.length; j += 1) {
      cells.push(escapeTsvField(row[j]));
    }
    lines.push(cells.join('\t'));
  }
  return lines.join('\n');
}

// Count fields, including empty ones, before allocating rows or decoding text.
// Quoted tabs and line breaks stay inside their field, and CRLF is one break.
function fitsTsvBudget(text, startRow, startColumn) {
  if (typeof text !== 'string' || text.length > MAX_TEXT_CLIPBOARD_CHARACTERS
    || !Number.isSafeInteger(startRow) || startRow < 0 || startRow >= SPREADSHEET_LIMITS.rows
    || !Number.isSafeInteger(startColumn) || startColumn < 0 || startColumn >= SPREADSHEET_LIMITS.columns) return false;
  let quoted = false;
  let row = startRow;
  let column = startColumn;
  let fields = 1;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (ch === '"') {
      if (quoted && text[i + 1] === '"') i += 1;
      else quoted = !quoted;
    } else if (!quoted && ch === '\t') {
      column += 1;
      fields += 1;
      if (column >= SPREADSHEET_LIMITS.columns) return false;
    } else if (!quoted && (ch === '\r' || ch === '\n')) {
      if (ch === '\r' && text[i + 1] === '\n') i += 1;
      if (i + 1 === text.length) break;
      row += 1;
      column = startColumn;
      fields += 1;
      if (row >= SPREADSHEET_LIMITS.rows) return false;
    }
    if (fields > SPREADSHEET_LIMITS.cells) return false;
  }
  return true;
}

export function parseTsvRows(text, startRow = 0, startColumn = 0) {
  if (!text) return [];
  if (!fitsTsvBudget(text, startRow, startColumn)) return null;

  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;
  let i = 0;

  while (i < text.length) {
    const ch = text[i];

    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i += 1;
        continue;
      }
      const start = i;
      while (i < text.length && text[i] !== '"') i += 1;
      field += text.slice(start, i);
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
      i += 1;
      continue;
    }

    if (ch === '\t') {
      row.push(field);
      field = '';
      i += 1;
      continue;
    }

    if (ch === '\r') {
      i += 1;
      if (text[i] === '\n') i += 1;
      row.push(field);
      if (row.length > 1 || row[0] !== '' || rows.length > 0) {
        rows.push(row);
      }
      row = [];
      field = '';
      continue;
    }

    if (ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      i += 1;
      continue;
    }

    const start = i;
    while (i < text.length && !'"\t\r\n'.includes(text[i])) i += 1;
    field += text.slice(start, i);
  }

  if (inQuotes) {
    row.push(field);
    rows.push(row);
  } else if (field !== '' || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  if (rows.length > 0) {
    const last = rows[rows.length - 1];
    if (last.length === 1 && last[0] === '' && text.endsWith('\n')) {
      rows.pop();
    }
  }

  return rows;
}
