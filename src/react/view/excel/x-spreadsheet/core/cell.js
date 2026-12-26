import { spreadsheetAddress, spreadsheetRange } from '../../spreadsheet_limits';

// This is a preview of the menu's small formula subset. All nested expressions
// and referenced cells share one budget for the entire preview.
const MAX_LENGTH = 8192;
const MAX_DEPTH = 32;
const MAX_TEXT = 65536;
const precedence = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '+': 2, '-': 2, '*': 3, '/': 3 };

function requirePreview(condition) {
  if (!condition) throw new Error('Unsupported formula preview');
}

export function cachedFormulaResult(cell) {
  if (cell?.formulaSource !== undefined && cell.formulaSource !== cell.text) return undefined;
  return cell?.formulaResult;
}

function tokenize(text, budget) {
  requirePreview(text.length <= MAX_LENGTH);
  // Sticky matching advances by one complete token or rejects the formula.
  const next = /\s+|"(?:[^"]|"")*"|\$?[a-z]+\$?\d*|(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?|<=|>=|<>|[(),:+*/=<>-]/iy;
  const tokens = [];
  next.lastIndex = 1;
  while (next.lastIndex < text.length) {
    const match = next.exec(text);
    requirePreview(match);
    if (!/^\s/.test(match[0])) {
      requirePreview(--budget.tokens >= 0);
      tokens.push(match[0]);
    }
  }
  return tokens;
}

function finite(value) {
  const number = Number(value);
  requirePreview(Number.isFinite(number));
  return number;
}

function binary(op, left, right) {
  const a = finite(left);
  const b = finite(right);
  switch (op) {
    case '+': return finite(a + b);
    case '-': return finite(a - b);
    case '*': return finite(a * b);
    case '/': return finite(a / b);
    case '=': return a === b;
    case '<>': return a !== b;
    case '<': return a < b;
    case '>': return a > b;
    case '<=': return a <= b;
    case '>=': return a >= b;
    default: throw new Error('Unsupported operator');
  }
}

function preview(cell, budget, depth) {
  requirePreview(depth <= MAX_DEPTH);
  const text = cell && typeof cell === 'object' ? cell.text ?? '' : cell ?? '';
  if (typeof text !== 'string' || !text.startsWith('=') || cell?.sourceScalar?.text === text) return text;
  const cached = cachedFormulaResult(cell);
  if (cached !== undefined) return cached;
  if (budget.paused) return text;
  const tokens = tokenize(text, budget);
  let index = 0;
  function accept(token) {
    if (tokens[index] !== token) return false;
    index += 1;
    return true;
  }

  function reference(c, r, level) {
    const key = r + ':' + c;
    requirePreview(level <= MAX_DEPTH && !budget.active.has(key)
      && --budget.references >= 0 && --budget.operations >= 0);
    budget.active.add(key);
    const value = preview(budget.getCell(c, r), budget, level);
    budget.active.delete(key);
    if (typeof value === 'string') {
      budget.characters -= value.length;
      requirePreview(budget.characters >= 0);
    }
    return value;
  }

  function call(name, level) {
    requirePreview(level <= MAX_DEPTH && Object.hasOwn(budget.formulas, name));
    let count = 0;
    let result;
    const branches = [];
    function add(value) {
      requirePreview(--budget.operations >= 0);
      count += 1;
      switch (name) {
        case 'AVERAGE':
        case 'SUM': result = finite((result ?? 0) + finite(value)); break;
        case 'MIN': result = Math.min(result ?? Infinity, finite(value)); break;
        case 'MAX': result = Math.max(result ?? -Infinity, finite(value)); break;
        case 'AND': result = (result ?? true) && Boolean(value); break;
        case 'OR': result = (result ?? false) || Boolean(value); break;
        case 'CONCAT':
          result = (result ?? '') + String(value);
          requirePreview(result.length <= MAX_TEXT);
          break;
        case 'IF':
          requirePreview(count <= 3);
          branches.push(value);
          break;
        default: throw new Error('Unsupported function');
      }
    }

    do {
      if (tokens[index + 1] === ':') {
        requirePreview(name !== 'IF');
        const { s, e, area } = spreadsheetRange(tokens[index] + ':' + tokens[index + 2]);
        requirePreview(area <= budget.references && 2 * area <= budget.operations);
        index += 3;
        // Reduce ranges in place. Never expand them into addresses or arguments.
        for (let r = s.r; r <= e.r; r += 1) {
          for (let c = s.c; c <= e.c; c += 1) add(reference(c, r, level + 1));
        }
      } else {
        add(expression(level));
      }
    } while (accept(','));
    requirePreview(accept(')'));
    if (name === 'IF') {
      requirePreview(count === 3);
      return budget.formulas.IF.render(branches);
    }
    return name === 'AVERAGE' ? result / count : result;
  }

  function expression(level, minimum = 1) {
    requirePreview(level <= MAX_DEPTH && --budget.operations >= 0);
    const token = tokens[index++];
    requirePreview(token);
    let value;
    if (token === '(') {
      value = expression(level + 1);
      requirePreview(accept(')'));
    } else if (token === '-' || token === '+') {
      value = finite(expression(level + 1, 4)) * (token === '-' ? -1 : 1);
    } else if (token.startsWith('"')) {
      value = token.slice(1, -1).replace(/""/g, '"');
    } else if (/^[\d.]/.test(token)) {
      value = finite(token);
    } else if (accept('(')) {
      value = call(token.toUpperCase(), level + 1);
    } else {
      const { c, r } = spreadsheetAddress(token);
      value = reference(c, r, level + 1);
    }
    while (precedence[tokens[index]] >= minimum) {
      const operator = tokens[index++];
      value = binary(operator, value, expression(level + 1, precedence[operator] + 1));
    }
    return value;
  }

  const value = expression(depth);
  requirePreview(index === tokens.length);
  return value;
}

function render(cell, formulas, getCell, paused = false) {
  try {
    return preview(cell, {
      formulas, getCell, paused, active: new Set(),
      references: 1024, tokens: 512, operations: 4096, characters: MAX_TEXT,
    }, 0);
  } catch {
    // Excel remains authoritative for malformed, unsupported or costly input.
    return cell && typeof cell === 'object' ? cell.text ?? '' : cell ?? '';
  }
}

export default { render };
