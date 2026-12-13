export interface ParsedFormula {
  valid: boolean;
  dependencies: string[];
  error?: string;
  evaluate: (row: Record<string, string | number>) => number;
}

type Token =
  | { type: 'number'; value: number }
  | { type: 'col'; value: string }
  | { type: 'ident'; value: string }
  | { type: 'op'; value: string }
  | { type: 'paren'; value: '(' | ')' }
  | { type: 'comma' };

function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const s = expr.trim();
  const start = s.startsWith('=') ? 1 : 0;
  i = start;

  while (i < s.length) {
    const ch = s[i];
    if (/\s/.test(ch)) {
      i++;
      continue;
    }
    if (ch === '[') {
      let depth = 1;
      let j = i + 1;
      while (j < s.length && depth > 0) {
        if (s[j] === '[') depth++;
        else if (s[j] === ']') depth--;
        if (depth > 0) j++;
      }
      if (depth !== 0) {
        throw new Error('Unclosed column reference "["');
      }
      const colName = s.slice(i + 1, j).trim();
      if (!colName) {
        throw new Error('Empty column reference "[]"');
      }
      tokens.push({ type: 'col', value: colName });
      i = j + 1;
      continue;
    }
    if (/[0-9.]/.test(ch)) {
      let numStr = '';
      let dots = 0;
      while (i < s.length && /[0-9.]/.test(s[i])) {
        if (s[i] === '.') dots++;
        if (dots > 1) throw new Error(`Invalid number literal near "${numStr}"`);
        numStr += s[i++];
      }
      const num = Number(numStr);
      if (Number.isNaN(num)) throw new Error(`Invalid number "${numStr}"`);
      tokens.push({ type: 'number', value: num });
      continue;
    }
    if (/[a-zA-Z_]/.test(ch)) {
      let ident = '';
      while (i < s.length && /[a-zA-Z0-9_]/.test(s[i])) {
        ident += s[i++];
      }
      tokens.push({ type: 'ident', value: ident.toUpperCase() });
      continue;
    }
    if (ch === '(' || ch === ')') {
      tokens.push({ type: 'paren', value: ch });
      i++;
      continue;
    }
    if (ch === ',') {
      tokens.push({ type: 'comma' });
      i++;
      continue;
    }
    const twoChar = s.slice(i, i + 2);
    if (['>=', '<=', '<>', '!='].includes(twoChar)) {
      tokens.push({ type: 'op', value: twoChar });
      i += 2;
      continue;
    }
    if ('+-*/><='.includes(ch)) {
      tokens.push({ type: 'op', value: ch });
      i++;
      continue;
    }
    throw new Error(`Unexpected character "${ch}"`);
  }
  return tokens;
}

type AstNode =
  | { kind: 'num'; val: number }
  | { kind: 'col'; name: string }
  | { kind: 'unary'; op: string; arg: AstNode }
  | { kind: 'bin'; op: string; left: AstNode; right: AstNode }
  | { kind: 'call'; fn: string; args: AstNode[] };

const SUPPORTED_FNS = new Set(['IF', 'ABS', 'ROUND', 'MIN', 'MAX', 'COALESCE', 'SAFE_DIV']);

function parseTokens(tokens: Token[]): { ast: AstNode; dependencies: string[] } {
  let pos = 0;
  const deps = new Set<string>();

  const peek = () => tokens[pos];
  const consume = () => tokens[pos++];

  function parseComparison(): AstNode {
    let left = parseAddSub();
    while (peek()?.type === 'op' && ['>', '<', '>=', '<=', '=', '<>', '!='].includes((peek() as { type: 'op'; value: string }).value)) {
      const op = (consume() as { type: 'op'; value: string }).value;
      const right = parseAddSub();
      left = { kind: 'bin', op, left, right };
    }
    return left;
  }

  function parseAddSub(): AstNode {
    let left = parseMulDiv();
    while (peek()?.type === 'op' && ['+', '-'].includes((peek() as { type: 'op'; value: string }).value)) {
      const op = (consume() as { type: 'op'; value: string }).value;
      const right = parseMulDiv();
      left = { kind: 'bin', op, left, right };
    }
    return left;
  }

  function parseMulDiv(): AstNode {
    let left = parseUnary();
    while (peek()?.type === 'op' && ['*', '/'].includes((peek() as { type: 'op'; value: string }).value)) {
      const op = (consume() as { type: 'op'; value: string }).value;
      const right = parseUnary();
      left = { kind: 'bin', op, left, right };
    }
    return left;
  }

  function parseUnary(): AstNode {
    const t = peek();
    if (t?.type === 'op' && (t.value === '-' || t.value === '+')) {
      consume();
      return { kind: 'unary', op: t.value, arg: parseUnary() };
    }
    return parsePrimary();
  }

  function parsePrimary(): AstNode {
    const t = peek();
    if (!t) throw new Error('Unexpected end of formula');
    if (t.type === 'number') {
      consume();
      return { kind: 'num', val: t.value };
    }
    if (t.type === 'col') {
      consume();
      deps.add(t.value);
      return { kind: 'col', name: t.value };
    }
    if (t.type === 'ident') {
      consume();
      if (!SUPPORTED_FNS.has(t.value)) {
        throw new Error(`Unsupported function "${t.value}". Supported: ${Array.from(SUPPORTED_FNS).join(', ')}`);
      }
      const next = peek();
      if (next?.type !== 'paren' || next.value !== '(') {
        throw new Error(`Expected "(" after function "${t.value}"`);
      }
      consume();
      const args: AstNode[] = [];
      if (!(peek()?.type === 'paren' && (peek() as { type: 'paren'; value: string }).value === ')')) {
        args.push(parseComparison());
        while (peek()?.type === 'comma') {
          consume();
          args.push(parseComparison());
        }
      }
      const close = peek();
      if (close?.type !== 'paren' || close.value !== ')') {
        throw new Error(`Missing ")" in call to ${t.value}`);
      }
      consume();
      return { kind: 'call', fn: t.value, args };
    }
    if (t.type === 'paren' && t.value === '(') {
      consume();
      const inner = parseComparison();
      const close = peek();
      if (close?.type !== 'paren' || close.value !== ')') {
        throw new Error('Missing closing parenthesis ")"');
      }
      consume();
      return inner;
    }
    throw new Error('Unexpected token in expression');
  }

  if (tokens.length === 0) {
    throw new Error('Formula expression cannot be empty');
  }
  const ast = parseComparison();
  if (pos < tokens.length) {
    throw new Error('Unexpected trailing syntax in formula');
  }
  return { ast, dependencies: Array.from(deps) };
}

function readColValue(row: Record<string, string | number>, colName: string): number {
  let raw = row[colName];
  if (raw === undefined) raw = row[`[${colName}]`];
  if (raw === undefined && colName.startsWith('[') && colName.endsWith(']')) {
    raw = row[colName.slice(1, -1)];
  }
  if (raw === undefined) return 0;
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : 0;
  const n = Number(String(raw).replace(/[₹$,%\s]/g, ''));
  return Number.isFinite(n) ? n : 0;
}

function evalAst(node: AstNode, row: Record<string, string | number>): number {
  switch (node.kind) {
    case 'num':
      return node.val;
    case 'col':
      return readColValue(row, node.name);
    case 'unary': {
      const v = evalAst(node.arg, row);
      return node.op === '-' ? -v : v;
    }
    case 'bin': {
      const l = evalAst(node.left, row);
      const r = evalAst(node.right, row);
      switch (node.op) {
        case '+':
          return l + r;
        case '-':
          return l - r;
        case '*':
          return l * r;
        case '/':
          return r === 0 ? 0 : l / r;
        case '>':
          return l > r ? 1 : 0;
        case '<':
          return l < r ? 1 : 0;
        case '>=':
          return l >= r ? 1 : 0;
        case '<=':
          return l <= r ? 1 : 0;
        case '=':
          return l === r ? 1 : 0;
        case '<>':
        case '!=':
          return l !== r ? 1 : 0;
        default:
          return 0;
      }
    }
    case 'call': {
      const vals = node.args.map((a) => evalAst(a, row));
      switch (node.fn) {
        case 'IF':
          return vals[0] ? (vals[1] ?? 0) : (vals[2] ?? 0);
        case 'ABS':
          return Math.abs(vals[0] ?? 0);
        case 'ROUND': {
          const digits = Math.max(0, Math.min(6, Math.round(vals[1] ?? 2)));
          const factor = 10 ** digits;
          return Math.round((vals[0] ?? 0) * factor) / factor;
        }
        case 'MIN':
          return vals.length ? Math.min(...vals) : 0;
        case 'MAX':
          return vals.length ? Math.max(...vals) : 0;
        case 'COALESCE':
          return vals.find((v) => Number.isFinite(v) && v !== 0) ?? 0;
        case 'SAFE_DIV': {
          const num = vals[0] ?? 0;
          const den = vals[1] ?? 0;
          return den === 0 ? (vals[2] ?? 0) : num / den;
        }
        default:
          return 0;
      }
    }
  }
}

export function compileFormula(expression: string, availableColumns?: Set<string>): ParsedFormula {
  try {
    const tokens = tokenize(expression);
    const { ast, dependencies } = parseTokens(tokens);
    if (availableColumns) {
      const missing = dependencies.filter((d) => {
        if (availableColumns.has(d)) return false;
        if (availableColumns.has(`[${d}]`)) return false;
        if (d.startsWith('[') && d.endsWith(']') && availableColumns.has(d.slice(1, -1))) return false;
        return true;
      });
      if (missing.length > 0) {
        return {
          valid: false,
          dependencies,
          error: `Unknown column(s): ${missing.map((m) => `[${m}]`).join(', ')}`,
          evaluate: () => 0,
        };
      }
    }
    return {
      valid: true,
      dependencies,
      evaluate: (row) => evalAst(ast, row),
    };
  } catch (err) {
    return {
      valid: false,
      dependencies: [],
      error: err instanceof Error ? err.message : 'Invalid formula syntax',
      evaluate: () => 0,
    };
  }
}
