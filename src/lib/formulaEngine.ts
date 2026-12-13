export interface ClientFormulaResult {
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

type AstNode =
  | { kind: 'num'; val: number }
  | { kind: 'col'; name: string }
  | { kind: 'unary'; op: string; arg: AstNode }
  | { kind: 'bin'; op: string; left: AstNode; right: AstNode }
  | { kind: 'call'; fn: string; args: AstNode[] };

export const FORMULA_FUNCTIONS = [
  { name: 'IF', signature: 'IF(condition, trueVal, falseVal)', desc: 'Conditional branch evaluation' },
  { name: 'SAFE_DIV', signature: 'SAFE_DIV(numerator, denominator, fallback)', desc: 'Zero-safe division' },
  { name: 'ROUND', signature: 'ROUND(value, decimals)', desc: 'Round numeric expression' },
  { name: 'ABS', signature: 'ABS(value)', desc: 'Absolute value' },
  { name: 'MAX', signature: 'MAX(a, b, ...)', desc: 'Maximum of arguments' },
  { name: 'MIN', signature: 'MIN(a, b, ...)', desc: 'Minimum of arguments' },
  { name: 'COALESCE', signature: 'COALESCE(a, b, ...)', desc: 'First non-zero finite value' },
];

const SUPPORTED_FNS = new Set(FORMULA_FUNCTIONS.map((f) => f.name));

function tokenize(expr: string): Token[] {
  const tokens: Token[] = [];
  const s = expr.trim();
  let i = s.startsWith('=') ? 1 : 0;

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
      if (depth !== 0) throw new Error('Unclosed column reference "["');
      const colName = s.slice(i + 1, j).trim();
      if (!colName) throw new Error('Empty column reference "[]"');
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

function parseTokens(tokens: Token[]): { ast: AstNode; dependencies: string[] } {
  let pos = 0;
  const deps = new Set<string>();
  const peek = () => tokens[pos];
  const consume = () => tokens[pos++];

  function parseComparison(): AstNode {
    let left = parseAddSub();
    while (peek()?.type === 'op' && ['>', '<', '>=', '<=', '=', '<>', '!='].includes((peek() as { type: 'op'; value: string }).value)) {
      const op = (consume() as { type: 'op'; value: string }).value;
      left = { kind: 'bin', op, left, right: parseAddSub() };
    }
    return left;
  }

  function parseAddSub(): AstNode {
    let left = parseMulDiv();
    while (peek()?.type === 'op' && ['+', '-'].includes((peek() as { type: 'op'; value: string }).value)) {
      const op = (consume() as { type: 'op'; value: string }).value;
      left = { kind: 'bin', op, left, right: parseMulDiv() };
    }
    return left;
  }

  function parseMulDiv(): AstNode {
    let left = parseUnary();
    while (peek()?.type === 'op' && ['*', '/'].includes((peek() as { type: 'op'; value: string }).value)) {
      const op = (consume() as { type: 'op'; value: string }).value;
      left = { kind: 'bin', op, left, right: parseUnary() };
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
    if (!t) throw new Error('Unexpected end of expression');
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
        throw new Error(`Unknown function "${t.value}"`);
      }
      const next = peek();
      if (next?.type !== 'paren' || next.value !== '(') {
        throw new Error(`Expected "(" after ${t.value}`);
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
        throw new Error(`Missing ")" in ${t.value}`);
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
    throw new Error('Unexpected syntax token');
  }

  if (tokens.length === 0) throw new Error('Expression cannot be empty');
  const ast = parseComparison();
  if (pos < tokens.length) throw new Error('Unexpected trailing token');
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
    case 'unary':
      return node.op === '-' ? -evalAst(node.arg, row) : evalAst(node.arg, row);
    case 'bin': {
      const l = evalAst(node.left, row);
      const r = evalAst(node.right, row);
      if (node.op === '+') return l + r;
      if (node.op === '-') return l - r;
      if (node.op === '*') return l * r;
      if (node.op === '/') return r === 0 ? 0 : l / r;
      if (node.op === '>') return l > r ? 1 : 0;
      if (node.op === '<') return l < r ? 1 : 0;
      if (node.op === '>=') return l >= r ? 1 : 0;
      if (node.op === '<=') return l <= r ? 1 : 0;
      if (node.op === '=') return l === r ? 1 : 0;
      return l !== r ? 1 : 0;
    }
    case 'call': {
      const vals = node.args.map((a) => evalAst(a, row));
      if (node.fn === 'IF') return vals[0] ? (vals[1] ?? 0) : (vals[2] ?? 0);
      if (node.fn === 'ABS') return Math.abs(vals[0] ?? 0);
      if (node.fn === 'ROUND') {
        const f = 10 ** Math.max(0, Math.min(6, Math.round(vals[1] ?? 2)));
        return Math.round((vals[0] ?? 0) * f) / f;
      }
      if (node.fn === 'MIN') return vals.length ? Math.min(...vals) : 0;
      if (node.fn === 'MAX') return vals.length ? Math.max(...vals) : 0;
      if (node.fn === 'COALESCE') return vals.find((x) => Number.isFinite(x) && x !== 0) ?? 0;
      if (node.fn === 'SAFE_DIV') return (vals[1] ?? 0) === 0 ? (vals[2] ?? 0) : (vals[0] ?? 0) / (vals[1] ?? 1);
      return 0;
    }
  }
}

export function validateAndCompileFormula(expression: string, availableColumns?: string[]): ClientFormulaResult {
  try {
    const tokens = tokenize(expression);
    const { ast, dependencies } = parseTokens(tokens);
    if (availableColumns?.length) {
      const avail = new Set(availableColumns);
      const missing = dependencies.filter((d) => {
        if (avail.has(d)) return false;
        if (avail.has(`[${d}]`)) return false;
        if (d.startsWith('[') && d.endsWith(']') && avail.has(d.slice(1, -1))) return false;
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
      error: err instanceof Error ? err.message : 'Syntax error',
      evaluate: () => 0,
    };
  }
}
