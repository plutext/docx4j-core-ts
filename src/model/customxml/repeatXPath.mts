// CR-012 section 27.5: an XPath of one item of a repeat, made that of another, docx4j's `XPathEnhancerParser.enhanceXPath`
// (its grammar `XPathEnhancer.g`) and `OpenDoPEHandler.getRepeatXpathBase`. An author writes a repeat's content for its first
// item (`/order/item[1]/name`, or `/order/item/name`); for the item at node 3 of `/order/item` that is
// `/order/item[3][1]/name`. The text model reads a repeating section's items with it, for the nodes the document stores no
// item for, as docx4j's generator writes them.

/** A repeat's XPath without a trailing `/`, or the `[1]` of its first item (docx4j `getRepeatXpathBase`). */
export function repeatXPathBase(xpath: string): string {
  if (xpath.endsWith('/')) return xpath.slice(0, -1);
  return xpath.endsWith('[1]') ? xpath.slice(0, -3) : xpath;
}

/** XPath 1.0's tokens, as far as a path's extent needs them: a quoted string, a name (`p:n`, `p:*`), an operator, a mark. */
const TOKEN = /\s+|'[^']*'|"[^"]*"|\d+(?:\.\d*)?|\.\d+|\.\.|\.|::|\/\/|\/|[()[\]@,|$*+\-=]|!=|<=|>=|<|>|[\p{L}_][\p{L}\p{N}\p{M}._\-\u00B7]*(?::(?!:)(?:\*|[\p{L}_][\p{L}\p{N}\p{M}._\-\u00B7]*))?/uy;

const NODE_TYPES = new Set(['node', 'text', 'comment', 'processing-instruction']);
const isSpace = (t: string | undefined): boolean => t !== undefined && /^\s/.test(t);
const isName = (t: string | undefined): boolean => t !== undefined && /^[\p{L}_]/u.test(t);

function tokensOf(xpath: string): string[] | undefined {
  const out: string[] = [];
  TOKEN.lastIndex = 0;
  for (let at = 0; at < xpath.length; at = TOKEN.lastIndex) {
    const m = TOKEN.exec(xpath);
    if (!m) return undefined;
    out.push(m[0]);
  }
  return out;
}

/**
 * Every absolute location path in an XPath that goes through a repeat's `prefix` (`/order/item`), with the item's position put
 * after it: `/order/item[1]/name` for the item at 3 is `/order/item[3][1]/name`. Left as it is: a path to another element
 * whose name only starts alike (`/order/itemCount`), and one that names an item by `position()` or `last()` itself
 * (docx4j discussion 691). An expression that isn't XPath 1.0 is given back unchanged.
 */
export function enhanceXPath(prefix: string, index: number, xpath: string): string {
  const tokens = tokensOf(xpath);
  if (!tokens) return xpath;
  let at = 0;
  /** The next token that isn't white space, and where it is. */
  const ahead = (from = at): number => { let i = from; while (isSpace(tokens[i])) i++; return i; };
  const take = (to: number): string => { const s = tokens.slice(at, to).join(''); at = to; return s; };

  /** One step at `at`, its predicates' own paths rewritten; undefined where none begins there. */
  const step = (): string | undefined => {
    let i = ahead();
    if (tokens[i] === '.' || tokens[i] === '..') return take(i + 1);
    if (tokens[i] === '@') i = ahead(i + 1);
    else if (isName(tokens[i]) && tokens[ahead(i + 1)] === '::') i = ahead(ahead(i + 1) + 1);
    if (tokens[i] !== '*' && !isName(tokens[i])) return undefined;
    const open = ahead(i + 1);
    let end = i + 1;
    if (tokens[open] === '(' && NODE_TYPES.has(tokens[i]!)) {
      end = open + 1;
      while (end < tokens.length && tokens[end] !== ')') end++;
      end++;
    }
    let out = take(end);
    while (tokens[ahead()] === '[') out += take(ahead() + 1) + expression(']');
    return out;
  };
  /** The rest of a path after its first separator, or from its first step. */
  const path = (first: string): string | undefined => {
    const start = at;
    let next = step();
    if (next === undefined) { at = start; return undefined; }
    let out = first + next;
    for (let i = ahead(); tokens[i] === '/' || tokens[i] === '//'; i = ahead()) {
      out += take(i + 1);
      next = step();
      if (next === undefined) break;
      out += next;
    }
    return out;
  };
  /** An expression up to its closing mark, which is taken with it; to the end without one. */
  const expression = (close?: string): string => {
    let out = '';
    // whether what comes next is an operand: after an operand, `*`, `and`, `div`, ... are operators (XPath 1.0 section 3.7)
    let operand = true;
    while (at < tokens.length) {
      const t = tokens[at]!;
      if (t === close) return out + take(at + 1);
      if (isSpace(t)) { out += take(at + 1); continue; }
      if (t === '/' || t === '//') {
        at++;
        const absolute = path(t);
        out += absolute === undefined ? t : itemOf(absolute);
        operand = false;
      } else if (t === '(') {
        out += take(at + 1) + expression(')');
        operand = false;
      } else if (t === '[') {
        out += take(at + 1) + expression(']');
        operand = false;
      } else if (operand && t === '$') {
        out += take(ahead(at + 1) + 1);
        operand = false;
      } else if (operand && isName(t) && tokens[ahead(at + 1)] === '(' && !NODE_TYPES.has(t)) {
        out += take(at + 1);                                          // a function: its arguments are the bracket's
      } else if (operand && (isName(t) || t === '*' || t === '@' || t === '.' || t === '..')) {
        const relative = path('');
        out += relative ?? take(at + 1);
        operand = false;
      } else {
        out += take(at + 1);
        operand = !/^['"\d]|^\.\d/.test(t);
      }
    }
    return out;
  };
  /** A path that goes through the prefix with the item's position after it; any other as it is. */
  const itemOf = (path: string): string => {
    if (!path.startsWith(prefix)) return path;
    const rest = path.slice(prefix.length);
    if (rest !== '' && !/^[/[\s]/.test(rest)) return path;            // another element, whose name starts alike
    return namesItsOwnItem(rest) ? path : `${prefix}[${index}]${rest}`;
  };
  return expression();
}

/** Whether what follows the prefix begins with predicates of which one uses `position()` or `last()`: an item the author names. */
function namesItsOwnItem(rest: string): boolean {
  let i = 0;
  while (rest[i] === '[') {
    const start = i;
    let depth = 0;
    for (; i < rest.length; i++) {
      const c = rest[i]!;
      if (c === '[') depth++;
      else if (c === ']') {
        if (--depth === 0) { i++; break; }
      } else if (c === "'" || c === '"') {
        const end = rest.indexOf(c, i + 1);
        if (end < 0) return false;
        i = end;
      }
    }
    if (depth !== 0) return false;
    const predicate = rest.slice(start + 1, i - 1);
    if (predicate.includes('position(') || predicate.includes('last(')) return true;
  }
  return false;
}
