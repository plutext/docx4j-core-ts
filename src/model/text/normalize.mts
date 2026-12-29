// CR-012 phase 2: WD REQ-1201's normalisation, docx4j's `Texts.normalize`.

/**
 * WD REQ-1201's normalisation, under which texts are compared (`mce.branches_differ`, REQ-307; the
 * conformance suite): CriticMarkup's delimiters, then white space (Java's `\s`, the six ASCII white-space
 * characters, and `\p{Z}`), `*`, `_`, `\`, `{`, `}` and `$` removed. No Unicode normalisation: zero-width
 * and tag characters, and the hyphens, are kept. JavaScript's `\s` would take U+FEFF too, so the
 * characters are named.
 */
export function normalize(value: string | undefined | null): string {
  if (value === undefined || value === null) return '';
  return value.replace(/\{\+\+|\+\+\}|\{--|--\}|\{>>|<<\}/g, '').replace(/[\t\n\x0B\f\r\p{Z}*_\\{}$]/gu, '');
}

/**
 * A text as the white space before it, the text, and the white space after it, the white space Java's `isWhitespace` or
 * `isSpaceChar`, docx4j's test (U+00A0 included): where the `~~` marks go (WD REQ-712). All white space is all `before`.
 */
export function trimmedParts(text: string): [before: string, inner: string, after: string] {
  let from = 0;
  let to = text.length;
  while (from < to && SPACE.test(text[from]!)) from++;
  while (to > from && SPACE.test(text[to - 1]!)) to--;
  return [text.slice(0, from), text.slice(from, to), text.slice(to)];
}

const SPACE = /[\t-\r\x1C-\x1F\p{Z}]/u;
