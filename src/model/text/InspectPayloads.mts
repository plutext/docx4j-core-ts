// CR-036: the payloads the inspector decodes itself, never converting them (docx4j's InspectPayloads, CR-050 section
// 2.1's third pass): an HTML or XHTML chunk's markup scanned for scripts, event handlers and external references by a
// tag scanner (this package has no HTML reader, CR-036 D6: docx4j's reading without jsoup); an MHT chunk's HTML parts;
// and a zip payload's entries decompressed once, counted against the budgets, before the package is loaded.
import { Unzip, UnzipInflate } from 'fflate';
import { decodeWindows1252 } from './codePages.mjs';
import { InspectPayloadLimit, InspectStop, type InspectPayload } from './InspectRun.mjs';

/** What a chunk's markup holds. */
export interface InspectScan {
  script: boolean;
  readonly refs: string[];
}

/** Java's `Character.isWhitespace`: the space separators but the no-break ones, and the ASCII and information separators. */
function javaWhitespace(c: string): boolean {
  const n = c.charCodeAt(0);
  if (n === 0x20 || (n >= 0x09 && n <= 0x0d) || (n >= 0x1c && n <= 0x1f)) return true;
  if (n === 0xa0 || n === 0x2007 || n === 0x202f) return false;
  return /[\p{Zs}\p{Zl}\p{Zp}]/u.test(c);
}

const LETTER = /\p{L}/u;
const LETTER_OR_DIGIT = /[\p{L}\p{Nd}]/u;

/** A reference a viewer would fetch: not empty, a fragment, or a `data:`, `cid:`, `mailto:` or `javascript:` URI. */
export function external(value: string | undefined): boolean {
  const v = (value ?? '').trim();
  if (v === '' || v.startsWith('#')) return false;
  const lower = v.toLowerCase();
  return !(lower.startsWith('data:') || lower.startsWith('cid:') || lower.startsWith('mailto:') || lower.startsWith('javascript:'));
}

/** A `javascript:` URI, as a browser reads one: tabs, line feeds and leading controls and spaces ignored. */
export function javascript(value: string | undefined): boolean {
  if (value === undefined) return false;
  let sb = '';
  for (let i = 0; i < value.length && sb.length < 11; i++) {
    const c = value[i]!;
    if (c === '\t' || c === '\n' || c === '\r' || (c <= ' ' && sb.length === 0)) continue;
    sb += c;
  }
  return sb.toLowerCase() === 'javascript:';
}

function attribute(s: InspectScan, name: string, value: string): void {
  const n = name.toLowerCase();
  if (n.length > 2 && n.startsWith('on')) s.script = true;
  else if (n === 'src' || n === 'href' || n === 'background') {
    if (javascript(value)) s.script = true; // a handler, as a script is
    else if (external(value)) s.refs.push(value.trim());
  }
}

/** Where `<script` ends: the next `</script`, without case, or -1 (docx4j's `indexOfIgnoreCase`). */
function scriptEnd(s: string, from: number): number {
  for (let i = s.indexOf('<', Math.max(from, 0)); i >= 0; i = s.indexOf('<', i + 1)) {
    if (s.substr(i, 8).toLowerCase() === '</script') return i;
  }
  return -1;
}

/**
 * A chunk's markup (docx4j's `scanTags`, its reading without an HTML reader): start tags and their attributes (quoted
 * either way or bare); comments and script bodies skipped. A `<script>` or an `on*` handler is a script; each external
 * `src`, `href` or `background` a reference.
 */
export function scanTags(html: string): InspectScan {
  const s: InspectScan = { script: false, refs: [] };
  const n = html.length;
  let i = 0;
  while ((i = html.indexOf('<', i)) >= 0) {
    if (html.startsWith('<!--', i)) {
      const end = html.indexOf('-->', i + 4);
      i = end < 0 ? n : end + 3;
      continue;
    }
    let j = i + 1;
    if (j >= n || !LETTER.test(html[j]!)) {
      i = j;
      continue;
    }
    while (j < n && (LETTER_OR_DIGIT.test(html[j]!) || html[j] === ':' || html[j] === '-')) j++;
    const tag = html.substring(i + 1, j).toLowerCase();
    // the attributes, to the tag's end
    while (j < n && html[j] !== '>') {
      const c = html[j]!;
      if (javaWhitespace(c) || c === '/') { j++; continue; }
      const a = j;
      while (j < n && !javaWhitespace(html[j]!) && !'/>='.includes(html[j]!)) j++;
      const name = html.substring(a, j);
      while (j < n && javaWhitespace(html[j]!)) j++;
      let value = '';
      if (j < n && html[j] === '=') {
        j++;
        while (j < n && javaWhitespace(html[j]!)) j++;
        if (j < n && (html[j] === '"' || html[j] === '\'')) {
          const q = html[j]!;
          const end = html.indexOf(q, j + 1);
          value = html.substring(j + 1, end < 0 ? n : end);
          j = end < 0 ? n : end + 1;
        } else {
          const v = j;
          while (j < n && !javaWhitespace(html[j]!) && html[j] !== '>') j++;
          value = html.substring(v, j);
        }
      }
      if (name !== '') attribute(s, name, value);
    }
    i = j;
    if (tag === 'script') {
      s.script = true;
      const end = scriptEnd(html, i);
      i = end < 0 ? n : end;
    }
  }
  return s;
}

// --- decoding ------------------------------------------------------------------------------------

const DECLARED = /<meta\b[^>]*?charset\s*=\s*["']?([A-Za-z0-9._:-]+)/i;

/** The labels WHATWG's Encoding standard reads as windows-1252, as an HTML reader does. */
const WINDOWS_1252 = new Set(['ansi_x3.4-1968', 'ascii', 'cp1252', 'cp819', 'csisolatin1', 'ibm819', 'iso-8859-1', 'iso-ir-100',
  'iso8859-1', 'iso88591', 'iso_8859-1', 'iso_8859-1:1987', 'l1', 'latin1', 'us-ascii', 'windows-1252', 'x-cp1252']);

function latin1(data: Uint8Array, from = 0, to = data.length): string {
  let s = '';
  for (let i = from; i < to; i += 8192) s += String.fromCharCode(...data.subarray(i, Math.min(to, i + 8192)));
  return s;
}

/**
 * The decoder a label names, as an HTML reader takes it (the windows-1252 labels as windows-1252); undefined for a label
 * the runtime does not know, or a UTF-16 or UTF-32 one, which bytes read as ASCII cannot be in (docx4j `HtmlChunks.charset`).
 */
export function charsetDecoder(label: string | undefined): { decode(bytes: Uint8Array): string } | undefined {
  if (label === undefined) return undefined;
  const l = label.trim().toLowerCase();
  if (WINDOWS_1252.has(l)) return { decode: decodeWindows1252 };
  try {
    const d = new TextDecoder(l);
    return d.encoding.startsWith('utf-16') || d.encoding.startsWith('utf-32') ? undefined : d;
  } catch {
    return undefined;
  }
}

/**
 * An HTML or XHTML chunk's characters (docx4j `HtmlChunks.decode`): a byte order mark's encoding, else a `<meta>`'s
 * charset in the first 1,024 bytes, else UTF-8 where the bytes are UTF-8, else windows-1252.
 */
export function decode(data: Uint8Array): string {
  const n = data.length;
  if (n >= 3 && data[0] === 0xef && data[1] === 0xbb && data[2] === 0xbf) return new TextDecoder('utf-8', { ignoreBOM: true }).decode(data.subarray(3));
  if (n >= 2 && data[0] === 0xff && data[1] === 0xfe) return new TextDecoder('utf-16le', { ignoreBOM: true }).decode(data.subarray(2));
  if (n >= 2 && data[0] === 0xfe && data[1] === 0xff) return new TextDecoder('utf-16be', { ignoreBOM: true }).decode(data.subarray(2));
  const m = DECLARED.exec(latin1(data, 0, Math.min(n, 1024)));
  if (m) {
    const d = charsetDecoder(m[1]);
    if (d !== undefined) return d.decode(data);
  }
  try {
    return new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(data);
  } catch {
    return decodeWindows1252(data);
  }
}

// --- MHT ----------------------------------------------------------------------------------------

/** The HTML and XHTML parts of a MIME message (an MHT chunk), decoded, at any depth of multipart nesting. */
export function mhtHtml(data: Uint8Array): string[] {
  const out: string[] = [];
  mime(data, out, 0);
  return out;
}

const PARAM = /;\s*([A-Za-z0-9_-]+)\s*=\s*("([^"]*)"|[^;\s]+)/g;

function mime(data: Uint8Array, out: string[], depth: number): void {
  if (depth > 8) return;
  const split = headerEnd(data);
  const headers = headersOf(latin1(data, 0, split < 0 ? data.length : split));
  const body = split < 0 ? new Uint8Array(0) : data.subarray(bodyStart(data, split));
  const ctype = headers.get('content-type') ?? 'text/plain';
  const type = ctype.split(';', 1)[0]!.trim().toLowerCase();
  const params = new Map<string, string>();
  PARAM.lastIndex = 0;
  for (let m = PARAM.exec(ctype); m !== null; m = PARAM.exec(ctype)) params.set(m[1]!.toLowerCase(), m[3] !== undefined ? m[3] : m[2]!);
  if (type.startsWith('multipart/') && params.has('boundary')) {
    for (const part of partsOf(body, params.get('boundary')!)) mime(part, out, depth + 1);
    return;
  }
  if (type !== 'text/html' && type !== 'application/xhtml+xml') return;
  const encoding = (headers.get('content-transfer-encoding') ?? '').trim().toLowerCase();
  let decoded = body;
  if (encoding === 'base64') decoded = base64Mime(body);
  else if (encoding === 'quoted-printable') decoded = quotedPrintable(body);
  // an unknown charset: as the part's own bytes say
  const cs = charsetDecoder(params.get('charset'));
  out.push(cs !== undefined ? cs.decode(decoded) : decode(decoded));
}

/** Where a header block ends: the index of its blank line's first line break, or -1. */
function headerEnd(d: Uint8Array): number {
  for (let i = 0; i + 1 < d.length; i++) {
    if (d[i] === 0x0a && d[i + 1] === 0x0a) return i;
    if (d[i] === 0x0a && d[i + 1] === 0x0d && i + 2 < d.length && d[i + 2] === 0x0a) return i;
  }
  return -1;
}

function bodyStart(d: Uint8Array, end: number): number {
  let i = end + 1;
  if (i < d.length && d[i] === 0x0d) i++;
  if (i < d.length && d[i] === 0x0a) i++;
  return i;
}

/** Header names lower-cased, folded lines unfolded; the first of a name kept. */
function headersOf(block: string): Map<string, string> {
  const out = new Map<string, string>();
  let last: string | undefined;
  for (const line of block.split(/\r?\n/)) {
    if (line !== '' && (line[0] === ' ' || line[0] === '\t') && last !== undefined) {
      out.set(last, `${out.get(last)} ${line.trim()}`);
      continue;
    }
    const colon = line.indexOf(':');
    if (colon <= 0) continue;
    last = line.substring(0, colon).trim().toLowerCase();
    if (!out.has(last)) out.set(last, line.substring(colon + 1).trim());
  }
  return out;
}

/** A multipart body's parts, between its `--boundary` lines (the preamble and epilogue left out). */
function partsOf(body: Uint8Array, boundary: string): Uint8Array[] {
  const out: Uint8Array[] = [];
  const delimiter = `--${boundary}`;
  let part: string | undefined;
  const lines = latin1(body).split('\n');
  for (const line of lines) {
    const bare = line.endsWith('\r') ? line.slice(0, -1) : line;
    if (bare === delimiter || bare === `${delimiter}--`) {
      if (part !== undefined) {
        // the line break before a delimiter belongs to it
        if (part.endsWith('\n')) part = part.slice(0, -1);
        if (part.endsWith('\r')) part = part.slice(0, -1);
        out.push(latin1Bytes(part));
      }
      if (bare === `${delimiter}--`) return out;
      part = '';
      continue;
    }
    if (part !== undefined) part += `${line}\n`;
  }
  return out;
}

function latin1Bytes(s: string): Uint8Array {
  const out = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i) & 0xff;
  return out;
}

function hexDigit(b: number): number {
  if (b >= 0x30 && b <= 0x39) return b - 0x30;
  if (b >= 0x41 && b <= 0x46) return b - 0x37;
  if (b >= 0x61 && b <= 0x66) return b - 0x57;
  return -1;
}

function quotedPrintable(b: Uint8Array): Uint8Array {
  const out: number[] = [];
  for (let i = 0; i < b.length; i++) {
    if (b[i] === 0x3d) {
      if (i + 1 < b.length && (b[i + 1] === 0x0a || b[i + 1] === 0x0d)) {
        i++;
        if (b[i] === 0x0d && i + 1 < b.length && b[i + 1] === 0x0a) i++;
        continue;
      }
      if (i + 2 < b.length) {
        const h = hexDigit(b[i + 1]!), l = hexDigit(b[i + 2]!);
        if (h >= 0 && l >= 0) {
          out.push(h * 16 + l);
          i += 2;
          continue;
        }
      }
    }
    out.push(b[i]!);
  }
  return Uint8Array.from(out);
}

const BASE64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

/** Base64 as Java's MIME decoder reads it: characters outside the alphabet ignored, padding ending it; malformed, nothing. */
function base64Mime(body: Uint8Array): Uint8Array {
  const values: number[] = [];
  let padding = 0;
  for (const b of body) {
    if (b === 0x3d) { padding++; continue; }
    const v = BASE64.indexOf(String.fromCharCode(b));
    if (v < 0) continue;
    if (padding > 0) return new Uint8Array(0); // a character after the padding
    values.push(v);
  }
  if (values.length % 4 === 1) return new Uint8Array(0);
  const out: number[] = [];
  for (let i = 0; i + 1 < values.length; i += 4) {
    const a = values[i]!, b = values[i + 1]!, c = values[i + 2], d = values[i + 3];
    out.push((a << 2) | (b >> 4));
    if (c !== undefined) out.push(((b & 15) << 4) | (c >> 2));
    if (c !== undefined && d !== undefined) out.push(((c & 3) << 6) | d);
  }
  return Uint8Array.from(out);
}

// --- a zip payload -------------------------------------------------------------------------------

/** The entries a zip payload may hold at most. */
const MAX_ENTRIES = 100000;
/** The compressed bytes given the decompressor at a time, so that what one slice inflates to stays small. */
const SLICE = 1024;

/** A zip payload that cannot be read. */
export class UnreadableZip extends Error {}

/**
 * Every entry of a zip payload decompressed once and counted (docx4j's `InspectPayloads.zip` over a
 * `ZipInputStream`: the local entries in order), so that a payload over its budget is stopped as it is decoded, before
 * the package is loaded. Throws `InspectPayloadLimit` past the payload's budget, `InspectStop` past the total, and
 * `UnreadableZip` for no entries, too many, or bytes that are no zip.
 */
export function countZip(data: Uint8Array, payload: InspectPayload): void {
  let entries = 0;
  let failure: unknown;
  // a budget reached while an entry inflates: fflate catches what its callback throws and hands it back as the entry's
  // error, so it is kept here and thrown when the push returns
  let limit: InspectPayloadLimit | InspectStop | UnreadableZip | undefined;
  const unzip = new Unzip((file) => {
    if (limit !== undefined) return;
    if (++entries > MAX_ENTRIES) {
      limit = new UnreadableZip(`more than ${MAX_ENTRIES} entries`);
      return;
    }
    file.ondata = (err, chunk) => {
      if (limit !== undefined) return;
      if (err) {
        failure ??= err;
        return;
      }
      try {
        payload.add(chunk.length);
      } catch (e) {
        if (e instanceof InspectPayloadLimit || e instanceof InspectStop) limit = e;
        else throw e;
      }
    };
    file.start();
  });
  unzip.register(UnzipInflate);
  try {
    for (let i = 0; i < data.length && limit === undefined; i += SLICE) {
      const end = Math.min(data.length, i + SLICE);
      unzip.push(data.subarray(i, end), end === data.length);
    }
    if (data.length === 0) unzip.push(new Uint8Array(0), true);
  } catch (e) {
    if (limit === undefined) throw new UnreadableZip(String(e));
  }
  if (limit !== undefined) throw limit;
  if (failure !== undefined) throw new UnreadableZip(String(failure));
  if (entries === 0) throw new UnreadableZip('no zip entries');
}
