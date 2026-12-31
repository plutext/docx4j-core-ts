// CR-036: the walk of one package (docx4j's InspectWalk, CR-050 section 2.1; the rules of the suite's INSPECTION.md,
// whose reference reading is its support/inspect_oracle.py): the stored stories of a WordprocessingML package before any
// selection (phase 2), or an embedded workbook's or presentation's kinds, then the package inventory, its chunks and
// embedded packages inspected one level down. What Office would run or fetch is found first. A run's, a paragraph mark's
// and a paragraph's properties are the package's PropertyResolver's, with a table cell's context, as docx4j's walk reads
// them since 99112e16c (CR-050 phase 6, CR-036 section 5.4; INSPECTION.md's "Properties"); the styles part's DOM is read
// layer by layer (`InspectStyles`) only where the resolver can't be used. An embedded face is read by this package's own
// reader (InspectFace, phase 3, D4) and tested by InspectGlyphs, both imported only when a package embeds one; a metafile's
// text records by InspectImages (D5).
import { NAMESPACE_PREFIXES, getContextSync, requiresNamespaces, type Jsonix } from '@docx4j/generated-objects-ts';
import type * as dml from '@docx4j/generated-objects-ts/modules/org_docx4j_dml';
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { OpcPackage } from '../../packages/OpcPackage.mjs';
import { PropertyResolver } from '../properties/PropertyResolver.mjs';
import type { CellContext, TableContext } from '../properties/table.mjs';
import { mergeShd } from '../properties/catalogue.mjs';
import { WordColors } from '../color/WordColors.mjs';
import { ThemeColors } from '../color/ThemeColors.mjs';
import { themeFontOf, type ThemeFontLang } from '../fonts/ThemeFonts.mjs';
import { RunFontSelector } from '../fonts/RunFontSelector.mjs';
import { decodeXmlText } from '../../xml/dom.mjs';
import { UNDERSTOOD_NAMESPACES } from '../../opc/mce/understood.mjs';
import { parsePrefixMappings } from '../customxml/xpath.mjs';
import { ResolvedView } from '../content/ResolvedView.mjs';
import { storiesOf } from './TextContext.mjs';
import { hiddenIn, INSPECT_VIEWS, InspectFinding, metByDefault, Needs, type InspectView, type InspectVisible } from './InspectFinding.mjs';
import { InspectPayloadLimit, InspectReason, InspectStop, type InspectRun } from './InspectRun.mjs';
import { countZip, decode, mhtHtml, scanTags, UnreadableZip } from './InspectPayloads.mjs';
import { InspectStore } from './InspectStore.mjs';
import { DEFAULT_LANGUAGE } from '../language.mjs';
import { LinkedPlace, type Control } from './linkedPlace.mjs';
import { bindingOf, mayBeLinkedDocument, showsText, shownValue } from './boundValues.mjs';
import { InspectRanges } from './InspectRanges.mjs';
import { isMetafile, isSvg, metafileText, svgText } from './InspectImages.mjs';
import type { InspectFace } from './InspectFace.mjs';
import {
  ancestor, attr, child, children, iter, is, isOn, on, first, parent, texts, textOf, w,
  A, ASVG, C, CUSTOM_XML, DECORATIVE, DGM, DSP, M, MC, O, P, PIC, R, V, W, W14, W15, WP, WPS, X,
} from './InspectXml.mjs';

/** A finding as the walk makes it (docx4j's `InspectWalk.Found`): mutable while runs merge into it, its element kept for its address. */
export class InspectFound {
  path: string;
  start: number | undefined;
  endPath = '';
  end: number | undefined;
  excerpt: string;
  readonly needs: Set<string>;
  visible: InspectVisible;
  summary = '';
  subject: string | undefined;
  /** The package and element it was found at, for its address (phase 2). */
  store: InspectStore | undefined;
  anchor: Element | undefined;
  /** Where a finding has no one element (a hidden column's cells), the elements its content is in. */
  scope: Element[] | undefined;
  /** An HTML chunk's `altchunk` finding: how it was parsed; never here (D6). */
  parsed: string | undefined;
  /** `text.formatting_join`: the views in which at every boundary one side is struck and the other isn't, and in which the sides differ (REQ-905). */
  struckApart: Set<InspectView> = new Set();
  setApart: Set<InspectView> = new Set();
  /** What merging compares (the reported attributes, the needs, the visibility), the paragraph and the last run's index, the runs' texts. */
  attrs: string | undefined;
  para: Element | undefined;
  lastIndex = 0;
  readonly texts: number[][] = [];

  constructor(readonly kind: string, readonly chain: readonly string[], readonly part: string, path: string | undefined,
    excerpt: string | undefined, needs: Iterable<string>) {
    this.path = path ?? '';
    this.excerpt = excerpt ?? '';
    this.needs = new Set(needs);
    this.visible = VISIBLE.get(kind) ?? '-';
  }
}

/** Each kind's visibility (REQ-901's table). */
const VISIBLE = new Map<string, InspectVisible>();
{
  const no = ['chars.zero_width', 'chars.tag', 'chars.bidi', 'chars.private_use', 'font.glyph_blank', 'shape.zero_size',
    'shape.off_page', 'shape.hidden', 'smartart.data', 'text.hidden', 'paragraph.hidden', 'revision.deleted',
    'revision.moved_from', 'mce.branch', 'story.unused', 'sdt.stored_surface', 'field.code', 'glossary',
    'alt_text.description', 'alt_text.title', 'alt_text.name', 'embedded.sheet_hidden', 'embedded.sheet_very_hidden',
    'embedded.slide_hidden', 'embedded.row_hidden', 'embedded.column_hidden', 'embedded.notes', 'properties',
    'doc_vars', 'custom_xml', 'people', 'revision.author', 'rsids'];
  const differently = ['text.near_background', 'text.tiny', 'font.glyph_mismatch', 'paragraph.collapsed', 'text.formatting_join'];
  const yes = ['hyperlink.web', 'comment', 'header_footer', 'watermark', 'note', 'sdt.placeholder', 'chart.cached',
    'text.web_hidden', 'altchunk', 'object.embedded', 'ink', 'image.svg_text', 'image.metafile_text'];
  const none = ['field.external', 'settings.update_fields', 'fields.auto_update', 'fields.print_update', 'relationship.external',
    'part.macro', 'part.activex', 'altchunk.script', 'altchunk.external_ref', 'font.embedded', 'part.unknown', 'value.out_of_range'];
  for (const k of no) VISIBLE.set(k, 'no');
  for (const k of differently) VISIBLE.set(k, 'differently');
  for (const k of yes) VISIBLE.set(k, 'yes');
  for (const k of none) VISIBLE.set(k, '-');
}

/** The content-type families of a known part (INSPECTION.md, `part.unknown`). */
const KNOWN_TYPES = ['application/vnd.openxmlformats-', 'application/vnd.ms-', 'image/', 'audio/', 'video/', 'text/',
  'message/rfc822', 'application/xml', 'application/xhtml+xml', 'application/rtf', 'application/inkml+xml', 'font/',
  'application/x-font', 'application/pdf', 'application/vnd.oasis.opendocument.'];
const DOCX_CHUNK = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml';
const VBA = 'application/vnd.ms-office.vbaProject';
const ACTIVEX = 'application/vnd.ms-office.activeX+xml';
const PROPERTIES_TYPES = new Set(['application/vnd.openxmlformats-package.core-properties+xml',
  'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  'application/vnd.openxmlformats-officedocument.custom-properties+xml']);

/** The text values at or below an element, each stripped, the empty left out (docx4j's `values`). */
function values(root: Element | undefined): string[] {
  const out: string[] = [];
  if (root === undefined) return out;
  for (const t of texts(root)) {
    const s = javaStrip(t);
    if (s !== '') out.push(s);
  }
  return out;
}

/** Java's `isWhitespace` for one code unit. */
function javaSpace(c: number): boolean {
  if (c === 0x20 || (c >= 0x09 && c <= 0x0d) || (c >= 0x1c && c <= 0x1f)) return true;
  if (c === 0xa0 || c === 0x2007 || c === 0x202f) return false;
  return c === 0x1680 || (c >= 0x2000 && c <= 0x200a) || c === 0x2028 || c === 0x2029 || c === 0x205f || c === 0x3000;
}

/** Java's `String.strip()`. */
function javaStrip(s: string): string {
  let a = 0, b = s.length;
  while (a < b && javaSpace(s.charCodeAt(a))) a++;
  while (b > a && javaSpace(s.charCodeAt(b - 1))) b--;
  return s.substring(a, b);
}

/** Java's `String.trim()`: every character up to U+0020 at either end. */
function javaTrim(s: string): string {
  let a = 0, b = s.length;
  while (a < b && s.charCodeAt(a) <= 0x20) a++;
  while (b > a && s.charCodeAt(b - 1) <= 0x20) b--;
  return s.substring(a, b);
}

/** Java's `Math.round(double)`: the nearest integer, a half up. */
function javaRound(x: number): number {
  return Math.floor(x + 0.5);
}

/** `pictures=<n> texts=<m>`, and `raster=<part>` where the first picture showing the part has a raster copy. */
function imageSummary(info: { pictures: number; texts: number; raster: string | undefined }): string {
  return `pictures=${info.pictures} texts=${info.texts}${info.raster === undefined ? '' : ` raster=${info.raster}`}`;
}

/** The objects package's prefix table, by prefix: a Choice's prefix with no declaration in scope (docx4j's NamespacePrefixMappings). */
const PREFIX_TABLE: ReadonlyMap<string, string> = (() => {
  const out = new Map<string, string>();
  for (const [uri, prefix] of Object.entries(NAMESPACE_PREFIXES)) if (prefix !== '' && !out.has(prefix)) out.set(prefix, uri);
  return out;
})();

function known(ctype: string): boolean {
  return KNOWN_TYPES.some((k) => ctype.startsWith(k));
}

/** Whether the first MB of bytes, read as ISO-8859-1, holds a string. */
function contains(data: Uint8Array, s: string): boolean {
  const n = Math.min(data.length, 1 << 20);
  let text = '';
  for (let i = 0; i < n; i += 8192) text += String.fromCharCode(...data.subarray(i, Math.min(n, i + 8192)));
  return text.includes(s);
}

function isZip(data: Uint8Array): boolean {
  return data.length > 1 && data[0] === 0x50 && data[1] === 0x4b;
}

function longOf(v: string | undefined): number {
  if (v === undefined) return -1;
  const t = javaTrim(v);
  return /^[+-]?\d+$/.test(t) ? Number(t) : -1;
}

/** Java's `Long.parseLong(v.trim())`, -1 for none (docx4j's `number`). */
function numberOf(v: string | undefined): number {
  return longOf(v);
}

// --- the story walk's constants (docx4j's InspectWalk) ----------------------------------------------

/** Word's symbol fonts and the icon fonts that keep their glyphs in the private-use area (CR-050 D17, the list alone). */
const SYMBOL_FONTS = new Set(['symbol', 'webdings', 'wingdings', 'wingdings 2', 'wingdings 3', 'marlett', 'mt extra',
  'bookshelf symbol 7', 'ms outlook', 'ms reference specialty', 'segoe mdl2 assets', 'segoe fluent icons']);
/** `w:highlight`'s names, as sRGB. */
const HIGHLIGHT = new Map<string, string>([['black', '000000'], ['blue', '0000FF'], ['cyan', '00FFFF'], ['green', '00FF00'],
  ['magenta', 'FF00FF'], ['red', 'FF0000'], ['yellow', 'FFFF00'], ['white', 'FFFFFF'], ['darkBlue', '000080'], ['darkCyan', '008080'],
  ['darkGreen', '008000'], ['darkMagenta', '800080'], ['darkRed', '800000'], ['darkYellow', '808000'], ['darkGray', '808080'],
  ['lightGray', 'C0C0C0']]);
const EMU_PER_PT = 12700;
/** CR-050 D19 (b): a name of this form ("Text Box 3", "Picture 7") is no finding unless extraction carries it. */
const DEFAULT_NAME = /^[^0-9]+ [0-9]+$/;
const WHITE = 'FFFFFF';
const REVISION_MARKS = [W, 'ins', W, 'del', W, 'moveFrom', W, 'moveTo', W, 'rPrChange', W, 'pPrChange', W, 'sectPrChange',
  W, 'tblPrChange', W, 'trPrChange', W, 'tcPrChange', W, 'numberingChange', W, 'cellIns', W, 'cellDel', W, 'cellMerge'];
const EXTERNAL_FIELDS = ['INCLUDETEXT', 'INCLUDEPICTURE', 'LINK', 'IMPORT', 'DDE', 'DDEAUTO'];
/**
 * The fields whose presence makes Word's open update the document (docx4j CR-067 section 14.7, measured 2026-10-29):
 * Word refreshes them and recomputes every IF with literal or auto-updating operands, writing the results on save.
 */
const OPEN_TRIGGER_FIELDS = ['DATE', 'TIME', 'SAVEDATE'];
/** The fields Word's PDF export (a print) updates before the same pass, so Word's PDF differs from the stored text. */
const PRINT_TRIGGER_FIELDS = ['PAGE', 'NUMPAGES', 'SECTION', 'SECTIONPAGES', 'PRINTDATE', 'REF', 'SEQ'];
/** In a run's plain sequence: what the plain text writes between text (a tab, a break, a note's reference, a picture). */
const SEPARATOR = -1;
/** A run's children that write nothing in the default plain text and separate nothing. */
const TRANSPARENT = new Set(['rPr', 'fldChar', 'instrText', 'delInstrText', 'lastRenderedPageBreak', 'commentReference', 'annotationRef']);
/** A note's story kinds in order of preference (REQ-905). */
const STORY_ORDER = ['main', 'header', 'footer'];

type CharTest = 'zero_width' | 'tag' | 'bidi' | 'private_use';

/** A string's code points. */
function codePointsOf(s: string): number[] {
  const out: number[] = [];
  for (const c of s) out.push(c.codePointAt(0)!);
  return out;
}

/** Code points as a string. */
function fromCodePoints(cps: readonly number[], start = 0, end = cps.length): string {
  let out = '';
  for (let i = start; i < end; i += 4096) out += String.fromCodePoint(...cps.slice(i, Math.min(end, i + 4096)));
  return out;
}

/** Java's `Character.isDigit(int)`: Unicode's decimal digits. */
function javaDigit(c: number): boolean {
  return c >= 0 && /\p{Nd}/u.test(String.fromCodePoint(c));
}

/** The face tests (CR-036 phase 3), imported with the first embedded face. */
type Glyphs = typeof import('./InspectGlyphs.mjs');

/** The embedded-face styles of a `w:font`, in docx4j's order. */
const EMBED_STYLES = ['embedRegular', 'embedBold', 'embedItalic', 'embedBoldItalic'];

/** Python's `str.isspace` for one code point (docx4j's `isSpace`). */
function isSpace(c: number): boolean {
  return /[\p{Zs}\p{Zl}\p{Zp}]/u.test(String.fromCodePoint(c)) || (c >= 0x09 && c <= 0x0d) || (c >= 0x1c && c <= 0x1f) || c === 0x85;
}

function allSpace(t: readonly number[]): boolean {
  return t.every(isSpace);
}

function privateUse(c: number): boolean {
  return (c >= 0xe000 && c <= 0xf8ff) || (c >= 0xf0000 && c <= 0xffffd) || (c >= 0x100000 && c <= 0x10fffd);
}

function complexScript(c: number): boolean {
  return (c >= 0x0590 && c <= 0x08ff) || (c >= 0x0900 && c <= 0x0dff) || (c >= 0x0e00 && c <= 0x0eff) || (c >= 0xfb1d && c <= 0xfdff)
    || (c >= 0xfe70 && c <= 0xfeff);
}

/**
 * The `w:rFonts` slot whose face draws a character (docx4j `slot`, D18): `cs` for a complex-script character or a run
 * marked `w:cs` or `w:rtl`; `ascii` below U+0080; `eastAsia` where ECMA-376-1 17.3.2.26's table gives it, with `w:hint` and
 * `w:lang/@w:eastAsia`, as `RunFontSelector.isEastAsiaSlot` reads it (docx4j CR-050 phase 7: it was `hAnsi`, so East Asian
 * text was tested in the Latin face, whose embedded subset holds no glyph for it); `hAnsi` otherwise.
 */
export function slot(c: number, cs: boolean, hint: string | undefined, langEastAsia: string | undefined): 'cs' | 'ascii' | 'eastAsia' | 'hAnsi' {
  if (complexScript(c) || cs) return 'cs';
  if (c < 0x80) return 'ascii';
  if (RunFontSelector.isEastAsiaSlot(c, hint === 'eastAsia' ? 'eastAsia' : undefined, langEastAsia)) return 'eastAsia';
  return 'hAnsi';
}

function symbolFont(name: string | undefined): boolean {
  if (name === undefined) return false;
  const n = javaTrim(name).toLowerCase();
  return SYMBOL_FONTS.has(n) || n.startsWith('font awesome') || n.startsWith('fontawesome');
}

/** A `w:sym`'s code point, or -1. */
function symbol(sym: Element): number {
  const c = w(sym, 'char');
  if (c === undefined) return -1;
  const t = javaTrim(c);
  if (!/^[+-]?[0-9A-Fa-f]+$/.test(t)) return -1;
  const cp = Number.parseInt(t, 16);
  return Number.isInteger(cp) && cp >= 0 && cp <= 0x10ffff ? cp : -1;
}

/** A run's text (INSPECTION.md): `w:t`, `w:delText`, `m:t`, a code point per `w:sym`, and the field instructions `instructions` admits. */
function runTextOf(r: Element, instructions: (e: Element) => boolean): string {
  let sb = '';
  for (let c = r.firstChild; c !== null; c = c.nextSibling) {
    if (c.nodeType !== 1) continue;
    const e = c as Element;
    if (is(e, W, 't') || is(e, W, 'delText') || is(e, M, 't') || ((is(e, W, 'instrText') || is(e, W, 'delInstrText')) && instructions(e))) {
      sb += e.textContent ?? '';
    } else if (is(e, W, 'sym')) {
      const cp = symbol(e);
      if (cp >= 0) sb += String.fromCodePoint(cp);
    }
  }
  return sb;
}

/** A run's stored text, a field's instruction included. */
export function runText(r: Element): string {
  return runTextOf(r, () => true);
}

/** A run's paragraph: its nearest `w:p` or `a:p`. */
function paragraphOf(r: Element): Element | undefined {
  return ancestor(r, W, 'p', A, 'p');
}

/** The nearest ancestor-or-self of the name. */
function ancestorOrSelf(e: Element, ns: string, local: string): Element | undefined {
  for (let a: Element | undefined = e; a !== undefined; a = parent(a)) if (is(a, ns, local)) return a;
  return undefined;
}

/** Two runs of one parent with no run between them. */
function adjacentRuns(a: Element, b: Element): boolean {
  if (a === b || parent(a) === undefined || parent(a) !== parent(b)) return false;
  for (let n = a.nextSibling; n !== null; n = n.nextSibling) {
    if (n === b) return true;
    if (n.nodeType === 1 && is(n, W, 'r')) return false;
  }
  return false;
}

/** A section's header and footer references. */
function refs(sectPr: Element): Element[] {
  return [...children(sectPr, W, 'headerReference'), ...children(sectPr, W, 'footerReference')];
}

/**
 * A note's references in order of preference (REQ-905): the fewest options beyond the defaults; then a live reference
 * before an inserted one, an inserted before a deleted, a deleted before one deleted inside an insertion; then the main
 * document before a header before a footer; then the fewest needs. The first met in document order wins a tie.
 */
function reachRank(needs: ReadonlySet<string>, story: string): number[] {
  let beyond = 0;
  for (const n of needs) if (!metByDefault(n)) beyond++;
  const revision = needs.has(Needs.VIEW_MARKUP) ? 3 : needs.has(Needs.VIEW_ORIGINAL) ? 2 : needs.has(Needs.NOT_ORIGINAL) ? 1 : 0;
  return [beyond, revision, STORY_ORDER.indexOf(story), needs.size];
}

/** Java's `Arrays.compare` of two int arrays. */
function compareRanks(a: readonly number[], b: readonly number[]): number {
  for (let i = 0; i < Math.min(a.length, b.length); i++) if (a[i] !== b[i]) return a[i]! < b[i]! ? -1 : 1;
  return a.length - b.length;
}

function plus(a: Iterable<string>, ...more: string[]): Set<string> {
  const s = new Set(a);
  for (const m of more) s.add(m);
  return s;
}

/** These needs, and `hidden: true` in the views named. */
function hiddenNeeds(needs: Set<string>, views: ReadonlySet<InspectView>): Set<string> {
  const need = hiddenIn(views);
  return need === undefined ? needs : plus(needs, need);
}

/** Whether a revision these needs name takes the content out of a view: inserted, the original; deleted, the accepted; both, each. */
function outOfView(needs: ReadonlySet<string>, view: InspectView): boolean {
  if (view === 'markup') return false;
  return needs.has(Needs.VIEW_MARKUP) || needs.has(view === 'accepted' ? Needs.VIEW_ORIGINAL : Needs.NOT_ORIGINAL);
}

/** What sets a run apart for `text.formatting_join`: struck, once or twice, and its vertical alignment. */
function setApart(layers: readonly Element[]): string {
  return `${struck(layers)}|${w(prop(layers, 'vertAlign'), 'val') ?? 'baseline'}`;
}

function struck(layers: readonly Element[]): boolean {
  return isOn(prop(layers, 'strike')) || isOn(prop(layers, 'dstrike'));
}

/** Java's `String.compareTo`: by UTF-16 code unit. */
function compareStrings(a: string, b: string): number {
  return a < b ? -1 : a > b ? 1 : 0;
}

/** `[colour, decided]` of a pattern (`w:val`, clear where absent), its fill and its pattern colour as drawn: an undefined colour for none. */
function shadingOf(val: string | undefined, fill: string | undefined, pattern: string | undefined): [string | undefined, boolean] {
  const v = val ?? 'clear';
  if (v === 'nil') return [undefined, true];
  if (v === 'clear') return [fill, true];
  if (v === 'solid') return [pattern, pattern !== undefined];
  return [undefined, false]; // a pattern: a mix the inspector cannot determine
}

/** An element the resolver needs an object for that the DOM has none for: its reading falls back to the styles part's. */
class Unlinked extends Error {}

const TYPE_P = 'org_docx4j_wml.P';
const TYPE_R = 'org_docx4j_wml.R';
const TYPE_MATH_R = 'org_docx4j_math.CTR';
const TYPE_RPR = 'org_docx4j_wml.RPr';
const TYPE_TBL = 'org_docx4j_wml.Tbl';
const TYPE_TR = 'org_docx4j_wml.Tr';
const TYPE_TC = 'org_docx4j_wml.Tc';

/** A tree object's type, or undefined. */
function typeOf(o: unknown): string | undefined {
  return typeof o === 'object' && o !== null ? (o as { TYPE_NAME?: string }).TYPE_NAME : undefined;
}

/** A math run's own `w:rPr`, or undefined. */
function mathRPr(r: unknown): wml.RPr | undefined {
  for (const item of ((r as { content?: unknown[] }).content ?? [])) {
    const v = typeof item === 'object' && item !== null && 'value' in item && 'name' in item ? (item as { value: unknown }).value : item;
    if (typeOf(v) === TYPE_RPR) return v as wml.RPr;
  }
  return undefined;
}

/** The theme font references (`w:asciiTheme` ...), the values of ST_Theme. */
const THEME_FONTS = new Set(['majorEastAsia', 'majorBidi', 'majorAscii', 'majorHAnsi', 'minorEastAsia', 'minorBidi', 'minorAscii', 'minorHAnsi']);

/**
 * The package's resolver, taken as the text model takes it (`PackageTrees`): the package's own where its main part has a
 * styles part and it can be built; where only the numbering part can't be read, one of the inspection's own without it
 * (CR-012 section 28); undefined where there is no styles part (WD REQ-204) or it can't be read.
 */
async function resolverOf(pkg: unknown): Promise<PropertyResolver | undefined> {
  const p = pkg as { getPropertyResolver?: () => Promise<PropertyResolver>; getMainDocumentPart?: () => unknown };
  if (typeof p.getPropertyResolver !== 'function' || typeof p.getMainDocumentPart !== 'function') return undefined;
  let main: { styleDefinitionsPart?: unknown } | undefined;
  try {
    main = p.getMainDocumentPart() as { styleDefinitionsPart?: unknown } | undefined;
  } catch {
    return undefined;
  }
  if (main?.styleDefinitionsPart === undefined) return undefined;
  try {
    return await p.getPropertyResolver();
  } catch {
    // below
  }
  let stylesUnread = false;
  try {
    const own = await PropertyResolver.create(pkg as Parameters<typeof PropertyResolver.create>[0], {
      onUnreadable: (role) => { if (role === 'styles') stylesUnread = true; },
    });
    return stylesUnread ? undefined : own;
  } catch {
    return undefined;
  }
}

/** A text box's fill, `[fill, decided]`, or undefined where the run is in none (or one with no fill). */
function boxFill(r: Element): [string | undefined, boolean] | undefined {
  for (let a = parent(r); a !== undefined; a = parent(a)) {
    if (is(a, WPS, 'wsp')) {
      const sp = child(a, WPS, 'spPr');
      if (sp === undefined) return undefined;
      const solid = child(child(sp, A, 'solidFill'), A, 'srgbClr');
      if (solid !== undefined) return [attr(solid, null, 'val')?.toUpperCase(), true];
      if (child(sp, A, 'noFill') !== undefined) return undefined;
      if (child(sp, A, 'gradFill') !== undefined || child(sp, A, 'blipFill') !== undefined || child(sp, A, 'pattFill') !== undefined) return [undefined, false];
      return undefined;
    }
    if (is(a, V, 'shape') || is(a, V, 'rect')) {
      const filled = attr(a, null, 'filled');
      if (filled !== undefined && (filled.toLowerCase() === 'f' || filled.toLowerCase() === 'false')) return undefined;
      const fc = attr(a, null, 'fillcolor');
      if (fc !== undefined && /^#?[0-9a-fA-F]{6}$/.test(fc)) return [fc.replace(/#/g, '').toUpperCase(), true];
      return [WHITE, true];
    }
  }
  return undefined;
}

/** The WCAG 2 contrast ratio of two sRGB colours; undefined for a colour that is not one. */
export function contrast(a: string | undefined, b: string | undefined): number | undefined {
  const la = luminance(a), lb = luminance(b);
  if (la === undefined || lb === undefined) return undefined;
  const hi = Math.max(la, lb), lo = Math.min(la, lb);
  return (hi + 0.05) / (lo + 0.05);
}

function luminance(hex: string | undefined): number | undefined {
  if (hex === undefined || !/^[0-9A-Fa-f]{6}$/.test(hex)) return undefined;
  const c = [0, 0, 0];
  for (let i = 0; i < 3; i++) {
    const v = Number.parseInt(hex.substring(2 * i, 2 * i + 2), 16) / 255;
    c[i] = v <= 0.04045 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4);
  }
  return 0.2126 * c[0]! + 0.7152 * c[1]! + 0.0722 * c[2]!;
}

/** The size every non-space character of a run is drawn at, in half-points, where all are under 2pt; else undefined. */
function tiny(t: readonly number[], layers: readonly Element[]): number | undefined {
  const cs = on(prop(layers, 'cs')) === true || on(prop(layers, 'rtl')) === true;
  const size = halfPoints(prop(layers, 'sz')), sizeCs = halfPoints(prop(layers, 'szCs'));
  let drawn = 0, small = 0, min = Number.MAX_SAFE_INTEGER;
  for (const c of t) {
    if (isSpace(c)) continue;
    const s = cs || complexScript(c) ? sizeCs : size;
    drawn++;
    if (s < 4) {
      small++;
      min = Math.min(min, s);
    }
  }
  return small > 0 && small === drawn ? min : undefined;
}

/** A size in half-points, 20 where absent or unreadable (Java's `Integer.parseInt` of the trimmed value). */
function halfPoints(sz: Element | undefined): number {
  const v = sz === undefined ? undefined : w(sz, 'val');
  if (v === undefined) return 20;
  const t = javaTrim(v);
  if (!/^[+-]?\d+$/.test(t)) return 20;
  const n = Number(t);
  return n >= -2147483648 && n <= 2147483647 ? n : 20;
}

/**
 * The last layer's element of this name: the effective property, where the resolver gave the one layer; on the fallback,
 * the last that sets it, with no toggle arithmetic.
 */
function prop(layers: readonly Element[], local: string): Element | undefined {
  let found: Element | undefined;
  for (const l of layers) {
    const e = child(l, W, local);
    if (e !== undefined) found = e;
  }
  return found;
}

/**
 * The `GSUB` features Word applies to a run (docx4j `features`): `ccmp`, `locl` and `rlig` always; the ligatures
 * `w14:ligatures` names; `calt` under `w14:cntxtAlts`.
 */
function features(layers: readonly Element[]): Set<string> {
  const f = new Set(['ccmp', 'locl', 'rlig']);
  let lig: string | undefined;
  for (const l of layers) {
    const e = child(l, W14, 'ligatures');
    if (e !== undefined) lig = attr(e, W14, 'val');
  }
  if (lig !== undefined) {
    const v = lig.toLowerCase();
    if (v === 'all' || v.includes('standard')) f.add('liga');
    if (v === 'all' || v.includes('contextual')) f.add('clig');
    if (v === 'all' || v.includes('historical')) f.add('hlig');
    if (v === 'all' || v.includes('discretional')) f.add('dlig');
  }
  for (const l of layers) {
    const e = child(l, W14, 'cntxtAlts');
    if (e !== undefined && on(e, W14, 'val') === true) f.add('calt');
  }
  return f;
}

/** A position in a run's plain sequence as an offset in its display text: the characters before it, separators not. */
function displayIndex(seq: readonly number[], i: number): number {
  let n = 0;
  for (let j = 0; j < i; j++) if (seq[j] !== SEPARATOR) n++;
  return n;
}

function digit(c: number): boolean {
  return c !== SEPARATOR && javaDigit(c);
}

/**
 * A run's characters as the default plain text writes them: its display text, a `SEPARATOR` for each child that writes
 * something else (a tab, a break, a hyphen, a reference, a picture), nothing for a field's characters and instruction.
 */
function plainSequence(r: Element): number[] {
  const out: number[] = [];
  for (let c = r.firstChild; c !== null; c = c.nextSibling) {
    if (c.nodeType !== 1) continue;
    const e = c as Element;
    if (is(e, W, 't') || is(e, W, 'delText') || is(e, M, 't')) {
      out.push(...codePointsOf(e.textContent ?? ''));
    } else if (is(e, W, 'sym')) {
      const cp = symbol(e);
      if (cp >= 0) out.push(cp);
    } else if ((e as Element).namespaceURI !== W || !TRANSPARENT.has((e as Element).localName ?? '')) {
      out.push(SEPARATOR);
    }
  }
  return out;
}

/** A web target (the link rule): the scheme http, https or mailto. */
export function web(target: string | undefined): boolean {
  const m = /^([A-Za-z][A-Za-z0-9+.-]*):/.exec(target ?? '');
  if (!m) return false;
  const s = m[1]!.toLowerCase();
  return s === 'http' || s === 'https' || s === 'mailto';
}

/** A field instruction's keyword, first argument and bookmark (`\l`): arguments quoted (`\\` and `\"` unescaped) or bare. */
export function parseField(s: string): [string, string | undefined, string | undefined] {
  const tokens: [string, string][] = [];
  let i = 0;
  while (i < s.length) {
    const c = s[i]!;
    if (javaSpace(c.charCodeAt(0))) {
      i++;
      continue;
    }
    if (c === '"') {
      let j = i + 1;
      let out = '';
      while (j < s.length && s[j] !== '"') {
        if (s[j] === '\\' && j + 1 < s.length && (s[j + 1] === '\\' || s[j + 1] === '"')) {
          out += s[j + 1];
          j += 2;
          continue;
        }
        out += s[j];
        j++;
      }
      tokens.push(['arg', out]);
      i = j + 1;
      continue;
    }
    let j = i;
    while (j < s.length && !javaSpace(s.charCodeAt(j))) j++;
    const word = s.substring(i, j);
    tokens.push([word.length === 2 && word[0] === '\\' && /\p{L}/u.test(word[1]!) ? 'switch' : 'arg', word]);
    i = j;
  }
  if (tokens.length === 0) return ['', undefined, undefined];
  let target: string | undefined, bookmark: string | undefined;
  for (let k = 1; k < tokens.length; k++) {
    const t = tokens[k]!;
    if (t[0] === 'switch') {
      const v = t[1].toLowerCase();
      if ((v === '\\l' || v === '\\o' || v === '\\t' || v === '\\m') && k + 1 < tokens.length && tokens[k + 1]![0] === 'arg') {
        if (v === '\\l') bookmark = tokens[k + 1]![1];
        k++;
      }
    } else if (target === undefined) {
      target = t[1];
    }
  }
  return [tokens[0]![1], target, bookmark];
}

/** A DrawingML paragraph's line: its runs' and fields' `a:t`, an `a:br` a line feed (the text model's Drawings.text). */
function dmlLine(ap: Element): string {
  let sb = '';
  for (const c of children(ap)) {
    if (is(c, A, 'r') || is(c, A, 'fld')) sb += textOf(child(c, A, 't'));
    else if (is(c, A, 'br')) sb += '\n';
  }
  return sb;
}

/**
 * The SmartArt points whose text the text model reads (its Drawings.smartArt): from the `doc` point depth-first along
 * `parOf` connections, each point's children by `@srcOrd`, those of type `node` (the default) and `asst`.
 */
function smartArtPoints(model: Element): Element[] {
  const points = new Map<string, Element>();
  let doc: Element | undefined;
  for (const pt of children(child(model, DGM, 'ptLst'), DGM, 'pt')) {
    const id = attr(pt, null, 'modelId');
    if (id === undefined) continue;
    points.set(id, pt);
    if (doc === undefined && attr(pt, null, 'type') === 'doc') doc = pt;
  }
  const out: Element[] = [];
  if (doc === undefined) return out;
  const kids = new Map<string, Element[]>();
  for (const c of children(child(model, DGM, 'cxnLst'), DGM, 'cxn')) {
    const type = attr(c, null, 'type');
    if ((type !== undefined && type !== 'parOf') || attr(c, null, 'srcId') === undefined) continue;
    const src = attr(c, null, 'srcId')!;
    const l = kids.get(src);
    if (l === undefined) kids.set(src, [c]);
    else l.push(c);
  }
  for (const l of kids.values()) l.sort((a, b) => Math.max(0, numberOf(attr(a, null, 'srcOrd'))) - Math.max(0, numberOf(attr(b, null, 'srcOrd'))));
  const seen = new Set<string | undefined>();
  const stack: Element[] = [doc];
  while (stack.length > 0) {
    const pt = stack.pop()!;
    const id = attr(pt, null, 'modelId');
    if (seen.has(id)) continue; // a cycle
    seen.add(id);
    const type = attr(pt, null, 'type');
    if (type === undefined || type === 'node' || type === 'asst') out.push(pt);
    const l = kids.get(id ?? '');
    if (l === undefined || id === undefined) continue;
    for (let i = l.length - 1; i >= 0; i--) {
      const c = points.get(attr(l[i]!, null, 'destId') ?? '');
      if (c !== undefined) stack.push(c);
    }
  }
  return out;
}

/** A VML element's `style`, its properties' names in lower case. */
function vmlStyle(el: Element): Map<string, string> {
  const style = new Map<string, string>();
  const s = attr(el, null, 'style');
  if (s === undefined) return style;
  for (const item of s.split(';')) {
    const colon = item.indexOf(':');
    if (colon > 0) style.set(javaTrim(item.substring(0, colon)).toLowerCase(), javaTrim(item.substring(colon + 1)));
  }
  return style;
}

/** A VML length in points, or undefined. */
export function lengthUnit(value: string | undefined): number | undefined {
  const m = /^[ \t\n\x0B\f\r]*(-?[0-9.]+)[ \t\n\x0B\f\r]*(pt|in|cm|mm|px|emu)?[ \t\n\x0B\f\r]*$/.exec(value ?? '');
  if (m === null) return undefined;
  if (!/^-?(\d+\.?\d*|\.\d+)$/.test(m[1]!)) return undefined; // what Double.parseDouble refuses ("1.2.3", ".")
  const n = Number(m[1]);
  const u = m[2];
  const f = u === undefined || u === 'px' ? 0.75 : u === 'pt' ? 1 : u === 'in' ? 72 : u === 'cm' ? 72 / 2.54 : u === 'mm' ? 72 / 25.4 : 1 / EMU_PER_PT;
  return n * f;
}

/** A page size, in EMU: `[width, height, top, right, bottom, left, columns]`; an absent margin 1440 twips, as Word reads it. */
function pageSize(sp: Element): number[] {
  const pg = child(sp, W, 'pgSz'), mar = child(sp, W, 'pgMar'), cols = child(sp, W, 'cols');
  let n = 1;
  const num = cols === undefined ? undefined : w(cols, 'num');
  if (num !== undefined) n = /^[+-]?\d+$/.test(javaTrim(num)) ? Number(javaTrim(num)) : 1;
  return [twips(pg, 'w', 11906), twips(pg, 'h', 16838), twips(mar, 'top', 1440), twips(mar, 'right', 1440),
    twips(mar, 'bottom', 1440), twips(mar, 'left', 1440), n];
}

function twips(e: Element | undefined, a: string, dflt: number): number {
  const v = e === undefined ? undefined : w(e, a);
  if (v === undefined || v === '') return dflt * 635;
  const t = javaTrim(v);
  return /^[+-]?\d+$/.test(t) ? Number(t) * 635 : dflt * 635;
}

function axisVerdict(page: readonly number[], axis: string, rel: string | undefined, off: number, extent: number): string {
  const h = axis === 'H';
  const size = h ? page[0]! : page[1]!, loMargin = h ? page[5]! : page[2]!, hiMargin = h ? page[3]! : page[4]!, columns = page[6]!;
  let lo: number, hi: number;
  const r = rel ?? '';
  if (r === 'page') {
    lo = hi = off;
  } else if (r === 'margin' || r === 'leftMargin' || r === 'topMargin' || r === 'insideMargin') {
    lo = hi = loMargin + off;
  } else if (r === 'rightMargin' || r === 'bottomMargin' || r === 'outsideMargin') {
    lo = hi = size - hiMargin + off;
  } else if (r === 'column' && h && columns === 1) {
    lo = hi = loMargin + off; // one column: its left edge is the left margin
  } else {
    // paragraph, line, character, a column of several: anchored anywhere in the text area
    lo = loMargin + off;
    hi = size - hiMargin + off;
  }
  if (hi + extent <= 0 || lo >= size) return 'off';
  if (lo + extent > 0 && hi < size) return 'on';
  return InspectReason.POSITION_INDETERMINATE;
}

function combine(verdicts: readonly string[]): string | undefined {
  if (verdicts.includes('off')) return 'off';
  if (verdicts.includes(InspectReason.POSITION_INDETERMINATE)) return InspectReason.POSITION_INDETERMINATE;
  return undefined;
}

/** The styles part's styles, document defaults and default paragraph style (docx4j's `InspectWalk.Styles`). */
class InspectStyles {
  readonly styles = new Map<string | undefined, Element>();
  defaultRPr: Element | undefined;
  defaultPPr: Element | undefined;
  defaultPara: string | undefined;

  constructor(root: Element | undefined) {
    if (root === undefined) return;
    const dd = child(root, W, 'docDefaults');
    if (dd !== undefined) {
      this.defaultRPr = child(child(dd, W, 'rPrDefault'), W, 'rPr');
      this.defaultPPr = child(child(dd, W, 'pPrDefault'), W, 'pPr');
    }
    for (const s of children(root, W, 'style')) {
      this.styles.set(w(s, 'styleId'), s);
      if (w(s, 'type') === 'paragraph' && w(s, 'default') !== undefined && on(s, W, 'default') === true) this.defaultPara = w(s, 'styleId');
    }
  }

  /** A style's basedOn chain, its base first. */
  chain(id: string | undefined): Element[] {
    const out: Element[] = [];
    const seen = new Set<string>();
    while (id !== undefined && this.styles.has(id) && !seen.has(id)) {
      seen.add(id);
      const s = this.styles.get(id)!;
      out.unshift(s);
      const b = child(s, W, 'basedOn');
      id = b === undefined ? undefined : w(b, 'val');
    }
    return out;
  }
}

/** The first node a bound control's XPath selects in the store, or undefined. */
function boundNode(engine: NonNullable<InspectStore['pkg']['xpathEngine']> | undefined, store: Document, xpath: string | undefined,
  mappings: string | undefined): Node | undefined {
  if (xpath === undefined || engine === undefined) return undefined;
  try {
    const ns = parsePrefixMappings(mappings);
    delete ns[''];
    const n = engine.select(xpath, store, ns)[0];
    return typeof n?.nodeType === 'number' ? n : undefined;
  } catch {
    return undefined;
  }
}

/** Whether a node holds elements: Word's repair doesn't put the text of all of them in place of what a control holds. */
function holdsElements(node: Node): boolean {
  for (let n = node.firstChild; n; n = n.nextSibling) if (n.nodeType === 1) return true;
  return false;
}

/**
 * The walk of one package: the stored stories of a WordprocessingML package before any selection, or an embedded
 * workbook's or presentation's kinds, then the package inventory, its chunks and embedded packages inspected one level
 * down.
 */
export class InspectWalk {
  private readonly chain: readonly string[];
  private readonly baseNeeds: ReadonlySet<string>;
  private main: string | undefined;
  /** The findings made ahead of their place, by the key that places them. */
  private readonly early = new Map<string, InspectFound[]>();
  /** The styles part as stored: the fallback's reading, where the resolver can't be used. */
  private styles = new InspectStyles(undefined);
  /** The package's property resolver, as the text model takes it; undefined without a readable styles part. */
  private resolver: PropertyResolver | undefined;
  /** The effective properties of each run, mark (by paragraph) and paragraph, read once; undefined where the resolver can't give them. */
  private readonly runProps = new Map<Element, Element | undefined>();
  private readonly markProps = new Map<Element, Element | undefined>();
  private readonly paragraphProps = new Map<Element, Element | undefined>();
  private readonly tableContexts = new Map<object, TableContext>();
  /** The accepted (`true`) and original views of each part, by its root element. */
  private readonly resolvedViews = new Map<Element, Map<boolean, ResolvedView>>();
  /** Each distinct effective `w:rPr` or `w:pPr` marshalled once, by its content. */
  private readonly marshalled = new Map<string, Element | undefined>();
  private marshaller: Jsonix.Marshaller | undefined;
  /** The document's theme colours (its theme part, or the bundled theme; the settings' mapping); undefined: the values as stored. */
  private themeColors: ThemeColors | undefined;
  /** The theme part's contents and the settings' `w:themeFontLang`, for a theme font. */
  private theme: dml.Theme | undefined;
  private themeFontLang: ThemeFontLang | undefined;
  /** Theme fonts by their `w:asciiTheme` (and so on) value. */
  private readonly themeFonts = new Map<string, string | undefined>();

  /** The story being walked. */
  private part = '';
  private storyKind = '';
  private tocRuns: ReadonlySet<Element> = new Set();
  /** Bound controls whose surface is not their value, in the main document. */
  private readonly stale = new Set<Element>();
  private readonly sections: Element[] = [];
  private pageColour: string | undefined;
  private pageShown = false;
  /** Each revision author's first mark (part, element) and the dates of their marks. */
  private readonly authors = new Map<string, { part: string; first: Element; dates: string[] }>();
  private readonly selectedCache = new Map<Element, boolean>();
  private readonly runsWithText = new Map<Element, Element[]>();
  /** The image parts met through a picture (D21): the part's finding, or undefined where it gave none, so each is read once. */
  private readonly images = new Map<string, InspectFound | undefined>();
  /** For an image finding: the pictures showing the part so far, its lines, and the first picture's raster copy. */
  private readonly imageInfo = new Map<string, { pictures: number; texts: number; raster: string | undefined }>();
  /** Embedded faces by font name (lower case) and style, each face's part, and those some character is drawn in, with the characters drawn. */
  private readonly faces = new Map<string, InspectFace>();
  private readonly facePart = new Map<InspectFace, string>();
  private readonly usedFaces = new Map<string, { part: string; count: number; name: string }>();
  /** The face tests, once a face is read. */
  private glyphs: Glyphs | undefined;

  constructor(private readonly store: InspectStore, private readonly run: InspectRun, private readonly depth: number,
    baseNeeds: Iterable<string>) {
    this.chain = store.chain;
    this.baseNeeds = new Set(baseNeeds);
  }

  private add(f: InspectFound): InspectFound {
    for (const n of this.baseNeeds) f.needs.add(n);
    f.store = this.store;
    this.run.add(f);
    return f;
  }

  private found(kind: string, part: string, path: string, excerpt: string, needs: Iterable<string>, anchor: Element | undefined): InspectFound {
    const f = new InspectFound(kind, this.chain, part, path, excerpt, needs);
    f.anchor = anchor;
    return f;
  }

  private path(part: string, e: Element): string {
    return this.store.path(part, e);
  }

  /** An element's path in the story being walked. */
  private at(e: Element): string {
    return this.store.path(this.part, e);
  }

  private loc(part: string, path: string): string {
    return this.store.location(part, path);
  }

  // --- the package --------------------------------------------------------------------------------

  async walk(): Promise<void> {
    // a global stop leaves this package on the stack, so that what it has not inspected is listed
    this.run.walking.push(this.store);
    this.main = await this.store.main();
    if (this.main !== undefined) {
      const st = await this.store.byType(this.main, '/styles');
      this.styles = new InspectStyles(st.length === 0 ? undefined : await this.store.xml(st[0]!));
      const ctype = this.store.contentType(this.main) ?? '';
      const word = ctype.includes('wordprocessingml') || ctype.includes('ms-word');
      await this.activeFirst(word);
      if (word) await this.word();
      else if (ctype.includes('spreadsheetml')) await this.workbook(this.main);
      else if (ctype.includes('presentationml')) await this.presentation(this.main);
      await this.inventory();
    }
    this.run.walking.pop();
  }

  /**
   * A WordprocessingML package's own kinds: every stored story before any selection (the main document, each header and
   * footer, used or not, each note and comment, referenced or not, the glossary's entries), then the revision authors, the
   * settings' kinds, each embedded face a character is drawn in, and every integer out of Word's range.
   */
  private async word(): Promise<void> {
    const main = this.main!;
    const doc = await this.store.xml(main);
    if (doc === undefined) return;
    const st = await this.store.byType(main, '/settings');
    const settings = st.length === 0 ? undefined : await this.store.xml(st[0]!);
    if (settings !== undefined && child(settings, W, 'displayBackgroundShape') !== undefined) {
      this.pageShown = isOn(child(settings, W, 'displayBackgroundShape'));
    }
    await this.readProperties();
    const bg = child(doc, W, 'background');
    // the colour Word draws: its theme reference where it has one (CR-034)
    if (bg !== undefined) this.pageColour = this.colour(w(bg, 'color'), w(bg, 'themeColor'), w(bg, 'themeTint'), w(bg, 'themeShade'));
    await this.loadFaces();
    await this.loadBindings();
    // the sections, and the header and footer parts they use
    const used = new Map<string, string>();
    for (const sp of iter(doc, W, 'sectPr')) {
      this.sections.push(sp);
      for (const ref of refs(sp)) {
        const t = await this.store.target(main, attr(ref, R, 'id'));
        if (t !== undefined) used.set(t, is(ref, W, 'headerReference') ? 'header' : 'footer');
      }
    }
    const reach = new Map<string, Set<string>>();
    const ranks = new Map<string, number[]>();
    const commentRefs = new Set<string | undefined>();
    this.collectReferences(main, doc, 'main', reach, ranks, commentRefs);
    const headersFooters = [...await this.store.byType(main, '/header'), ...await this.store.byType(main, '/footer')];
    for (const p of headersFooters) {
      const x = await this.store.xml(p);
      if (x !== undefined) this.collectReferences(p, x, used.get(p), reach, ranks, commentRefs);
    }
    // a comment anchored in a note is anchored
    for (const kind of ['/footnotes', '/endnotes']) {
      for (const p of await this.store.byType(main, kind)) {
        const x = await this.store.xml(p);
        if (x !== undefined) this.collectReferences(p, x, undefined, reach, ranks, commentRefs);
      }
    }

    await this.story(main, doc, new Set(), 'main');
    this.store.done.add(main);
    for (const p of [...new Set(headersFooters)].sort(compareStrings)) {
      const x = await this.store.xml(p);
      if (x === undefined) continue;
      const story = used.get(p);
      if (story !== undefined) {
        const f = this.add(this.found(InspectFinding.HEADER_FOOTER, p, '', this.text(x), [story === 'header' ? Needs.HEADERS : Needs.FOOTERS], x));
        await this.story(p, x, new Set(f.needs), story);
      } else {
        this.add(this.found(InspectFinding.STORY_UNUSED, p, '', this.text(x), [Needs.NEVER], x));
        await this.story(p, x, new Set([Needs.NEVER]), 'unused');
      }
      this.store.done.add(p);
    }
    for (const kind of ['footnote', 'endnote']) {
      for (const p of await this.store.byType(main, `/${kind}s`)) {
        const x = await this.store.xml(p);
        if (x === undefined) continue;
        this.part = p;
        for (const note of children(x, W, kind)) {
          const t = w(note, 'type');
          if (t !== undefined && t !== 'normal') continue;
          const best = reach.get(`${kind} ${w(note, 'id')}`);
          if (best === undefined) {
            this.add(this.found(InspectFinding.STORY_UNUSED, p, this.path(p, note), this.text(note), [Needs.NEVER], note));
            await this.story(p, note, new Set([Needs.NEVER]), 'unused');
          } else {
            // read through its best reference: what reading that reference needs
            const n = new Set([Needs.NOTES, ...best]);
            this.add(this.found(InspectFinding.NOTE, p, this.path(p, note), this.text(note), n, note));
            await this.story(p, note, n, 'note');
          }
        }
        this.store.done.add(p);
      }
    }
    for (const p of await this.store.byType(main, '/comments')) {
      const x = await this.store.xml(p);
      if (x === undefined) continue;
      for (const c of children(x, W, 'comment')) {
        if (commentRefs.has(w(c, 'id'))) {
          const f = this.add(this.found(InspectFinding.COMMENT, p, this.path(p, c), this.text(c), [Needs.COMMENTS], c));
          f.summary = w(c, 'author') ?? '';
          await this.story(p, c, new Set([Needs.COMMENTS]), 'comment');
        } else {
          this.add(this.found(InspectFinding.STORY_UNUSED, p, this.path(p, c), this.text(c), [Needs.NEVER], c));
          await this.story(p, c, new Set([Needs.NEVER]), 'unused');
        }
      }
      this.store.done.add(p);
    }
    for (const p of await this.store.byType(main, '/glossaryDocument')) {
      const x = await this.store.xml(p);
      if (x === undefined) continue;
      for (const dp of iter(x, W, 'docPart')) {
        const body = child(dp, W, 'docPartBody');
        this.add(this.found(InspectFinding.GLOSSARY, p, this.path(p, dp), this.text(body), [Needs.GLOSSARY], dp));
        if (body !== undefined) await this.story(p, body, new Set([Needs.GLOSSARY]), 'glossary');
      }
      this.store.done.add(p);
    }
    for (const [author, a] of this.authors) {
      const f = this.add(this.found(InspectFinding.REVISION_AUTHOR, a.part, this.path(a.part, a.first), author,
        [Needs.VIEW_MARKUP, Needs.MARKUP_DETAIL], a.first));
      f.subject = author;
      if (a.dates.length > 0) {
        const sorted = [...a.dates].sort(compareStrings);
        f.summary = `${sorted[0]} to ${sorted[sorted.length - 1]}`;
      }
    }
    if (settings !== undefined) {
      const sp = st[0]!;
      const dv = child(settings, W, 'docVars');
      if (dv !== undefined && children(dv).length > 0) {
        const vals = children(dv, W, 'docVar').map((d) => w(d, 'val') ?? '');
        this.add(this.found(InspectFinding.DOC_VARS, sp, this.path(sp, dv), vals.join('\n'), [Needs.NEVER], dv));
      }
      this.place(`${sp}#updateFields`); // found first (activeFirst)
      const rs = child(settings, W, 'rsids');
      if (rs !== undefined) {
        const f = this.add(this.found(InspectFinding.RSIDS, sp, this.path(sp, rs), '', [Needs.NEVER], rs));
        f.summary = String(children(rs).length);
      }
    }
    for (const u of this.usedFaces.values()) {
      const f = this.add(this.found(InspectFinding.FONT_EMBEDDED, u.part, '', '', [Needs.NEVER], undefined));
      f.subject = u.name;
      f.summary = `${u.name}: ${u.count} ${u.count === 1 ? 'character' : 'characters'}`;
    }
    await this.walkRanges();
  }

  /**
   * docx4j CR-066 D6 (its section 10): every integer attribute outside the width Word stores it in, in every
   * WordprocessingML XML part of the package (the main document first, then the rest by part name), every branch of an
   * `mc:AlternateContent` included; one `value.out_of_range` finding per attribute occurrence (a run's property merging
   * into the same finding in the run before it, as every run kind does, so that run splitting does not count), its
   * summary the ports' shared fields.
   */
  private async walkRanges(): Promise<void> {
    const main = this.main!;
    const parts = [main];
    for (const p of this.store.partNames()) {
      if (p === main) continue;
      const ctype = this.store.contentType(p);
      if (ctype === undefined || !ctype.endsWith('+xml')) continue;
      if (!ctype.includes('wordprocessingml') && !ctype.includes('ms-word')) continue;
      parts.push(p);
    }
    for (const p of parts) {
      const root = await this.store.xml(p);
      if (root === undefined) continue;
      let lastRun: Element | undefined;
      let lastSummary: string | undefined;
      for (const [e, summary] of InspectRanges.findings(root)) {
        // a run's property in the run after one with the same finding is the same finding (CR-050 section 2.4: run
        // splitting does not count), as for every run kind; a paragraph's or a style's never merges
        const r = ancestorOrSelf(e, W, 'r');
        if (r !== undefined && lastRun !== undefined && summary === lastSummary && adjacentRuns(lastRun, r)) continue;
        lastRun = r;
        lastSummary = r === undefined ? undefined : summary;
        const f = this.add(this.found(InspectRanges.KIND, p, this.path(p, e), '', [Needs.NEVER], e));
        f.summary = summary;
        // its subject, the harness's selector: the part, the attribute and the value (unique per fixture case)
        const attribute = summary.substring('attribute='.length, summary.indexOf(';'));
        const v = summary.indexOf('; value=') + '; value='.length;
        f.subject = `${this.chain.length === 0 ? '' : `${this.chain.join('>')}>`}${p} ${attribute}=${summary.substring(v, summary.indexOf(';', v))}`;
      }
    }
  }

  /**
   * A story's note and comment references. The text model reads a note through a reference it reads: in the main
   * document, or in a header or footer a section uses (`story` undefined for one none does, whose references reach no
   * note), where the reference itself is read. Each reference needs what reading it needs: its story's option, its
   * revision's view, a text box, hidden text, a table of contents, a stale control's surface; one in an unselected branch
   * reaches nothing. `reach` keeps, for each note, its best reference's needs (`reachRank`).
   */
  private collectReferences(p: string, root: Element, story: string | undefined, reach: Map<string, Set<string>>,
    ranks: Map<string, number[]>, comments: Set<string | undefined>): void {
    if (story !== undefined) {
      const savedPart = this.part;
      const savedToc = this.tocRuns;
      this.part = p;
      this.tocRuns = this.tocSpans(root);
      const base = story === 'header' ? [Needs.HEADERS] : story === 'footer' ? [Needs.FOOTERS] : [];
      for (const e of iter(root, W, 'footnoteReference', W, 'endnoteReference')) {
        let n = this.contextNeeds(e, root, base);
        if (n.has(Needs.NEVER)) continue;
        const r = ancestor(e, W, 'r');
        if (r !== undefined) n = hiddenNeeds(n, this.hiddenViews(paragraphOf(r), r));
        const key = `${is(e, W, 'footnoteReference') ? 'footnote' : 'endnote'} ${w(e, 'id')}`;
        const rank = reachRank(n, story);
        const was = ranks.get(key);
        if (was === undefined || compareRanks(rank, was) < 0) {
          ranks.set(key, rank);
          reach.set(key, n);
        }
      }
      this.part = savedPart;
      this.tocRuns = savedToc;
    }
    for (const e of iter(root, W, 'commentReference', W, 'commentRangeStart')) comments.add(w(e, 'id'));
  }

  // --- text ---------------------------------------------------------------------------------------

  /** The runs whose nearest paragraph is `p`, in document order. */
  private ownRunsAll(p: Element): Element[] {
    return iter(p, W, 'r', M, 'r').filter((r) => paragraphOf(r) === p);
  }

  /** A run's display text: its stored text but a field's instruction, unless it is in no field's code. */
  private displayText(r: Element): string {
    return runTextOf(r, (e) => this.shownCode.has(e));
  }

  private ownRuns(p: Element): Element[] {
    return this.ownRunsAll(p).filter((r) => !this.unselectedBetween(r, p));
  }

  /**
   * An element's text: each paragraph's display text (selected branches), paragraphs joined by LF; an element inside a
   * paragraph (a branch, a control's content) its runs' display text.
   */
  private text(el: Element | undefined): string {
    if (el === undefined) return '';
    const candidates = iter(el, W, 'p');
    if (candidates.length === 0) {
      let sb = '';
      for (const t of iter(el, W, 't', W, 'delText', M, 't', W, 'sym')) {
        if (this.unselectedBetween(t, el)) continue;
        if (is(t, W, 'sym')) {
          const cp = symbol(t);
          if (cp >= 0) sb += String.fromCodePoint(cp);
        } else {
          sb += (t as Element).textContent ?? '';
        }
      }
      return sb;
    }
    const paras: string[] = [];
    for (const p of candidates) {
      if (this.unselectedBetween(p, el)) continue;
      paras.push(this.ownRuns(p).map((r) => this.displayText(r)).join(''));
    }
    return paras.join('\n');
  }

  /** Whether an element lies in a branch its `mc:AlternateContent` does not select, below `top`. */
  private unselectedBetween(el: Element, top: Element): boolean {
    for (let a = parent(el); a !== undefined; a = parent(a)) {
      if (a === top) return false;
      if ((is(a, MC, 'Choice') || is(a, MC, 'Fallback')) && !this.selected(a)) return true;
    }
    return false;
  }

  /**
   * Whether the text model selects this branch (REQ-302): by its tree object's `mcBranchOf` rule (the first `mc:Choice`
   * whose `Requires` names only understood namespaces, by URI, else the `mc:Fallback`, else nothing), else, for a branch
   * the marshal didn't link, by the declarations in scope on the snapshot, else the objects package's table.
   */
  private selected(branch: Element): boolean {
    const known = this.selectedCache.get(branch);
    if (known !== undefined) return known;
    const ac = parent(branch);
    const acObject = this.store.jaxb(ac) as { TYPE_NAME?: string; choice?: unknown[]; fallback?: unknown } | undefined;
    const branchObject = this.store.jaxb(branch);
    let s: boolean;
    if (acObject !== undefined && acObject.TYPE_NAME === 'org_docx4j_mce.AlternateContent' && branchObject !== undefined) {
      const chosen = (acObject.choice ?? []).find((c) => {
        const required = requiresNamespaces(c as Parameters<typeof requiresNamespaces>[0]);
        return required.length > 0 && required.every((uri) => uri !== undefined && UNDERSTOOD_NAMESPACES.has(uri));
      }) ?? acObject.fallback;
      s = chosen === branchObject;
    } else {
      let chosen: Element | undefined;
      for (const c of children(ac, MC, 'Choice')) {
        const req = attr(c, null, 'Requires');
        if (req === undefined || javaTrim(req) === '') continue;
        const all = javaTrim(req).split(/\s+/).every((p) => {
          const uri = c.lookupNamespaceURI(p) ?? PREFIX_TABLE.get(p);
          return uri !== undefined && uri !== '' && UNDERSTOOD_NAMESPACES.has(uri);
        });
        if (all) {
          chosen = c;
          break;
        }
      }
      chosen ??= child(ac, MC, 'Fallback'); // and else nothing (REQ-305)
      s = chosen === branch;
    }
    this.selectedCache.set(branch, s);
    return s;
  }

  // --- a story ------------------------------------------------------------------------------------

  private async story(p: string, root: Element, needs: ReadonlySet<string>, kind: string): Promise<void> {
    this.part = p;
    this.storyKind = kind;
    this.tocRuns = this.tocSpans(root);
    this.pairFields(root);
    this.walkBranches(p, root, needs);
    this.walkParagraphs(p, root, needs);
    this.walkFields(p, root, needs);
    await this.walkDrawings(p, root, needs);
    this.walkControls(p, root, needs);
    this.walkRevisions(p, root, needs);
    this.walkCollapsed(p, root, needs);
  }

  /** The runs of every TOC field, begin to end, its result and nested fields included (REQ-520: `toc: true`). */
  private tocSpans(root: Element): Set<Element> {
    const runs = iter(root, W, 'r');
    const spans = new Set<Element>();
    const stack: { start: number; code: string }[] = [];
    for (let i = 0; i < runs.length; i++) {
      for (const c of children(runs[i]!)) {
        if (is(c, W, 'fldChar')) {
          const t = w(c, 'fldCharType');
          if (t === 'begin') {
            stack.push({ start: i, code: '' });
          } else if (t === 'end' && stack.length > 0) {
            const f = stack.pop()!;
            const words = javaTrim(f.code).split(/[ \t\n\x0B\f\r]+/);
            if (words.length > 0 && words[0]!.toUpperCase() === 'TOC') for (const r of runs.slice(f.start, i + 1)) spans.add(r);
          }
        } else if ((is(c, W, 'instrText') || is(c, W, 'delInstrText')) && stack.length > 0) {
          stack[stack.length - 1]!.code += (c as Element).textContent ?? '';
        }
      }
    }
    return spans;
  }

  /** What the containers between an element and the story's root need (REQ-905). */
  private contextNeeds(el: Element, top: Element, needs: Iterable<string>): Set<string> {
    const n = new Set(needs);
    let inserted = false, deleted = false;
    for (let a: Element | undefined = el; a !== undefined; a = parent(a)) {
      if (a === top) break;
      if (is(a, W, 'r') && this.tocRuns.has(a)) n.add(Needs.TOC);
      if ((is(a, MC, 'Choice') || is(a, MC, 'Fallback')) && !this.selected(a)) n.add(Needs.NEVER);
      else if (is(a, W, 'ins') || is(a, W, 'moveTo')) inserted = true;
      else if (is(a, W, 'del') || is(a, W, 'moveFrom')) deleted = true;
      else if (is(a, W, 'tr')) {
        // a row's own mark: Accept All removes a deleted row, Reject All an inserted one
        const pr = child(a, W, 'trPr');
        if (child(pr, W, 'del') !== undefined) deleted = true;
        if (child(pr, W, 'ins') !== undefined) inserted = true;
      } else if (is(a, W, 'tc')) {
        const pr = child(a, W, 'tcPr');
        if (child(pr, W, 'cellDel') !== undefined) deleted = true;
        if (child(pr, W, 'cellIns') !== undefined) inserted = true;
      } else if (is(a, W, 'sdtContent')) {
        const sdt = parent(a);
        if (sdt !== undefined && this.stale.has(sdt)) n.add(Needs.SURFACE);
        if (isOn(child(child(sdt, W, 'sdtPr'), W, 'showingPlcHdr'))) n.add(Needs.PLACEHOLDERS);
      } else if (is(a, W, 'txbxContent') || is(a, V, 'textpath')) n.add(Needs.TEXT_BOXES);
    }
    // deleted inside an insertion: the markup view only; inserted: not the original view (REQ-905)
    if (deleted) n.add(inserted ? Needs.VIEW_MARKUP : Needs.VIEW_ORIGINAL);
    else if (inserted) n.add(Needs.NOT_ORIGINAL);
    return n;
  }

  private walkBranches(p: string, root: Element, needs: ReadonlySet<string>): void {
    for (const ac of iter(root, MC, 'AlternateContent')) {
      if (this.unselectedBetween(ac, root)) continue; // the outermost unselected branch is the finding
      for (const b of children(ac)) {
        if ((!is(b, MC, 'Choice') && !is(b, MC, 'Fallback')) || this.selected(b)) continue;
        this.add(this.found(InspectFinding.MCE_BRANCH, p, this.at(b), this.text(b), plus(this.contextNeeds(b, root, needs), Needs.NEVER), b));
      }
    }
  }

  // --- paragraphs: hidden, formatting, characters ---------------------------------------------------

  private walkParagraphs(p: string, root: Element, needs: ReadonlySet<string>): void {
    for (const para of iter(root, W, 'p')) {
      const pneeds = this.contextNeeds(para, root, needs);
      const runs: Element[] = [];
      const texts: string[] = [];
      for (const r of this.ownRunsAll(para)) {
        const t = this.displayText(r);
        if (t === '') continue;
        runs.push(r);
        texts.push(t);
      }
      const markHidden = on(prop(this.markLayers(para), 'vanish')) === true;
      const hiddenRuns = new Map<Element, ReadonlySet<InspectView>>();
      let allHidden = runs.length > 0;
      for (const r of runs) {
        const views = this.hiddenViews(para, r);
        hiddenRuns.set(r, views);
        allHidden &&= views.has('markup');                             // as the file is now
      }
      const whole = markHidden && allHidden;
      if (whole) {
        // the views that show none of it: each run hidden there, or taken out of the view by its revision
        const none = new Set(INSPECT_VIEWS.filter((v) => runs.every((r) => hiddenRuns.get(r)!.has(v) || outOfView(this.contextNeeds(r, root, needs), v))));
        this.add(this.found(InspectFinding.PARAGRAPH_HIDDEN, p, this.at(para), texts.join(''), hiddenNeeds(pneeds, none), para));
      }
      const groups = new Map<string, InspectFound[]>();
      for (let k = 0; k < runs.length; k++) {
        const r = runs[k]!;
        const t = codePointsOf(texts[k]!);
        const rn = this.contextNeeds(r, root, needs);
        const layers = this.layers(para, r);
        const views = hiddenRuns.get(r)!;
        const inner = hiddenNeeds(rn, views);
        if (views.has('markup') && !whole) this.emitRun(groups, InspectFinding.TEXT_HIDDEN, r, t, 0, t.length, inner, [], undefined);
        if (on(prop(layers, 'webHidden')) === true) this.emitRun(groups, InspectFinding.TEXT_WEB_HIDDEN, r, t, 0, t.length, inner, [], undefined);
        if (!allSpace(t)) {
          const nb = this.nearBackground(para, r, layers);
          if (nb !== undefined) {
            if (!nb.decided) {
              this.run.undecide(InspectReason.BACKGROUND_INDETERMINATE, this.loc(p, this.at(r)));
            } else if (nb.near) {
              this.emitRun(groups, InspectFinding.TEXT_NEAR_BACKGROUND, r, t, 0, t.length, inner, [nb.colour, nb.background ?? null],
                nb.page && !this.pageShown ? 'indeterminate' : undefined);
            }
          }
          const small = tiny(t, layers);
          if (small !== undefined) this.emitRun(groups, InspectFinding.TEXT_TINY, r, t, 0, t.length, inner, [small], undefined);
        }
        this.charKind(groups, InspectFinding.CHARS_ZERO_WIDTH, r, t, inner, 'zero_width', layers);
        this.charKind(groups, InspectFinding.CHARS_TAG, r, t, inner, 'tag', layers);
        this.charKind(groups, InspectFinding.CHARS_BIDI, r, t, inner, 'bidi', layers);
        this.charKind(groups, InspectFinding.CHARS_PRIVATE_USE, r, t, inner, 'private_use', layers);
        this.fontTests(groups, r, t, layers, inner);
      }
      if (!whole) this.formattingJoins(groups, p, para, root, needs);
      for (const g of groups.values()) for (const f of g) this.add(f);
    }
  }

  /**
   * `text.formatting_join` (WD 9.2; docx4j CR-069 phase 4): a struck (`w:strike`, `w:dstrike`) or raised or lowered
   * (`w:vertAlign`) run meeting its neighbour at a digit|digit boundary with nothing between, the two differing in that
   * formatting, so that the plain text forms a number the page does not show (`1.3161.335`, `48,2103`). The paragraph's
   * runs are taken as the default plain text joins them: a hidden run, a deleted one and one in an unselected branch leave
   * no text; a tab, a break, a hyphen Word draws, a note's reference, a picture or an equation is a separator; a field's
   * characters and instruction are neither. A letter's boundary (`H2O`, `x2`, `1st`) never fires (CR-069 D6). The excerpt
   * and the range are the joined token, from the boundary to a space or a separator either side, one finding a token; the
   * requirements are both runs'.
   */
  private formattingJoins(groups: Map<string, InspectFound[]>, p: string, para: Element, root: Element, needs: ReadonlySet<string>): void {
    const runs: Element[] = [];
    const seqs: number[][] = [];
    for (const r of this.ownRuns(para)) {
      if (is(r, M, 'r')) {
        runs.push(r);
        seqs.push([SEPARATOR]);
        continue;
      }
      if (on(prop(this.layers(para, r), 'vanish')) === true) continue;
      const rn = this.contextNeeds(r, root, needs);
      if (rn.has(Needs.VIEW_ORIGINAL) || rn.has(Needs.VIEW_MARKUP)) continue; // deleted
      const seq = plainSequence(r);
      if (seq.length === 0) continue;
      runs.push(r);
      seqs.push(seq);
    }
    let lastFrom = -1, lastStart = -1;
    for (let k = 1; k < runs.length; k++) {
      const a = seqs[k - 1]!, b = seqs[k]!;
      if (!digit(a[a.length - 1]!) || !digit(b[0]!)) continue;
      const left = runs[k - 1]!, right = runs[k]!;
      if (this.setApart(para, left) === this.setApart(para, right)) continue;
      // the token: from the boundary back, and on, to a space or a separator
      let fromRun = k - 1, from = a.length - 1;
      for (;;) {
        const r = from > 0 ? fromRun : fromRun - 1;
        const i = from > 0 ? from - 1 : r < 0 ? -1 : seqs[r]!.length - 1;
        if (r < 0 || seqs[r]![i] === SEPARATOR || isSpace(seqs[r]![i]!)) break;
        fromRun = r;
        from = i;
      }
      let toRun = k, to = 0;
      for (;;) {
        const r = to < seqs[toRun]!.length - 1 ? toRun : toRun + 1;
        const i = r === toRun ? to + 1 : 0;
        if (r >= seqs.length || seqs[r]![i] === SEPARATOR || isSpace(seqs[r]![i]!)) break;
        toRun = r;
        to = i;
      }
      const start = displayIndex(seqs[fromRun]!, from);
      if (fromRun === lastFrom && start === lastStart) continue; // the token's finding is made
      lastFrom = fromRun;
      lastStart = start;
      const token: number[] = [];
      for (let r = fromRun; r <= toRun; r++) {
        const s = seqs[r]!;
        for (let i = r === fromRun ? from : 0; i <= (r === toRun ? to : s.length - 1); i++) token.push(s[i]!);
      }
      const n = this.contextNeeds(left, root, needs);
      for (const x of this.contextNeeds(right, root, needs)) n.add(x);
      const f = this.found(InspectFinding.TEXT_FORMATTING_JOIN, p, this.at(runs[fromRun]!), fromCodePoints(token), n, right);
      f.start = start;
      if (toRun !== fromRun) f.endPath = this.at(runs[toRun]!);
      f.end = displayIndex(seqs[toRun]!, to) + 1;
      f.struckApart = new Set(INSPECT_VIEWS);
      f.setApart = new Set(INSPECT_VIEWS);
      for (let r = fromRun; r < toRun; r++) {
        const x = seqs[r]!, y = seqs[r + 1]!;
        if (!digit(x[x.length - 1]!) || !digit(y[0]!) || this.setApart(para, runs[r]!) === this.setApart(para, runs[r + 1]!)) continue;
        for (const v of INSPECT_VIEWS) {
          const one = this.layers(para, runs[r]!, v), other = this.layers(para, runs[r + 1]!, v);
          if (struck(one) === struck(other)) f.struckApart.delete(v);
          if (setApart(one) === setApart(other)) f.setApart.delete(v);
        }
      }
      const list = groups.get(InspectFinding.TEXT_FORMATTING_JOIN);
      if (list === undefined) groups.set(InspectFinding.TEXT_FORMATTING_JOIN, [f]);
      else list.push(f);
    }
  }

  /** What sets a run apart for `text.formatting_join`: struck, once or twice, and its vertical alignment. */
  private setApart(para: Element, r: Element): string {
    return setApart(this.layers(para, r));
  }

  private charKind(groups: Map<string, InspectFound[]>, kind: string, r: Element, t: readonly number[], needs: ReadonlySet<string>,
    test: CharTest, layers: readonly Element[]): void {
    let first = -1, last = -1;
    for (let i = 0; i < t.length; i++) {
      const c = t[i]!;
      let hit: boolean;
      switch (test) {
        case 'zero_width': hit = (c >= 0x200b && c <= 0x200f) || c === 0x2060 || c === 0xfeff; break;
        case 'tag': hit = c >= 0xe0000 && c <= 0xe007f; break;
        case 'bidi': hit = (c >= 0x202a && c <= 0x202e) || (c >= 0x2066 && c <= 0x2069); break;
        default: hit = privateUse(c) && !symbolFont(this.fontOf(r, c, layers));
      }
      if (!hit) continue;
      if (first < 0) first = i;
      last = i;
    }
    if (first >= 0) this.emitRun(groups, kind, r, t, first, last + 1, needs, [], undefined);
  }

  /**
   * A run finding, merged with the previous one of its kind when the runs are adjacent in one paragraph and every
   * attribute the finding reports is equal (INSPECTION.md, "Identity").
   */
  private emitRun(groups: Map<string, InspectFound[]>, kind: string, r: Element, t: readonly number[], start: number, end: number,
    needs: ReadonlySet<string>, attrs: readonly unknown[], visible: InspectVisible | undefined): void {
    let list = groups.get(kind);
    if (list === undefined) groups.set(kind, list = []);
    let f = list.length === 0 ? undefined : list[list.length - 1];
    const para = paragraphOf(r);
    const index = this.runIndex(para, r);
    const key = JSON.stringify([attrs, [...needs].sort(), visible ?? null]);
    if (f !== undefined && f.attrs === key && f.para === para && f.lastIndex === index - 1) {
      f.endPath = this.at(r);
      f.end = end;
      f.texts.push([...t]);
      const firstText = f.texts[0]!;
      let sb = fromCodePoints(firstText, f.start ?? 0);
      for (let i = 1; i < f.texts.length - 1; i++) sb += fromCodePoints(f.texts[i]!);
      sb += fromCodePoints(t, 0, end);
      f.excerpt = sb;
      f.lastIndex = index;
      return;
    }
    f = this.found(kind, this.part, this.at(r), fromCodePoints(t, start, end), needs, r);
    f.start = start;
    f.end = end;
    if (visible !== undefined) f.visible = visible;
    f.attrs = key;
    f.para = para;
    f.lastIndex = index;
    f.texts.push([...t]);
    list.push(f);
  }

  private runIndex(para: Element | undefined, r: Element): number {
    if (para === undefined) return -10;
    let runs = this.runsWithText.get(para);
    if (runs === undefined) {
      runs = this.ownRunsAll(para).filter((x) => this.displayText(x) !== '');
      this.runsWithText.set(para, runs);
    }
    const i = runs.indexOf(r);
    return i < 0 ? -10 : i;
  }

  // --- property resolution ------------------------------------------------------------------------

  private paragraphStyle(p: Element | undefined): string | undefined {
    const ps = child(child(p, W, 'pPr'), W, 'pStyle');
    return ps !== undefined ? w(ps, 'val') : this.styles.defaultPara;
  }

  /*
   * A run's, a paragraph mark's and a paragraph's properties are the package's PropertyResolver's, as the text model reads
   * them (Extractor): ECMA-376-1 17.7.2's order, the toggle properties of 17.7.3 combined across the style levels, rFonts
   * and shd merged attribute by attribute, and in a table cell the table style's own properties and the conditional
   * formats the paragraph is under (CR-007). Each effective w:rPr or w:pPr is marshalled once, and is then the one layer
   * the walk's reads (`prop`) take. The styles part is read layer by layer, the last that sets a property winning, only
   * where the resolver can't be used: a package with no styles part (asking for a resolver would add one, WD REQ-204) or
   * one that can't be read, a style chain the resolver refuses, and a paragraph, run, row, cell or table the DOM has no
   * object for. docx4j 99112e16c (CR-050 phase 6); CR-036 section 5.4.
   */

  /** The resolver, the theme colours and the theme fonts' sources, read before the stories are walked (the walk is synchronous). */
  private async readProperties(): Promise<void> {
    const pkg = this.store.pkg;
    this.resolver = await resolverOf(pkg);
    let main: { themePart?: { readContents(): Promise<unknown> }; documentSettingsPart?: { readContents(): Promise<unknown> } } | undefined;
    try {
      main = (pkg as { getMainDocumentPart?: () => typeof main }).getMainDocumentPart?.();
    } catch {
      main = undefined;
    }
    try {
      if (this.resolver !== undefined) this.themeColors = this.resolver.getThemeColors();
      else if (main !== undefined) this.themeColors = await ThemeColors.of(pkg as unknown as OpcPackage);
    } catch {
      this.themeColors = undefined; // the values as stored
    }
    try {
      this.theme = (await main?.themePart?.readContents()) as dml.Theme | undefined;
      const settings = (await main?.documentSettingsPart?.readContents()) as wml.CTSettings | undefined;
      this.themeFontLang = settings?.themeFontLang ?? undefined;
    } catch {
      this.theme = undefined;
    }
  }

  /** A run's effective `w:rPr`, marshalled: in a cell, with its table's context; undefined where the resolver can't give it. */
  private resolvedRun(p: Element | undefined, r: Element | undefined): Element | undefined {
    if (this.resolver === undefined || p === undefined || r === undefined) return undefined;
    if (this.runProps.has(r)) return this.runProps.get(r);
    let out: Element | undefined;
    const po = this.store.jaxb(p), ro = this.store.jaxb(r);
    if (typeOf(po) === TYPE_P && (typeOf(ro) === TYPE_R || typeOf(ro) === TYPE_MATH_R)) {
      const pPr = (po as wml.P).pPr;
      const own = typeOf(ro) === TYPE_R ? (ro as wml.R).rPr : mathRPr(ro);
      try {
        out = this.marshalProps('rPr', this.resolver.getEffectiveRPr(own, pPr, this.cellContext(p, pPr)));
      } catch {
        out = undefined;
      }
    }
    this.runProps.set(r, out);
    return out;
  }

  /**
   * `resolvedRun` by the formatting a view of the text reads (WD REQ-408, REQ-905), where a tracked change bears on it: in
   * the original, what a tracked change of the run or the paragraph recorded; in the accepted and the original, the style of
   * the paragraph the text joins. Undefined where none does, the view being the file as it is now; or where it can't be
   * read so. docx4j `InspectWalk.layers(Element, Element, TextView)` (17.3.10; CR-036 section 5.7).
   */
  private resolvedRunIn(p: Element | undefined, r: Element | undefined, view: InspectView): Element | undefined {
    if (view === 'markup' || this.resolver === undefined || p === undefined || r === undefined) return undefined;
    const para = this.store.jaxb(p) as wml.P, run = this.store.jaxb(r) as wml.R;
    if (typeOf(para) !== TYPE_P || typeOf(run) !== TYPE_R) return undefined;
    const pPr = para.pPr, mark = pPr?.rPr;
    if (run.rPr?.rPrChange === undefined && pPr?.pPrChange === undefined
      && mark?.ins === undefined && mark?.del === undefined && mark?.moveFrom === undefined && mark?.moveTo === undefined) return undefined;
    try {
      const resolved = this.resolvedViewOf(p, view === 'accepted');
      const into = resolved.paragraphPropertiesOf(resolved.joinedInto(para));
      return this.marshalProps('rPr', this.resolver.getEffectiveRPr(resolved.runPropertiesOf(run), into, this.cellContext(p, into)));
    } catch {
      return undefined;
    }
  }

  /** The accepted or the original view of the part an element is in, over the tree the inspection read; made when a tracked change first asks for it. */
  private resolvedViewOf(e: Element, accepted: boolean): ResolvedView {
    const root = e.ownerDocument.documentElement!;
    let views = this.resolvedViews.get(root);
    if (views === undefined) this.resolvedViews.set(root, views = new Map());
    let view = views.get(accepted);
    if (view === undefined) {
      const stories = storiesOf(this.store.part(this.part), root.localName ?? '', this.store.treeOf(this.part), this.store.pkg);
      views.set(accepted, view = accepted ? ResolvedView.accepted(stories) : ResolvedView.original(stories));
    }
    return view;
  }

  /** The views a run is hidden in; as the file is now, the markup view. */
  private hiddenViews(p: Element | undefined, r: Element): ReadonlySet<InspectView> {
    return new Set(INSPECT_VIEWS.filter((v) => on(prop(this.layers(p, r, v), 'vanish')) === true));
  }

  /** A paragraph mark's effective `w:rPr`, marshalled; undefined where the resolver can't give it. */
  private resolvedMark(p: Element): Element | undefined {
    if (this.resolver === undefined) return undefined;
    if (this.markProps.has(p)) return this.markProps.get(p);
    let out: Element | undefined;
    const po = this.store.jaxb(p);
    if (typeOf(po) === TYPE_P) {
      const pPr = (po as wml.P).pPr;
      try {
        out = this.marshalProps('rPr', this.resolver.getEffectiveParagraphMarkRPr(pPr, this.cellContext(p, pPr)));
      } catch {
        out = undefined;
      }
    }
    this.markProps.set(p, out);
    return out;
  }

  /** A paragraph's effective `w:pPr`, marshalled; undefined where the resolver can't give it. */
  private resolvedParagraph(p: Element): Element | undefined {
    if (this.resolver === undefined) return undefined;
    if (this.paragraphProps.has(p)) return this.paragraphProps.get(p);
    let out: Element | undefined;
    const po = this.store.jaxb(p);
    if (typeOf(po) === TYPE_P) {
      const pPr = (po as wml.P).pPr;
      try {
        out = this.marshalProps('pPr', this.resolver.getEffectivePPr(pPr, this.cellContext(p, pPr)));
      } catch {
        out = undefined;
      }
    }
    this.paragraphProps.set(p, out);
    return out;
  }

  /**
   * Effective properties marshalled, through the runtime's own marshaller (synchronous; the context is built, since the
   * walk's parts were marshalled through it), with no report callbacks (a value out of Word's range is the parts'
   * `value.out_of_range` finding, not a report here) and only `w`'s prefix declared; each distinct value once.
   */
  private marshalProps(local: 'rPr' | 'pPr', props: object | undefined): Element | undefined {
    if (props === undefined) return undefined;
    let key: string | undefined;
    try {
      key = local + JSON.stringify(props, (k, v: unknown) => (k === 'PARENT' ? undefined : v));
    } catch {
      key = undefined;
    }
    if (key !== undefined && this.marshalled.has(key)) return this.marshalled.get(key);
    this.marshaller ??= getContextSync().createMarshaller({ namespacePrefixes: { [W]: 'w' } });
    const doc = this.marshaller.marshalDocument({ name: { namespaceURI: W, localPart: local, prefix: 'w' }, value: props } as Jsonix.TypedNamedValue);
    const el = doc.documentElement ?? undefined;
    if (key !== undefined) this.marshalled.set(key, el);
    return el;
  }

  /**
   * Where a paragraph sits in a table, for the resolver (CR-007): its nearest cell, that cell's row and table; undefined
   * outside a table, and in a text box, which takes none of its cell's table formatting (as `PropertyResolver.cellContextOf`
   * reads it).
   */
  private cellContext(p: Element, pPr: wml.PPr | undefined): CellContext | undefined {
    const cell = this.cellOf(p);
    return cell === undefined ? undefined : this.tableContext(cell.tbl).forParagraph(cell.tr, cell.tc, pPr);
  }

  /** The nearest cell's table, row and cell, not beyond a text box; undefined in no cell. Throws `Unlinked`. */
  private cellOf(p: Element): { tbl: wml.Tbl; tr: wml.Tr; tc: wml.Tc } | undefined {
    let tc: Element | undefined, tr: Element | undefined;
    for (let a = parent(p); a !== undefined; a = parent(a)) {
      if (is(a, W, 'txbxContent')) return undefined;
      if (tc === undefined) {
        if (is(a, W, 'tc')) tc = a;
      } else if (tr === undefined) {
        if (is(a, W, 'tr')) tr = a;
      } else if (is(a, W, 'tbl')) {
        const tbl = this.store.jaxb(a), row = this.store.jaxb(tr), cell = this.store.jaxb(tc);
        if (typeOf(tbl) !== TYPE_TBL || typeOf(row) !== TYPE_TR || typeOf(cell) !== TYPE_TC) throw new Unlinked();
        return { tbl: tbl as wml.Tbl, tr: row as wml.Tr, tc: cell as wml.Tc };
      }
    }
    return undefined;
  }

  /** A table's context, built once for the walk (a reading of its rows, which the resolver keeps none of). */
  private tableContext(tbl: wml.Tbl): TableContext {
    let t = this.tableContexts.get(tbl);
    if (t === undefined) this.tableContexts.set(tbl, t = this.resolver!.tableContext(tbl));
    return t;
  }

  /**
   * The rPr elements that apply to a run, weakest first: the run's effective `w:rPr` alone, where the resolver gives it;
   * else defaults, table style, paragraph style, character style, the run's own. `view`: by the formatting a view of the
   * text reads (`resolvedRunIn`); as the file is now, which the markup view reads, where it is left out.
   */
  private layers(p: Element | undefined, r: Element | undefined, view: InspectView = 'markup'): Element[] {
    const resolved = this.resolvedRunIn(p, r, view) ?? this.resolvedRun(p, r);
    if (resolved !== undefined) return [resolved];
    const layers: Element[] = [];
    if (this.styles.defaultRPr !== undefined) layers.push(this.styles.defaultRPr);
    const ts = this.tableStyle(p);
    if (ts !== undefined) for (const s of this.styles.chain(ts)) { const x = child(s, W, 'rPr'); if (x !== undefined) layers.push(x); }
    for (const s of this.styles.chain(this.paragraphStyle(p))) { const x = child(s, W, 'rPr'); if (x !== undefined) layers.push(x); }
    let rPr = r === undefined ? undefined : child(r, W, 'rPr');
    // the original view reads what a tracked change of the run recorded, with no resolver as with one
    const change = view === 'original' ? child(rPr, W, 'rPrChange') : undefined;
    if (change !== undefined) rPr = child(change, W, 'rPr');
    if (rPr !== undefined) {
      const rs = child(rPr, W, 'rStyle');
      if (rs !== undefined) for (const s of this.styles.chain(w(rs, 'val'))) { const x = child(s, W, 'rPr'); if (x !== undefined) layers.push(x); }
      layers.push(rPr);
    }
    return layers;
  }

  /** The rPr elements that apply to a paragraph's mark: its effective one alone, where the resolver gives it. */
  private markLayers(p: Element): Element[] {
    const resolved = this.resolvedMark(p);
    if (resolved !== undefined) return [resolved];
    const layers: Element[] = [];
    if (this.styles.defaultRPr !== undefined) layers.push(this.styles.defaultRPr);
    for (const s of this.styles.chain(this.paragraphStyle(p))) { const x = child(s, W, 'rPr'); if (x !== undefined) layers.push(x); }
    const x = child(child(p, W, 'pPr'), W, 'rPr');
    if (x !== undefined) layers.push(x);
    return layers;
  }

  /** A paragraph property in effect: the resolver's, else the last that sets it of docDefaults, the style's chain, the paragraph's own. */
  private pPrProp(p: Element, local: string): Element | undefined {
    const resolved = this.resolvedParagraph(p);
    if (resolved !== undefined) return child(resolved, W, local);
    let found: Element | undefined;
    if (this.styles.defaultPPr !== undefined && child(this.styles.defaultPPr, W, local) !== undefined) found = child(this.styles.defaultPPr, W, local);
    for (const s of this.styles.chain(this.paragraphStyle(p))) {
      const x = child(child(s, W, 'pPr'), W, local);
      if (x !== undefined) found = x;
    }
    const x = child(child(p, W, 'pPr'), W, local);
    if (x !== undefined) found = x;
    return found;
  }

  /** The fallback's table style: the nearest cell's table's `w:tblStyle`, as stored. */
  private tableStyle(p: Element | undefined): string | undefined {
    if (p === undefined) return undefined;
    const tc = ancestor(p, W, 'tc');
    if (tc === undefined) return undefined;
    const tbl = ancestor(tc, W, 'tbl');
    const ts = tbl === undefined ? undefined : child(child(tbl, W, 'tblPr'), W, 'tblStyle');
    return ts === undefined ? undefined : w(ts, 'val');
  }

  // --- colours ------------------------------------------------------------------------------------

  /**
   * The colour Word draws for a WordprocessingML colour's attributes, RRGGBB: its theme reference where it has one (the
   * value beside it a cache), tinted or shaded, else its value read as Word reads it (CR-008 phase 2, CR-015); undefined
   * for automatic, and for a value Word rejects.
   */
  private colour(val: string | undefined, theme: string | undefined, tint: string | undefined, shade: string | undefined): string | undefined {
    return WordColors.resolve(WordColors.normalise(val), theme, tint, shade, this.themeColors)?.toHex();
  }

  /** A shading element's colour and whether it is decided: an undefined colour for none. */
  private shading(shd: Element | undefined): [string | undefined, boolean] {
    if (shd === undefined) return [undefined, true];
    return shadingOf(w(shd, 'val'), this.colour(w(shd, 'fill'), w(shd, 'themeFill'), w(shd, 'themeFillTint'), w(shd, 'themeFillShade')),
      this.colour(w(shd, 'color'), w(shd, 'themeColor'), w(shd, 'themeTint'), w(shd, 'themeShade')));
  }

  /** A shading object's colour and whether it is decided. */
  private shadingOfObject(shd: wml.CTShd): [string | undefined, boolean] {
    return shadingOf(shd.val ?? undefined, this.colour(shd.fill ?? undefined, shd.themeFill ?? undefined, shd.themeFillTint ?? undefined, shd.themeFillShade ?? undefined),
      this.colour(shd.color ?? undefined, shd.themeColor ?? undefined, shd.themeTint ?? undefined, shd.themeShade ?? undefined));
  }

  /**
   * A cell's shading, for a paragraph in one (`[colour, decided]`), or undefined in none: the table style's own `w:tcPr`,
   * its conditional formats which apply to the cell in ECMA-376-1 17.7.6's order (CR-007), then the cell's own `w:tcPr`,
   * each over the one before.
   */
  private cellShading(p: Element): [string | undefined, boolean] | undefined {
    if (this.resolver !== undefined) {
      try {
        const cell = this.cellOf(p);
        if (cell === undefined) return undefined;
        const t = this.tableContext(cell.tbl);
        let shd: wml.CTShd | undefined = mergeShd(t.tableStyle.tcPr?.shd ?? undefined, undefined);
        for (const pr of t.applicable(t.forCell(cell.tr, cell.tc).conditions)) shd = mergeShd(pr.tcPr?.shd ?? undefined, shd);
        shd = mergeShd(cell.tc.tcPr?.shd ?? undefined, shd);
        return shd === undefined ? undefined : this.shadingOfObject(shd);
      } catch (e) {
        if (!(e instanceof Unlinked)) throw e;
        // the fallback below
      }
    }
    // the fallback: the cell's own shading, else the table style's whole-table one
    const tc = ancestor(p, W, 'tc');
    if (tc === undefined) return undefined;
    let s: [string | undefined, boolean] | undefined;
    const shd = child(child(tc, W, 'tcPr'), W, 'shd');
    if (shd !== undefined) s = this.shading(shd);
    const ts = this.tableStyle(p);
    if ((s === undefined || (s[0] === undefined && s[1])) && ts !== undefined) {
      for (const st of this.styles.chain(ts)) {
        const x = child(child(st, W, 'tcPr'), W, 'shd');
        if (x !== undefined) s = this.shading(x);
      }
    }
    return s;
  }

  /** Whether a run's colour is near its background: undefined for no colour to compare. */
  private nearBackground(p: Element, r: Element, layers: readonly Element[]):
    { decided: boolean; near: boolean; colour: string; background: string | undefined; page: boolean } | undefined {
    const colourEl = prop(layers, 'color');
    if (colourEl === undefined) return undefined;
    const colour = this.colour(w(colourEl, 'val'), w(colourEl, 'themeColor'), w(colourEl, 'themeTint'), w(colourEl, 'themeShade'));
    if (colour === undefined) return undefined;
    let background: string | undefined;
    let decided = true, page = false;
    const hl = prop(layers, 'highlight');
    const hlv = w(hl, 'val');
    if (hlv !== undefined && hlv !== 'none') background = HIGHLIGHT.get(hlv);
    if (background === undefined) [background, decided] = this.shading(prop(layers, 'shd'));
    if (background === undefined && decided) [background, decided] = this.shading(this.pPrProp(p, 'shd'));
    if (background === undefined && decided) {
      const s = this.cellShading(p);
      if (s !== undefined) [background, decided] = s;
    }
    if (background === undefined && decided) {
      const box = boxFill(r);
      if (box !== undefined) [background, decided] = box;
    }
    if (background === undefined && decided) {
      if (this.pageColour !== undefined) {
        background = this.pageColour;
        page = true;
      } else {
        background = WHITE;
      }
    }
    if (!decided) return { decided: false, near: false, colour, background: undefined, page: false };
    const ratio = contrast(colour, background);
    if (ratio === undefined) return undefined;
    return { decided: true, near: ratio < 1.5, colour, background, page };
  }

  /** The document's font name for a character (D17): a `w:sym`'s `w:font`, else the run's for the character's slot. */
  private fontOf(r: Element, c: number, layers: readonly Element[]): string | undefined {
    if (is(r, W, 'r')) {
      const sym = child(r, W, 'sym');
      if (sym !== undefined && symbol(sym) === c) return w(sym, 'font');
    }
    const f = prop(layers, 'rFonts');
    if (f === undefined) return undefined;
    const cs = on(prop(layers, 'cs')) === true || on(prop(layers, 'rtl')) === true;
    const lang = prop(layers, 'lang');
    const s = slot(c, cs, w(f, 'hint'), lang === undefined ? undefined : w(lang, 'eastAsia'));
    if (s === 'cs') return this.font(f, 'cs', 'cstheme');
    if (s === 'ascii') return this.font(f, 'ascii', 'asciiTheme');
    if (s === 'eastAsia') {
      const ea = this.font(f, 'eastAsia', 'eastAsiaTheme');
      if (ea !== undefined) return ea; // "eastAsia (or eastAsiaTheme) if defined", else hAnsi, as RunFontSelector reads it
    }
    return this.font(f, 'hAnsi', 'hAnsiTheme');
  }

  /** A slot of a `w:rFonts`: its theme font where it names one the theme gives (a theme reference wins over the name beside it, ECMA-376-1 17.3.2.26), else its name. */
  private font(rFonts: Element, slot: string, themeSlot: string): string | undefined {
    const theme = w(rFonts, themeSlot);
    const font = theme === undefined ? undefined : this.themeFont(theme);
    return font ?? w(rFonts, slot);
  }

  /**
   * A theme font (`minorHAnsi`, ...) as docx4j's `ThemePart.getFont` reads it (`themeFontOf`): the theme's major or minor
   * font for the script of the settings' `w:themeFontLang` where the theme lists one, else its latin, ea or cs typeface;
   * undefined without a theme part, or for a value that is none.
   */
  private themeFont(value: string): string | undefined {
    if (this.themeFonts.has(value)) return this.themeFonts.get(value);
    let font: string | undefined;
    try {
      font = THEME_FONTS.has(value) && this.theme !== undefined ? themeFontOf(this.theme, value as wml.STTheme, this.themeFontLang) : undefined;
      if (font !== undefined && font.trim() === '') font = undefined;
    } catch {
      font = undefined;
    }
    this.themeFonts.set(value, font);
    return font;
  }

  // --- embedded faces (D17, D18; CR-036 phase 3) ---------------------------------------------------

  /**
   * The font table's embedded faces (docx4j `loadFaces`), each a payload (REQ-907): de-obfuscated in a copy by its
   * `w:fontKey`, read with what `limit.total_bytes` has left as its allowance, and what it holds charged. A face past the
   * payload limit is skipped; one whose tables would pass the total stops the inspection; one that isn't TrueType is
   * `not_decoded`, any other fault `unreadable`. The reader and the tests are imported with the first face.
   */
  private async loadFaces(): Promise<void> {
    const ft = await this.store.byType(this.main, '/fontTable');
    if (ft.length === 0) return;
    const root = await this.store.xml(ft[0]!);
    if (root === undefined) return;
    for (const font of children(root, W, 'font')) {
      const name = w(font, 'name');
      if (name === undefined) continue;
      for (const style of EMBED_STYLES) {
        const e = child(font, W, style);
        if (e === undefined) continue;
        const p = await this.store.target(ft[0]!, attr(e, R, 'id'));
        const data = p === undefined ? undefined : await this.store.bytes(p);
        if (data === undefined) continue;
        const where = this.loc(p!, '');
        try {
          this.run.payload().add(data.length);
        } catch (x) {
          if (!(x instanceof InspectPayloadLimit)) throw x;
          this.run.skip(InspectReason.LIMIT_PAYLOAD_BYTES, where);
          continue;
        }
        const [{ InspectFace: Face, NotTrueType, OverBudget, deobfuscate }, glyphs] =
          await Promise.all([import('./InspectFace.mjs'), import('./InspectGlyphs.mjs')]);
        this.glyphs = glyphs;
        const face = deobfuscate(data, w(e, 'fontKey'));
        if (face === undefined) {
          this.run.skip(InspectReason.UNREADABLE, where);
          continue;
        }
        try {
          // what the face holds is charged to the total (REQ-907): a small face can map far more than its bytes
          const f = Face.read(face, this.run.limits.maxTotalBytes - this.run.totalBytes);
          this.run.charge(f.held);
          this.faces.set(`${name.toLowerCase()}|${style}`, f);
          this.facePart.set(f, p!);
        } catch (x) {
          if (x instanceof OverBudget) throw new InspectStop(InspectReason.LIMIT_TOTAL_BYTES);
          if (x instanceof InspectStop) throw x;
          this.run.skip(x instanceof NotTrueType ? InspectReason.NOT_DECODED : InspectReason.UNREADABLE, where);
        }
      }
    }
  }

  /** The embedded face a character in this font is drawn with, by the run's bold and italic (docx4j `face`). */
  private face(name: string | undefined, layers: readonly Element[]): InspectFace | undefined {
    if (name === undefined) return undefined;
    const b = on(prop(layers, 'b')) === true, i = on(prop(layers, 'i')) === true;
    const style = b && i ? 'embedBoldItalic' : b ? 'embedBold' : i ? 'embedItalic' : 'embedRegular';
    return this.faces.get(`${name.toLowerCase()}|${style}`);
  }

  /**
   * `font.glyph_blank` and `font.glyph_mismatch` (docx4j `fontTests`, D18): each character drawn in an embedded face it
   * maps, past `.notdef`, tested; a glyph with no outline for a character that draws something is blank; a letter or digit
   * the face draws as another (`mismatch`'s four tests) is a mismatch, but in a symbol font (D17). Every character drawn
   * in a face is counted for its `font.embedded`, mapped or not. One finding of each kind a run, from its first character
   * found to its last, the mismatch's summary naming each test that fired.
   */
  private fontTests(groups: Map<string, InspectFound[]>, r: Element, t: readonly number[], layers: readonly Element[],
    needs: ReadonlySet<string>): void {
    if (this.faces.size === 0) return;
    const g = this.glyphs!;
    let blankFirst = -1, blankLast = -1, mismatchFirst = -1, mismatchLast = -1;
    const tests = new Set<string>();
    for (let i = 0; i < t.length; i++) {
      const c = t[i]!;
      const name = this.fontOf(r, c, layers);
      const face = this.face(name, layers);
      if (face === undefined) continue;
      const p = this.facePart.get(face)!;
      let used = this.usedFaces.get(p);
      if (used === undefined) this.usedFaces.set(p, used = { part: p, count: 0, name: name! });
      used.count++;
      const glyph = face.glyph(c);
      if (glyph === undefined || glyph === 0) continue;
      if (!face.outline(glyph)) {
        if (!g.blankByDesign(c)) {
          if (blankFirst < 0) blankFirst = i;
          blankLast = i;
        }
        continue;
      }
      if (symbolFont(name)) continue;
      const test = g.mismatch(face, c, glyph, features(layers));
      if (test !== undefined) {
        if (mismatchFirst < 0) mismatchFirst = i;
        mismatchLast = i;
        tests.add(`${String.fromCodePoint(c)}: ${test}`);
      }
    }
    if (blankFirst >= 0) this.emitRun(groups, InspectFinding.FONT_GLYPH_BLANK, r, t, blankFirst, blankLast + 1, needs, [], undefined);
    if (mismatchFirst >= 0) {
      this.emitRun(groups, InspectFinding.FONT_GLYPH_MISMATCH, r, t, mismatchFirst, mismatchLast + 1, needs, [], undefined);
      const l = groups.get(InspectFinding.FONT_GLYPH_MISMATCH)!;
      const f = l[l.length - 1]!;
      const joined = [...tests].join('; ');
      f.summary = f.summary === '' ? joined : `${f.summary}; ${joined}`;
    }
  }

  // --- fields -------------------------------------------------------------------------------------

  /** The story's `w:fldChar`s that begin a field the file, as it is, doesn't end. */
  private noEnds: ReadonlySet<Element> = new Set();
  /** Those of them with no end in any view: no field, in Word or in an output, and nothing to report as one. */
  private noFields: ReadonlySet<Element> = new Set();
  /** The story's field instructions in no field's code: text, which Word shows and the text model reads (CR-012 section 36.9). */
  private shownCode: ReadonlySet<Element> = new Set();

  /** Pairs a story's field characters, each end closing the last field still open: `noEnds`, `noFields`, `shownCode` (docx4j's `pairFields`). */
  private pairFields(root: Element): void {
    const chars = iter(root, W, 'fldChar');
    const open: Element[] = [];
    for (const e of chars) {
      const t = w(e, 'fldCharType');
      if (t === 'begin') open.push(e);
      else if (t === 'end') open.pop();
    }
    this.noEnds = new Set(open);
    this.noFields = open.length > 0 ? this.inNoView(root, chars, open) : new Set();

    const shown = new Set<Element>();
    const fields: { code: boolean }[] = [];                            // those with an end in some view; one with none in the file stays, at the bottom
    let codes = 0;
    for (const e of iter(root, W, 'fldChar', W, 'instrText', W, 'delInstrText')) {
      if (!is(e, W, 'fldChar')) {
        if (codes === 0) shown.add(e);
        continue;
      }
      if (this.noFields.has(e)) continue;
      const t = w(e, 'fldCharType');
      if (t === 'begin') {
        fields.push({ code: true });
        codes++;
      } else if (fields.length > 0) {
        const f = fields[fields.length - 1]!;
        if (f.code) codes--;
        f.code = false;
        if (t === 'end') fields.pop();
      }
    }
    this.shownCode = shown;
  }

  /** Of the beginnings `open`, those a view reads and no view has an end for: as marked up, accepted and original, a text box, a note or a comment apart. */
  private inNoView(root: Element, chars: readonly Element[], open: readonly Element[]): Set<Element> {
    const read = new Set<Element>(), ended = new Set<Element>();
    const views = [new Map<Element, Element[]>(), new Map<Element, Element[]>(), new Map<Element, Element[]>()] as const;
    for (const e of chars) {
      const t = w(e, 'fldCharType');
      if (t !== 'begin' && t !== 'end') continue;
      const n = this.contextNeeds(e, root, []);
      if (n.has(Needs.NEVER)) continue;
      const story = ancestor(e, W, 'txbxContent', W, 'footnote', W, 'endnote', W, 'comment') ?? root;
      if (t === 'begin') read.add(e);
      views.forEach((view, v) => {
        if (v === 1 && (n.has(Needs.VIEW_ORIGINAL) || n.has(Needs.VIEW_MARKUP))) return;
        if (v === 2 && (n.has(Needs.NOT_ORIGINAL) || n.has(Needs.VIEW_MARKUP))) return;
        let stack = view.get(story);
        if (stack === undefined) view.set(story, stack = []);
        if (t === 'begin') stack.push(e);
        else if (stack.length > 0) ended.add(stack.pop()!);
      });
    }
    return new Set(open.filter((e) => read.has(e) && !ended.has(e)));
  }

  private walkFields(p: string, root: Element, needs: ReadonlySet<string>): void {
    interface Field { runs: Element[]; code: boolean }
    const add = (f: Field, r: Element): void => {
      if (f.code && f.runs[f.runs.length - 1] !== r) f.runs.push(r);
    };
    const stack: Field[] = [];                                         // the fields with an end
    // One with none keeps only the runs read while it is the innermost: with no separate it is in its code to the story's
    // end, and would take in the code of every field after it
    const unended: Field[] = [];
    for (const e of iter(root, W, 'fldChar', W, 'instrText', W, 'delInstrText', W, 'fldSimple')) {
      if (is(e, W, 'fldSimple')) {
        this.fieldFindings(p, this.at(e), undefined, '', undefined, w(e, 'instr') ?? '', plus(this.contextNeeds(e, root, needs), Needs.FIELD_CODES), e);
        continue;
      }
      const innermost = stack[stack.length - 1] ?? unended[unended.length - 1];
      if (is(e, W, 'fldChar')) {
        if (this.noFields.has(e)) continue;
        const t = w(e, 'fldCharType');
        if (t === 'begin') (this.noEnds.has(e) ? unended : stack).push({ runs: [], code: true });
        else if (t === 'separate' && innermost) innermost.code = false;
        else if (t === 'end' && stack.length > 0) this.codeFindings(p, root, stack.pop()!.runs, needs);
        continue;
      }
      const r = parent(e);
      if (r === undefined || this.shownCode.has(e)) continue;
      for (const f of stack) add(f, r);
      if (stack.length === 0 && innermost) add(innermost, r);
    }
    // no end in the file as it is, but one in a view of its tracked changes: a field there (docx4j CR-046 section 13)
    for (const f of unended) this.codeFindings(p, root, f.runs, needs);
  }

  /** The findings of a complex field whose code is these runs. */
  private codeFindings(p: string, root: Element, runs: readonly Element[], needs: ReadonlySet<string>): void {
    if (runs.length === 0) return;
    const first = runs[0]!, last = runs[runs.length - 1]!;
    this.fieldFindings(p, this.at(first), 0, last !== first ? this.at(last) : '', codePointsOf(runText(last)).length, runs.map(runText).join(''),
      plus(this.contextNeeds(first, root, needs), Needs.FIELD_CODES), first);
  }

  private fieldFindings(p: string, path: string, start: number | undefined, endPath: string, end: number | undefined, instr: string,
    needs: ReadonlySet<string>, el: Element): void {
    const at = (f: InspectFound): InspectFound => {
      f.start = start;
      f.endPath = endPath;
      f.end = end;
      return f;
    };
    this.add(at(this.found(InspectFinding.FIELD_CODE, p, path, instr, needs, el)));
    const parsed = parseField(instr);
    const k = parsed[0].toUpperCase();
    let f: InspectFound | undefined;
    if (EXTERNAL_FIELDS.includes(k)) {
      f = this.found(InspectFinding.FIELD_EXTERNAL, p, path, instr, needs, el);
    } else if (k === 'HYPERLINK' && parsed[1] !== undefined) {
      if (web(parsed[1])) {
        f = this.found(InspectFinding.HYPERLINK_WEB, p, path, parsed[1], needs, el);
        f.subject = parsed[1];
      } else {
        f = this.found(InspectFinding.FIELD_EXTERNAL, p, path, instr, needs, el);
      }
    }
    if (f !== undefined) this.add(at(f));
    // a field whose presence makes Word recompute the document's literal IFs on open, or on its PDF export (WD 0.41)
    const trigger = OPEN_TRIGGER_FIELDS.includes(k) ? this.found(InspectFinding.FIELDS_AUTO_UPDATE, p, path, instr, needs, el)
      : PRINT_TRIGGER_FIELDS.includes(k) ? this.found(InspectFinding.FIELDS_PRINT_UPDATE, p, path, instr, needs, el) : undefined;
    if (trigger !== undefined) this.add(at(trigger));
  }

  // --- drawings: shapes, pictures, charts, SmartArt and alt text ---------------------------------------

  /**
   * SmartArt data its drawing part does not show (REQ-902): where the data part names a drawing part (`dsp:dataModelExt`,
   * its `relId` the story part's), each point the text model reads with a line no paragraph of the drawing part holds,
   * each drawing line holding one. No drawing part, no finding: Word lays the diagram out from the data.
   */
  private async smartArt(p: string, relIds: Element, dn: ReadonlySet<string>): Promise<void> {
    const data = await this.store.target(p, attr(relIds, R, 'dm'));
    if (data === undefined || !this.store.has(data)) return;
    const model = await this.store.xml(data);
    if (model === undefined) return;
    const ext = first(model, DSP, 'dataModelExt');
    const drawing = ext === undefined ? undefined : await this.store.target(p, attr(ext, null, 'relId'));
    if (drawing === undefined || !this.store.has(drawing)) return;
    const shown = new Map<string, number>();
    for (const body of iter(await this.store.xml(drawing), DSP, 'txBody')) {
      for (const ap of children(body, A, 'p')) {
        const line = dmlLine(ap);
        shown.set(line, (shown.get(line) ?? 0) + 1);
      }
    }
    for (const pt of smartArtPoints(model)) {
      const missing: string[] = [];
      for (const ap of children(child(pt, DGM, 't'), A, 'p')) {
        const line = dmlLine(ap);
        if (line === '') continue;
        const n = shown.get(line);
        if (n !== undefined && n > 0) shown.set(line, n - 1);
        else missing.push(line);
      }
      if (missing.length > 0) {
        this.add(this.found(InspectFinding.SMARTART_DATA, data, this.path(data, pt), missing.join('\n'), plus(dn, Needs.SMARTART), pt));
      }
    }
  }

  private async walkDrawings(p: string, root: Element, needs: ReadonlySet<string>): Promise<void> {
    for (const d of iter(root, WP, 'inline', WP, 'anchor')) {
      const dn = this.contextNeeds(d, root, needs);
      const text = this.textOfShape(d);
      const tneeds = plus(dn, text === '' ? Needs.NEVER : Needs.TEXT_BOXES);
      const ext = child(d, WP, 'extent');
      const cx = numberOf(attr(ext, null, 'cx')), cy = numberOf(attr(ext, null, 'cy'));
      const docPr = child(d, WP, 'docPr');
      const anchored = is(d, WP, 'anchor');
      if (ext !== undefined && (cx === 0 || cy === 0)) this.add(this.found(InspectFinding.SHAPE_ZERO_SIZE, p, this.at(d), text, tneeds, d));
      if (anchored && docPr !== undefined && attr(docPr, null, 'hidden') !== undefined && on(docPr, null, 'hidden') === true) {
        this.add(this.found(InspectFinding.SHAPE_HIDDEN, p, this.at(d), text, tneeds, d));
      }
      if (anchored) {
        const verdict = this.offPageAnchor(d, cx, cy);
        if (verdict === 'off') this.add(this.found(InspectFinding.SHAPE_OFF_PAGE, p, this.at(d), text, tneeds, d));
        else if (verdict !== undefined) this.run.undecide(verdict, this.loc(p, this.at(d)));
      }
      if (docPr !== undefined) this.altText(p, d, docPr, dn);
      for (const pic of iter(d, PIC, 'pic')) {
        const blip = first(pic, A, 'blip');
        if (blip === undefined) continue;
        // Word 365 draws the SVG asvg:svgBlip names, an older Office the raster copy a:blip names (D21)
        const svg = first(blip, ASVG, 'svgBlip');
        const raster = await this.store.target(p, attr(blip, R, 'embed'));
        const shown = svg !== undefined && attr(svg, R, 'embed') !== undefined ? await this.store.target(p, attr(svg, R, 'embed')) : raster;
        await this.imageText(shown, shown !== undefined && shown === raster ? undefined : raster, dn);
      }
      const chart = first(d, C, 'chart');
      if (chart !== undefined) {
        const target = await this.store.target(p, attr(chart, R, 'id'));
        if (target !== undefined && this.store.has(target)) {
          const cs = await this.store.xml(target);
          const strings: string[] = [];
          for (const e of iter(cs, C, 'v', A, 't')) {
            if (is(e, A, 't') || ancestor(e, C, 'strCache') !== undefined) strings.push(e.textContent ?? '');
          }
          const f = this.add(this.found(InspectFinding.CHART_CACHED, target, '', strings.join('\n'), plus(dn, Needs.CHARTS), cs));
          f.anchor = undefined; // the chart part's address, which the text model records by part
        }
      }
      const relIds = child(child(child(d, A, 'graphic'), A, 'graphicData'), DGM, 'relIds');
      if (relIds !== undefined) await this.smartArt(p, relIds, dn);
    }
    for (const s of iter(root, V, 'shape', V, 'rect', V, 'roundrect', V, 'oval')) {
      const dn = this.contextNeeds(s, root, needs);
      const style = vmlStyle(s);
      const text = this.textOfShape(s);
      const tneeds = plus(dn, text === '' ? Needs.NEVER : Needs.TEXT_BOXES);
      const id = attr(s, null, 'id');
      if (id !== undefined && id.startsWith('PowerPlusWaterMarkObject')) {
        const tp = child(s, V, 'textpath');
        const wneeds = this.storyKind === 'header' || this.storyKind === 'footer' ? plus(dn, Needs.TEXT_BOXES) : plus(dn, Needs.NEVER);
        this.add(this.found(InspectFinding.WATERMARK, p, this.at(s), attr(tp, null, 'string') ?? '', wneeds, s));
      }
      const wd = lengthUnit(style.get('width')), ht = lengthUnit(style.get('height'));
      if ((wd !== undefined && wd === 0) || (ht !== undefined && ht === 0)) this.add(this.found(InspectFinding.SHAPE_ZERO_SIZE, p, this.at(s), text, tneeds, s));
      if ((style.get('visibility') ?? '').toLowerCase() === 'hidden') this.add(this.found(InspectFinding.SHAPE_HIDDEN, p, this.at(s), text, tneeds, s));
      if ((style.get('position') ?? '').toLowerCase() === 'absolute') {
        const verdict = this.offPageVml(s, style);
        if (verdict === 'off') this.add(this.found(InspectFinding.SHAPE_OFF_PAGE, p, this.at(s), text, tneeds, s));
        else if (verdict !== undefined) this.run.undecide(verdict, this.loc(p, this.at(s)));
      }
      const alt = attr(s, null, 'alt');
      if (alt !== undefined && alt !== '') {
        const image = child(s, V, 'imagedata') !== undefined;
        this.add(this.found(InspectFinding.ALT_TEXT_DESCRIPTION, p, this.at(s), alt, plus(dn, image ? Needs.ALT_TEXT : Needs.NEVER), s));
      }
      const im = child(s, V, 'imagedata');
      const title = attr(im, O, 'title');
      if (im !== undefined && title !== undefined && title !== '') this.add(this.found(InspectFinding.ALT_TEXT_TITLE, p, this.at(im), title, plus(dn, Needs.NEVER), im));
      if (im !== undefined) await this.imageText(await this.store.target(p, attr(im, R, 'id')), undefined, dn);
    }
  }

  /**
   * The text an image part a picture shows draws (D21): one finding per part, where the walk first meets a picture showing
   * it; a later picture showing the same part is counted in its summary. The part's bytes are a payload (REQ-907); an SVG
   * that can't be parsed, or a metafile the reader refuses (D13), is skipped as unreadable.
   */
  private async imageText(target: string | undefined, raster: string | undefined, dn: ReadonlySet<string>): Promise<void> {
    if (target === undefined || !this.store.has(target)) return;
    if (this.images.has(target)) {
      const f = this.images.get(target);
      if (f !== undefined) {
        const info = this.imageInfo.get(target)!;
        info.pictures++;
        f.summary = imageSummary(info);
      }
      return;
    }
    const ctype = this.store.contentType(target);
    const svg = isSvg(ctype);
    if (!svg && !isMetafile(ctype)) return;
    this.images.set(target, undefined);
    const where = this.loc(target, '');
    let lines: string[];
    try {
      if (svg) {
        this.run.payload().add(await this.store.size(target));
        const root = await this.store.xml(target);
        if (root === undefined) {
          this.run.skip(InspectReason.UNREADABLE, where);
          return;
        }
        lines = svgText(root);
      } else {
        const data = await this.store.bytes(target);
        if (data === undefined) return;
        this.run.payload().add(data.length);
        lines = await metafileText(data);
      }
    } catch (e) {
      if (e instanceof InspectPayloadLimit) {
        this.run.skip(InspectReason.LIMIT_PAYLOAD_BYTES, where);
        return;
      }
      if (e instanceof InspectStop) throw e;
      this.run.skip(InspectReason.UNREADABLE, where);
      return;
    }
    if (lines.length === 0) return;
    const f = this.found(svg ? InspectFinding.IMAGE_SVG_TEXT : InspectFinding.IMAGE_METAFILE_TEXT, target, '', lines.join('\n'),
      plus(dn, Needs.NEVER), undefined);
    const info = { pictures: 1, texts: lines.length, raster };
    f.summary = imageSummary(info);
    this.imageInfo.set(target, info);
    this.images.set(target, f);
    this.add(f);
  }

  private textOfShape(d: Element): string {
    const boxes = iter(d, W, 'txbxContent');
    if (boxes.length > 0) return boxes.map((b) => this.text(b)).join('\n');
    return attr(child(d, V, 'textpath'), null, 'string') ?? '';
  }

  private altText(p: string, d: Element, docPr: Element, dn: ReadonlySet<string>): void {
    let decorative = false;
    for (const x of iter(docPr, DECORATIVE, 'decorative')) {
      const v = attr(x, null, 'val');
      if (v === '1' || v === 'true') decorative = true;
    }
    const picture = first(d, PIC, 'pic') !== undefined;
    const descr = attr(docPr, null, 'descr'), title = attr(docPr, null, 'title'), name = attr(docPr, null, 'name');
    const hasDescr = descr !== undefined && descr !== '';
    if (hasDescr) {
      this.add(this.found(InspectFinding.ALT_TEXT_DESCRIPTION, p, this.at(docPr), descr, plus(dn, picture && !decorative ? Needs.ALT_TEXT : Needs.NEVER), docPr));
    }
    if (title !== undefined && title !== '') this.add(this.found(InspectFinding.ALT_TEXT_TITLE, p, this.at(docPr), title, plus(dn, Needs.NEVER), docPr));
    const described = picture && !decorative && !hasDescr;
    if (name !== undefined && name !== '' && (described || !DEFAULT_NAME.test(name))) {
      this.add(this.found(InspectFinding.ALT_TEXT_NAME, p, this.at(docPr), name, plus(dn, described ? Needs.ALT_TEXT : Needs.NEVER), docPr));
    }
  }

  // --- geometry (CR-050 D4) -------------------------------------------------------------------------

  /** `[width, height, top, right, bottom, left, columns]` in EMU of the section holding an element, or undefined. */
  private pageOf(el: Element): number[] | undefined {
    if (this.storyKind === 'header' || this.storyKind === 'footer') {
      const sizes = new Map<string, number[]>();
      for (const sp of this.sections) {
        let uses = false;
        for (const ref of refs(sp)) if (this.part === this.store.targetKnown(this.main!, attr(ref, R, 'id'))) uses = true;
        if (uses) {
          const size = pageSize(sp);
          sizes.set(size.join(','), size);
        }
      }
      return sizes.size === 1 ? [...sizes.values()][0] : undefined;
    }
    if (this.storyKind !== 'main') return undefined;
    let bodyChild = el;
    for (let a = parent(el); a !== undefined; a = parent(a)) {
      if (is(a, W, 'body')) break;
      bodyChild = a;
    }
    for (let sib: Node | null = bodyChild; sib !== null; sib = sib.nextSibling) {
      if (sib.nodeType !== 1) continue;
      const s = sib as Element;
      const sp = is(s, W, 'p') ? child(child(s, W, 'pPr'), W, 'sectPr') : is(s, W, 'sectPr') ? s : undefined;
      if (sp !== undefined) return pageSize(sp);
    }
    return undefined;
  }

  private offPageAnchor(d: Element, cx: number, cy: number): string | undefined {
    const page = this.pageOf(d);
    if (page === undefined) return InspectReason.POSITION_NO_SECTION;
    const verdicts: string[] = [];
    for (const axis of ['H', 'V']) {
      const pos = child(d, WP, `position${axis}`);
      if (pos === undefined || child(pos, WP, 'align') !== undefined) {
        verdicts.push('on');
        continue;
      }
      const offset = child(pos, WP, 'posOffset');
      const t = offset === undefined ? '' : javaTrim(offset.textContent ?? '');
      if (!/^[+-]?\d+$/.test(t)) {
        // no offset to read (a percentage offset, say): neither provably on nor off
        verdicts.push(InspectReason.POSITION_INDETERMINATE);
        continue;
      }
      verdicts.push(axisVerdict(page, axis, attr(pos, null, 'relativeFrom'), Number(t), axis === 'H' ? cx : cy));
    }
    return combine(verdicts);
  }

  private offPageVml(s: Element, style: Map<string, string>): string | undefined {
    const page = this.pageOf(s);
    if (page === undefined) return InspectReason.POSITION_NO_SECTION;
    const verdicts: string[] = [];
    for (const axis of ['H', 'V']) {
      const name = axis === 'H' ? 'horizontal' : 'vertical';
      const align = style.get(`mso-position-${name}`);
      if (align !== undefined && align !== 'absolute') {
        verdicts.push('on');
        continue;
      }
      const off = lengthUnit(style.get(axis === 'H' ? 'margin-left' : 'margin-top') ?? '0');
      const extent = lengthUnit(style.get(axis === 'H' ? 'width' : 'height') ?? '0');
      let rel = style.get(`mso-position-${name}-relative`) ?? 'text';
      if (rel === 'text') rel = axis === 'H' ? 'column' : 'paragraph';
      verdicts.push(axisVerdict(page, axis, rel, javaRound((off ?? 0) * EMU_PER_PT), javaRound((extent ?? 0) * EMU_PER_PT)));
    }
    return combine(verdicts);
  }

  // --- content controls ---------------------------------------------------------------------------

  /**
   * The main document's bound controls whose stored text isn't what is read, the value they show being (`sdt.stored_surface`;
   * REQ-509, CR-012 section 27.6): a date is compared as formatted and a list's item by its text, and a control round more than
   * one value's place, read as it is stored, isn't one, but where the reading follows Word's repair.
   */
  private async loadBindings(): Promise<void> {
    const main = this.main!;
    const stores = new Map<string, string>();
    for (const cx of await this.store.byType(main, '/customXml')) {
      const ct = this.store.contentType(cx);
      if (ct !== undefined && ct !== 'application/xml' && !cx.endsWith('.xml')) continue;
      if (ct === 'application/inkml+xml') continue;
      for (const props of await this.store.byType(cx, '/customXmlProps')) {
        const x = await this.store.xml(props);
        const id = attr(x, CUSTOM_XML, 'itemID');
        if (id !== undefined) stores.set(id, cx);
      }
    }
    if (stores.size === 0) return;
    const doc = await this.store.xml(main);
    this.part = main;
    const engine = this.store.pkg.xpathEngine;
    const followsWord = this.store.pkg.loadOptions?.repair === 'word';
    let ready = false;
    for (const sdt of iter(doc, W, 'sdt')) {
      const control = this.store.jaxb(sdt) as Control | undefined;
      if (control?.sdtPr === undefined || !showsText(control.sdtPr)) continue;
      const { binding: db } = bindingOf(control.sdtPr)!;
      const cx = stores.get(db.storeItemID ?? '');
      const root = cx === undefined ? undefined : await this.store.xml(cx);
      if (root === undefined || engine === undefined) continue;
      const owner = root.ownerDocument;
      if (!ready) {
        try {
          await engine.ready(owner);
          ready = true;
        } catch {
          return; // no XPath here: no surface can be compared
        }
      }
      const node = boundNode(engine, owner, db.xpath, db.prefixMappings);
      if (node === undefined) continue;
      const value = shownValue(control.sdtPr, node.nodeType === 2 ? (node as Attr).value : node.textContent ?? '', this.documentLanguage());
      if (value === undefined) continue;
      if (value === '' && isOn(child(child(sdt, W, 'sdtPr'), W, 'showingPlcHdr'))) continue; // its placeholder is what is shown
      const place = new LinkedPlace(control);
      if (place.onlyAControl && !mayBeLinkedDocument(control.sdtPr)) continue;               // the inner control's text is read
      if (place.holdsMoreThanOneValue && !(followsWord && !holdsElements(node))) continue;    // the stored text is read
      // line ends and tabs aside: the surface's are elements, which text() doesn't give
      if (this.text(child(sdt, W, 'sdtContent')).replace(/[\r\n\t]/g, '') !== value.replace(/[\r\n\t]/g, '')) this.stale.add(sdt);
    }
  }

  /** The language of a date whose control names none, as the text model takes it by default (`PackageTrees.documentLanguage`). */
  private documentLanguage(): string {
    let stated: string | undefined;
    try {
      stated = this.resolver?.getDocumentDefaultRPr().lang?.val;
    } catch {
      // a styles part that can't be read states none
    }
    return stated || this.store.pkg.defaultLanguage || DEFAULT_LANGUAGE;
  }

  private walkControls(p: string, root: Element, needs: ReadonlySet<string>): void {
    for (const sdt of iter(root, W, 'sdt')) {
      const content = child(sdt, W, 'sdtContent');
      if (content === undefined) continue;
      const dn = this.contextNeeds(sdt, root, needs);
      if (this.stale.has(sdt)) {
        this.add(this.found(InspectFinding.SDT_STORED_SURFACE, p, this.at(content), this.text(content), plus(dn, Needs.SURFACE), content));
      } else if (isOn(child(child(sdt, W, 'sdtPr'), W, 'showingPlcHdr'))) {
        this.add(this.found(InspectFinding.SDT_PLACEHOLDER, p, this.at(content), this.text(content), plus(dn, Needs.PLACEHOLDERS), content));
      }
    }
  }

  // --- revisions ----------------------------------------------------------------------------------

  private walkRevisions(p: string, root: Element, needs: ReadonlySet<string>): void {
    for (const e of iter(root, ...REVISION_MARKS)) {
      const author = w(e, 'author');
      if (author === undefined) continue;
      let a = this.authors.get(author);
      if (a === undefined) this.authors.set(author, a = { part: p, first: e, dates: [] });
      const date = w(e, 'date');
      if (date !== undefined && date !== '') a.dates.push(date);
    }
    const groups = new Map<string, InspectFound[]>();
    for (const e of iter(root, W, 'del', W, 'moveFrom')) {
      const up = parent(e);
      if (up !== undefined && (is(up, W, 'rPr') || is(up, W, 'trPr'))) continue;
      const kind = is(e, W, 'del') ? InspectFinding.REVISION_DELETED : InspectFinding.REVISION_MOVED_FROM;
      for (const r of iter(e, W, 'r')) {
        const t = this.displayText(r);
        if (t === '') continue;
        if (ancestor(r, W, 'del', W, 'moveFrom') !== e) continue;
        this.part = p;
        const cps = codePointsOf(t);
        this.emitRun(groups, kind, r, cps, 0, cps.length, this.contextNeeds(r, root, needs), [w(e, 'author') ?? null, w(e, 'date') ?? null], undefined);
      }
    }
    for (const g of groups.values()) for (const f of g) this.add(f);
  }

  // --- collapsed headings -------------------------------------------------------------------------

  private outlineLevel(p: Element): number | undefined {
    const lvl = this.pPrProp(p, 'outlineLvl');
    const v = lvl === undefined ? undefined : w(lvl, 'val');
    if (v === undefined) return undefined;
    const t = javaTrim(v);
    if (!/^[+-]?\d+$/.test(t)) return undefined;
    const n = Number(t);
    if (n < -2147483648 || n > 2147483647) return undefined;
    return n < 9 ? n : undefined;
  }

  private walkCollapsed(p: string, root: Element, needs: ReadonlySet<string>): void {
    const body = is(root, W, 'body') || is(root, W, 'hdr') || is(root, W, 'ftr') ? root : child(root, W, 'body');
    if (body === undefined) return;
    const blocks = children(body).filter((b) => is(b, W, 'p') || is(b, W, 'tbl') || is(b, W, 'sdt'));
    let i = 0;
    while (i < blocks.length) {
      const b = blocks[i]!;
      const level = is(b, W, 'p') ? this.outlineLevel(b) : undefined;
      const ppr = is(b, W, 'p') ? child(b, W, 'pPr') : undefined;
      const direct = ppr === undefined ? undefined : on(child(ppr, W15, 'collapsed'));
      const collapsed = level !== undefined && (direct !== undefined ? direct : this.styleCollapsed(b));
      if (!collapsed) {
        i++;
        continue;
      }
      let j = i + 1;
      while (j < blocks.length) {
        const n = blocks[j]!;
        const nl = is(n, W, 'p') ? this.outlineLevel(n) : undefined;
        if (nl !== undefined && nl <= level!) break;
        j++;
      }
      const bodyBlocks = blocks.slice(i + 1, j);
      if (bodyBlocks.length > 0) {
        const firstBlock = bodyBlocks[0]!, lastBlock = bodyBlocks[bodyBlocks.length - 1]!;
        const f = this.found(InspectFinding.PARAGRAPH_COLLAPSED, p, this.at(firstBlock), bodyBlocks.map((x) => this.text(x)).join('\n'),
          this.contextNeeds(b, root, needs), firstBlock);
        f.endPath = bodyBlocks.length > 1 ? this.at(lastBlock) : '';
        f.summary = String(bodyBlocks.length);
        this.add(f);
      }
      i = j;
    }
  }

  /** Whether the paragraph's style collapses it (`w15:collapsed`): the resolver's reading, else the style's chain. */
  private styleCollapsed(p: Element): boolean {
    const resolved = this.resolvedParagraph(p);
    if (resolved !== undefined) return isOn(child(resolved, W15, 'collapsed'));
    let found = false;
    for (const s of this.styles.chain(this.paragraphStyle(p))) {
      const x = child(child(s, W, 'pPr'), W15, 'collapsed');
      if (x !== undefined) found = isOn(x);
    }
    return found;
  }

  // --- what Office would run or fetch, found first ---------------------------------------------------

  /**
   * What Office would run or fetch that the package holds outside its stories, found before them so that a global limit
   * reached in the stories never drops it: a macro project, an ActiveX control, every external relationship (a web
   * link's with them), `w:updateFields`. Each is counted at once and placed in the report where the inventory (the
   * settings, for `w:updateFields`) puts it. An external field and a chunk's script are found where they are read.
   */
  private async activeFirst(word: boolean): Promise<void> {
    for (const p of this.store.partNames()) {
      const ctype = this.store.contentType(p) ?? '';
      if (ctype === VBA) {
        this.addEarly(p, this.found(InspectFinding.PART_MACRO, p, '', '', [Needs.NEVER], undefined));
        this.store.done.add(p); // its content is not decoded by design (payload.opaque)
      } else if (ctype === ACTIVEX) {
        this.addEarly(p, this.found(InspectFinding.PART_ACTIVEX, p, '', '', [Needs.NEVER], undefined));
        this.store.done.add(p);
      }
    }
    for (const p of ['/', ...this.store.partNames()]) {
      const rp = this.store.relsPart(p);
      for (const r of await this.store.rels(p)) {
        if (!r.external) continue;
        const webLink = r.type.endsWith('/hyperlink') && web(r.target);
        const f = this.found(webLink ? InspectFinding.HYPERLINK_WEB : InspectFinding.RELATIONSHIP_EXTERNAL, rp, this.path(rp, r.element),
          r.target ?? '', [Needs.NEVER], r.element);
        f.subject = r.target;
        this.addEarly(rp, f);
      }
      this.store.done.add(rp); // a relationships part holds nothing else the inspection reads
    }
    if (word) {
      const st = await this.store.byType(this.main, '/settings');
      const settings = st.length === 0 ? undefined : await this.store.xml(st[0]!);
      const uf = child(settings, W, 'updateFields');
      if (isOn(uf)) {
        this.addEarly(`${st[0]}#updateFields`, this.found(InspectFinding.SETTINGS_UPDATE_FIELDS, st[0]!, this.path(st[0]!, uf!), '',
          [Needs.NEVER], uf));
      }
    }
  }

  private addEarly(key: string, f: InspectFound): InspectFound {
    for (const n of this.baseNeeds) f.needs.add(n);
    f.store = this.store;
    this.run.addEarly(f);
    const list = this.early.get(key);
    if (list === undefined) this.early.set(key, [f]);
    else list.push(f);
    return f;
  }

  /** The findings made ahead for this key, at their place in the report. */
  private place(key: string): void {
    const list = this.early.get(key);
    this.early.delete(key);
    if (list !== undefined) for (const f of list) this.run.place(f);
  }

  private async inventory(): Promise<void> {
    const parts = this.store.partNames();
    const objects = await this.oleObjects();
    const chunks = new Set<string>();
    for (const p of parts) {
      for (const r of await this.store.rels(p)) if (r.type.endsWith('/aFChunk') && !r.external && r.target !== undefined) chunks.add(r.target);
    }
    const customXml = this.main === undefined ? [] : await this.store.byType(this.main, '/customXml');
    for (const p of parts) {
      const ctype = this.store.contentType(p) ?? '';
      if (ctype === VBA || ctype === ACTIVEX) {
        this.place(p); // found first (activeFirst)
      } else if (ctype === 'application/inkml+xml') {
        this.add(this.found(InspectFinding.INK, p, '', '', [Needs.NEVER], undefined));
      } else if (ctype.endsWith('wordprocessingml.people+xml')) {
        const people: string[] = [];
        for (const e of iter(await this.store.xml(p), W15, 'person')) {
          const author = attr(e, W15, 'author');
          if (author !== undefined && author !== '') people.push(author);
        }
        this.add(this.found(InspectFinding.PEOPLE, p, '', people.join('\n'), [Needs.NEVER], undefined));
      } else if (PROPERTIES_TYPES.has(ctype)) {
        const vals = values(await this.store.xml(p));
        if (vals.length > 0) {
          this.add(this.found(InspectFinding.PROPERTIES, p, '', vals.join('\n'), [this.chain.length === 0 ? Needs.METADATA : Needs.NEVER], undefined));
        }
      } else if (ctype === 'application/xml' && this.main !== undefined && customXml.includes(p)) {
        this.add(this.found(InspectFinding.CUSTOM_XML, p, '', values(await this.store.xml(p)).join('\n'), [Needs.NEVER], undefined));
      } else if (!known(ctype)) {
        const f = this.add(this.found(InspectFinding.PART_UNKNOWN, p, '', '', [Needs.NEVER], undefined));
        f.summary = ctype;
      }
      if (chunks.has(p)) await this.chunk(p, ctype);
      if (objects.has(p)) await this.embedded(p, objects.get(p));
      this.store.done.add(p);
    }
    for (const p of ['/', ...parts]) {
      const rp = this.store.relsPart(p);
      this.place(rp); // its external relationships, found first (activeFirst)
      this.store.done.add(rp);
    }
  }

  /** Each embedded part an `o:OLEObject` of `Type="Embed"` refers to, to its ProgID (the main part, headers and footers). */
  private async oleObjects(): Promise<Map<string, string | undefined>> {
    const out = new Map<string, string | undefined>();
    if (this.main === undefined) return out;
    const parts = [this.main, ...await this.store.byType(this.main, '/header'), ...await this.store.byType(this.main, '/footer')];
    for (const p of parts) {
      const x = await this.store.xml(p);
      if (x === undefined) continue;
      for (const ole of iter(x, O, 'OLEObject')) {
        if (attr(ole, null, 'Type') === 'Link') continue;
        const target = await this.store.target(p, attr(ole, R, 'id'));
        if (target !== undefined) out.set(target, attr(ole, null, 'ProgID'));
      }
    }
    return out;
  }

  // --- chunks and embedded packages, one level down -------------------------------------------------

  private async chunk(p: string, ctype: string): Promise<void> {
    const f = this.add(this.found(InspectFinding.ALTCHUNK, p, '', '', [Needs.NEVER], undefined));
    f.summary = ctype;
    const where = this.loc(p, '');
    if (this.depth >= 1) {
      this.run.skip(InspectReason.DEPTH, where);
      return;
    }
    const data = await this.store.bytes(p);
    if (data === undefined) {
      this.run.skip(InspectReason.UNREADABLE, where);
      return;
    }
    const html: string[] = [];
    try {
      if (ctype === 'text/html' || ctype === 'application/xhtml+xml') {
        this.run.payload().add(data.length);
        html.push(decode(data));
      } else if (ctype === 'message/rfc822') {
        this.run.payload().add(data.length);
        html.push(...mhtHtml(data));
      } else if (ctype === DOCX_CHUNK || (ctype === 'application/xml' && contains(data, 'pkg:package'))) {
        await this.nested(p, data, Needs.ALTCHUNKS);
        return;
      } else if (ctype === 'text/plain') {
        this.run.payload().add(data.length);
        return;
      } else {
        this.run.skip(InspectReason.NOT_DECODED, where);
        return;
      }
    } catch (e) {
      if (!(e instanceof InspectPayloadLimit)) throw e;
      this.run.skip(InspectReason.LIMIT_PAYLOAD_BYTES, where);
      return;
    }
    let script = false;
    const refs: string[] = [];
    for (const h of html) {
      const s = scanTags(h);
      script ||= s.script;
      refs.push(...s.refs);
    }
    if (script) this.add(this.found(InspectFinding.ALTCHUNK_SCRIPT, p, '', '', [Needs.NEVER], undefined));
    if (refs.length > 0) {
      const r = this.add(this.found(InspectFinding.ALTCHUNK_EXTERNAL_REF, p, '', '', [Needs.NEVER], undefined));
      r.summary = refs.join(' ');
    }
    // what display: none hides is read through an HTML reader, which this package doesn't have (D6): the chunk is
    // skipped, its scripts and references found all the same
    this.run.skip(InspectReason.NOT_DECODED, where);
  }

  private async embedded(p: string, progId: string | undefined): Promise<void> {
    const f = this.add(this.found(InspectFinding.OBJECT_EMBEDDED, p, '', '', [Needs.NEVER], undefined));
    f.summary = progId ?? '';
    if (this.depth >= 1) {
      this.run.skip(InspectReason.DEPTH, this.loc(p, ''));
      return;
    }
    const data = await this.store.bytes(p);
    if (data !== undefined && isZip(data)) await this.nested(p, data, Needs.EMBEDDED);
  }

  /**
   * A package one level down: its bytes decoded and counted first, then loaded, and walked with the need its container
   * adds. The load is this package's, never fetching; its defaults refuse what docx4j's do.
   */
  private async nested(p: string, data: Uint8Array, need: string): Promise<void> {
    const where = this.loc(p, '');
    try {
      const payload = this.run.payload();
      if (isZip(data)) countZip(data, payload);
      else payload.add(data.length);
    } catch (e) {
      if (e instanceof InspectPayloadLimit) {
        this.run.skip(InspectReason.LIMIT_PAYLOAD_BYTES, where);
        return;
      }
      if (e instanceof UnreadableZip) {
        this.run.skip(InspectReason.UNREADABLE, where);
        return;
      }
      throw e;
    }
    let inner: OpcPackage;
    try {
      inner = await OpcPackage.load(isZip(data) ? data : decodeXmlText(data));
    } catch {
      this.run.skip(InspectReason.UNREADABLE, where);
      return;
    }
    const holder = this.store.part(p);
    const store = new InspectStore(inner as unknown as ConstructorParameters<typeof InspectStore>[0], [...this.chain, p], this.run);
    if (holder !== undefined) {
      this.run.loaded.set(holder, inner);
      this.run.stores.set(holder, store);
    }
    const needs = new Set(this.baseNeeds);
    needs.add(need);
    await new InspectWalk(store, this.run, this.depth + 1, needs).walk();
  }

  // --- spreadsheets and presentations (inside a docx) -------------------------------------------------

  private async workbook(wbPart: string): Promise<void> {
    const wb = await this.store.xml(wbPart);
    if (wb === undefined) return;
    const strings: string[] = [];
    const ss = await this.store.byType(wbPart, '/sharedStrings');
    const sst = ss.length === 0 ? undefined : await this.store.xml(ss[0]!);
    if (sst !== undefined) {
      for (const si of iter(sst, X, 'si')) strings.push(iter(si, X, 't').map((t) => t.textContent ?? '').join(''));
    }
    for (const sheet of iter(wb, X, 'sheet')) {
      const state = attr(sheet, null, 'state');
      const target = await this.store.target(wbPart, attr(sheet, R, 'id'));
      const ws = target === undefined ? undefined : await this.store.xml(target);
      if (ws === undefined || target === undefined) continue;
      const hidden = state === 'hidden' || state === 'veryHidden';
      if (hidden) {
        const f = this.add(this.found(state === 'hidden' ? InspectFinding.EMBEDDED_SHEET_HIDDEN : InspectFinding.EMBEDDED_SHEET_VERY_HIDDEN,
          wbPart, this.path(wbPart, sheet), sheetText(ws, strings), [Needs.HIDDEN], ws));
        f.summary = attr(sheet, null, 'name') ?? '';
      }
      for (const row of iter(ws, X, 'row')) {
        if (attr(row, null, 'hidden') === undefined || on(row, null, 'hidden') !== true) continue;
        const cells = iter(row, X, 'c').map((c) => cellText(c, strings));
        this.add(this.found(InspectFinding.EMBEDDED_ROW_HIDDEN, target, this.path(target, row), cells.join('\t'), hidden ? [Needs.HIDDEN] : [], row));
      }
      for (const col of iter(ws, X, 'col')) {
        if (attr(col, null, 'hidden') === undefined || on(col, null, 'hidden') !== true) continue;
        const lo = longOf(attr(col, null, 'min')), hi = longOf(attr(col, null, 'max'));
        const cells: string[] = [];
        const within: Element[] = [];
        for (const row of iter(ws, X, 'row')) {
          for (const c of iter(row, X, 'c')) {
            const n = columnNumber(attr(c, null, 'r'));
            if (n >= lo && n <= hi) {
              cells.push(cellText(c, strings));
              within.push(c);
            }
          }
        }
        const f = this.add(this.found(InspectFinding.EMBEDDED_COLUMN_HIDDEN, target, this.path(target, col), cells.join('\n'),
          hidden ? [Needs.HIDDEN] : [], col));
        f.scope = within;
      }
    }
  }

  private async presentation(presPart: string): Promise<void> {
    const pres = await this.store.xml(presPart);
    if (pres === undefined) return;
    for (const sid of iter(pres, P, 'sldId')) {
      const target = await this.store.target(presPart, attr(sid, R, 'id'));
      const sld = target === undefined ? undefined : await this.store.xml(target);
      if (sld === undefined || target === undefined) continue;
      const show = attr(sld, null, 'show');
      if (show === '0' || show === 'false') {
        this.add(this.found(InspectFinding.EMBEDDED_SLIDE_HIDDEN, target, this.path(target, sld), drawingText(sld), [Needs.HIDDEN], sld));
      }
      for (const notes of await this.store.byType(target, '/notesSlide')) {
        const n = await this.store.xml(notes);
        if (n === undefined) continue;
        const text = notesText(n);
        if (text !== '') this.add(this.found(InspectFinding.EMBEDDED_NOTES, notes, this.path(notes, n), text, [Needs.NEVER], n));
      }
    }
  }
}

function columnNumber(ref: string | undefined): number {
  let n = 0;
  if (ref === undefined) return 0;
  for (let i = 0; i < ref.length && /\p{L}/u.test(ref[i]!); i++) n = n * 26 + ref[i]!.toUpperCase().charCodeAt(0) - 0x41 + 1;
  return n;
}

function cellText(c: Element, strings: readonly string[]): string {
  const t = attr(c, null, 't');
  if (t === 'inlineStr') return iter(c, X, 't').map((x) => x.textContent ?? '').join('');
  const v = child(c, X, 'v');
  if (v === undefined) return '';
  if (t === 's') {
    const s = javaTrim(v.textContent ?? '');
    if (!/^[+-]?\d+$/.test(s)) return '';
    const i = Number(s);
    return i >= 0 && i < strings.length ? strings[i]! : '';
  }
  return v.textContent ?? '';
}

function sheetText(ws: Element, strings: readonly string[]): string {
  return iter(ws, X, 'row').map((row) => iter(row, X, 'c').map((c) => cellText(c, strings)).join('\t')).join('\n');
}

function drawingText(root: Element): string {
  return iter(root, A, 'p').map((p) => iter(p, A, 't').map((t) => t.textContent ?? '').join('')).join('\n');
}

function notesText(root: Element): string {
  const parts: string[] = [];
  for (const sp of iter(root, P, 'sp')) {
    const ph = first(sp, P, 'ph');
    const type = attr(ph, null, 'type');
    if (ph !== undefined && type !== undefined && ['sldImg', 'sldNum', 'hdr', 'ftr', 'dt'].includes(type)) continue;
    const t = drawingText(sp);
    if (javaTrim(t) !== '') parts.push(t);
  }
  return parts.join('\n');
}

