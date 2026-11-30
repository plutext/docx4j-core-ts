// CR-036: the walk of one package (docx4j's InspectWalk, CR-050 section 2.1; the rules of the suite's INSPECTION.md,
// whose reference reading is its support/inspect_oracle.py). Phase 1: what Office would run or fetch, found first; the
// settings' inventory kinds; the package inventory; its chunks and embedded packages inspected one level down; an
// embedded workbook's and presentation's kinds. The stored stories before any selection are phase 2's (`word`).
import { OpcPackage } from '../../packages/OpcPackage.mjs';
import { decodeXmlText } from '../../xml/dom.mjs';
import { InspectFinding, Needs, type InspectVisible } from './InspectFinding.mjs';
import { InspectPayloadLimit, InspectReason, type InspectRun } from './InspectRun.mjs';
import { countZip, decode, mhtHtml, scanTags, UnreadableZip } from './InspectPayloads.mjs';
import { InspectStore } from './InspectStore.mjs';
import { attr, child, children, iter, isOn, on, first, texts, w, A, O, P, R, W, W15, X } from './InspectXml.mjs';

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

/** A web target (the link rule): the scheme http, https or mailto. */
export function web(target: string | undefined): boolean {
  const m = /^([A-Za-z][A-Za-z0-9+.-]*):/.exec(target ?? '');
  if (!m) return false;
  const s = m[1]!.toLowerCase();
  return s === 'http' || s === 'https' || s === 'mailto';
}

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

/**
 * The walk of one package: the stored stories of a WordprocessingML package before any selection (phase 2), or an
 * embedded workbook's or presentation's kinds, then the package inventory, its chunks and embedded packages inspected
 * one level down.
 */
export class InspectWalk {
  private readonly chain: readonly string[];
  private readonly baseNeeds: ReadonlySet<string>;
  private main: string | undefined;
  /** The findings made ahead of their place, by the key that places them. */
  private readonly early = new Map<string, InspectFound[]>();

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

  private loc(part: string, path: string): string {
    return this.store.location(part, path);
  }

  // --- the package --------------------------------------------------------------------------------

  async walk(): Promise<void> {
    // a global stop leaves this package on the stack, so that what it has not inspected is listed
    this.run.walking.push(this.store);
    this.main = await this.store.main();
    if (this.main !== undefined) {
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
   * A WordprocessingML package's own kinds. The stored stories, every header, footer, note, comment and the glossary,
   * and the revision authors, embedded faces and integers, are CR-036 phase 2's and 3's; here, the settings' kinds, in
   * docx4j's place after them.
   */
  private async word(): Promise<void> {
    const main = this.main!;
    const doc = await this.store.xml(main);
    if (doc === undefined) return;
    const st = await this.store.byType(main, '/settings');
    const settings = st.length === 0 ? undefined : await this.store.xml(st[0]!);
    this.store.done.add(main);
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
  }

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
    if (holder !== undefined) this.run.loaded.set(holder, inner);
    const needs = new Set(this.baseNeeds);
    needs.add(need);
    await new InspectWalk(new InspectStore(inner as unknown as ConstructorParameters<typeof InspectStore>[0], [...this.chain, p], this.run),
      this.run, this.depth + 1, needs).walk();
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

