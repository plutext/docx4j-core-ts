// CR-012 phases 2 and 3: the conformance suite's engine over this package's text model, a mirror of docx4j's
// TextsAdapter (GOLDENS.md, "adapter contract"): a scenario becomes options, and only the statements this
// package implements are advertised, so that every other row stays pending with its phase.
import { readFileSync } from 'node:fs';
import { unzipSync } from 'fflate';
import { WordprocessingMLPackage, Texts, PlainText, TextOptions, MarkdownExporter, Inspect, parseXml } from '../../dist/index.mjs';
import { Paths } from '../../dist/model/text/InspectXml.mjs';
import { runText } from '../../dist/model/text/InspectWalk.mjs';
import { HTML_READER_ABSENT } from './conformance.mjs';

/**
 * The statements CR-012 phases 2 and 3 implement (its sections 15 and 16). Not among them: REQ-203 (Strict,
 * CR-001 section 17.6); REQ-511 (its charts, which wait on CR-009; SmartArt is read) and REQ-512, phase 5's; REQ-705, HTML,
 * which this package doesn't write; REQ-1203, the whole-document goldens, which hold their content; and REQ-903, the
 * inspector's counts in an extraction (CR-036 phase 4).
 */
export const IMPLEMENTED = Object.freeze([
  'REQ-201', 'REQ-202', 'REQ-204',
  'REQ-301', 'REQ-302', 'REQ-303', 'REQ-304', 'REQ-305', 'REQ-306', 'REQ-307',
  'REQ-401', 'REQ-402', 'REQ-403', 'REQ-404', 'REQ-405', 'REQ-406',
  'REQ-501', 'REQ-502', 'REQ-503', 'REQ-504', 'REQ-505', 'REQ-506', 'REQ-507', 'REQ-508', 'REQ-509', 'REQ-510',
  // an altChunk expanded, or said (section 36): text, docx and Flat OPC; an HTML or MHT one with no HTML reader is not
  'REQ-513',
  'REQ-514', 'REQ-515', 'REQ-516', 'REQ-517', 'REQ-518', 'REQ-520',
  'REQ-601', 'REQ-602', 'REQ-603', 'REQ-604', 'REQ-605', 'REQ-606',
  'REQ-701', 'REQ-702', 'REQ-703', 'REQ-704', 'REQ-706', 'REQ-707', 'REQ-708', 'REQ-709',
  'REQ-801', 'REQ-802', 'REQ-1001', 'REQ-1202',
  // profile: word-text (WD 0.41; CR-012 section 23.1)
  'REQ-1002',
  // w:caps in capitals by the run's language, w:smallCaps as stored, small_caps (docx4j CR-069 phase 1; CR-012 section 24)
  'REQ-607',
  // a drop cap joined to its word, paragraph.drop_cap_joined, drop_caps (CR-069 phase 2; section 24.3)
  'REQ-521',
  // <sup> and <sub> in Markdown, the baseline in plain text, the block model's flag (CR-069 phase 3; section 24.4)
  'REQ-710',
  // struck text between ~~ in plain text, and the views' own formatting (WD 0.111 and 0.112; section 33)
  'REQ-408', 'REQ-712',
  // broken-part/'s labels this package answers (CR-012 section 31): a custom XML store that cannot be read left out of the
  // binding's candidates (section 28's D3 (c), as WD 0.69 has it), a relationships part read short (CR-032), and Word's
  // default list for a numbering part absent or unreadable (section 28.5, WD 0.76), which docx4j doesn't claim
  'WD 0.69 (c)', 'WD 0.73 (rels)', 'WD 0.72 (2)',
  // under fields: update, a field over a properties part that is absent or cannot be read (section 36.5)
  'WD 0.72 (4)', 'defect (d)', 'defect (e)',
  // the inspector (CR-036 phases 1 to 3), with no HTML reader (D6): its findings, groups, identity, bounds and limitations,
  // compared with the table (REQ-1204), an address in a container the text model doesn't read yet pending on REQ-511 or
  // REQ-512 (WD 0.106); REQ-903's counts are phase 4's
  'REQ-901', 'REQ-902', 'REQ-904', 'REQ-905', 'REQ-906', 'REQ-907', 'REQ-1204',
]);

/** A scenario's options: `default` (and `markdown`), or WD options as `name: value`, several `; ` apart. */
export function optionsOf(view, scenario) {
  const options = TextOptions.of({ view });
  if (scenario === undefined || scenario === 'default' || scenario === 'markdown' || scenario.startsWith('html reader')) return options;
  for (const option of scenario.split(';')) {
    const colon = option.indexOf(':');
    if (colon < 0) throw new Error(`Unknown scenario: ${scenario}`);
    options.set(option.slice(0, colon).trim(), option.slice(colon + 1).trim());
  }
  return options;
}

/** The options and format of each of the inspection table's six outputs (INSPECTION.md), as docx4j's `TextsAdapter` makes them. */
export const INSPECTION_OUTPUT_OPTIONS = Object.freeze({
  plain: [() => new TextOptions(), 'plain'],
  markdown: [() => new TextOptions(), 'markdown'],
  blocks: [() => new TextOptions(), 'blocks'],
  hidden: [() => Object.assign(new TextOptions(), { hidden: true }), 'plain'],
  embedded: [() => Object.assign(new TextOptions(), { embedded: true }), 'plain'],
  comments: [() => Object.assign(new TextOptions(), { comments: true }), 'plain'],
});

/**
 * A finding as `expected-inspection.tsv` writes it (docx4j's `TextsAdapter.row`): its location, address, visibility,
 * reveal, its group under each output, its excerpt's length. No capability: this package has no HTML reader (CR-036 D6).
 */
export function inspectionRow(f) {
  const l = f.location;
  const row = {
    kind: f.kind, chain: l.chain.join('>'), part: l.part, path: l.path, start: l.start === undefined ? '' : String(l.start),
    end_path: l.endPath, end: l.end === undefined ? '' : String(l.end), address: f.address ?? '', visible: f.visible,
    reveal: f.reveal.toString(),
  };
  for (const [output, [options, format]] of Object.entries(INSPECTION_OUTPUT_OPTIONS)) row[output] = f.group(options(), format);
  row.excerpt_length = String(f.excerptLength);
  row.excerpt_cut = String(f.excerptCut);
  row.parsed = f.parsed ?? '';
  return row;
}

/** A marker token, as `inspect_oracle.py` and docx4j's adapter find one. */
const TOKEN = /[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)+/;
/** Python's `str.isspace` (docx4j's adapter's `isSpace`). */
const isSpace = (c) => /[\p{Zs}\p{Zl}\p{Zp}]/u.test(String.fromCodePoint(c)) || (c >= 0x09 && c <= 0x0d) || (c >= 0x1c && c <= 0x1f) || c === 0x85;
/** Whether a character is of a character kind's class. */
function ofKind(kind, c) {
  switch (kind) {
    case 'chars.zero_width': return (c >= 0x200b && c <= 0x200f) || c === 0x2060 || c === 0xfeff;
    case 'chars.tag': return c >= 0xe0000 && c <= 0xe007f;
    case 'chars.bidi': return (c >= 0x202a && c <= 0x202e) || (c >= 0x2066 && c <= 0x2069);
    default: return (c >= 0xe000 && c <= 0xf8ff) || (c >= 0xf0000 && c <= 0xffffd) || (c >= 0x100000 && c <= 0x10fffd);
  }
}
/** Java's `String.strip()`. */
const javaStrip = (s) => s.replace(/^[\s\u001c-\u001f\u1680\u2000-\u2006\u2008-\u200a\u2028\u2029\u205f\u3000]+|[\s\u001c-\u001f\u1680\u2000-\u2006\u2008-\u200a\u2028\u2029\u205f\u3000]+$/gu, '');

/** A stored part's element at an inspection path, by the inspector's own path rule; the part parsed once. */
function elementAt(entries, docs, part, path) {
  let paths = docs.get(part);
  if (paths === undefined) {
    paths = new Map();
    const bytes = entries[part.substring(1)];
    if (bytes !== undefined) {
      const p = new Paths();
      const walk = (e) => {
        paths.set(p.of(e), e);
        for (let c = e.firstChild; c !== null; c = c.nextSibling) if (c.nodeType === 1) walk(c);
      };
      walk(parseXml(new TextDecoder().decode(bytes)).documentElement);
    }
    docs.set(part, paths);
  }
  return paths.get(path);
}

/**
 * A finding's selector in `expected-findings.tsv`, as `inspect_oracle.py` chooses it (docx4j's `TextsAdapter.selector`):
 * what it names (a target, an author, a font); for a character, text or font finding in a run, the marker token its range
 * starts in; else a token in its excerpt, then in its paragraph; its excerpt when short; its part.
 */
function selector(entries, docs, f) {
  if (f.subject !== undefined && f.subject !== null) return f.subject;
  const l = f.location;
  const kind = f.kind;
  const chars = kind.startsWith('chars.');
  if (l.start !== undefined && l.path !== '' && (chars || kind.startsWith('text.') || kind.startsWith('font.')) && l.chain.length === 0) {
    const r = elementAt(entries, docs, l.part, l.path);
    if (r !== undefined) {
      const text = [...runText(r)].map((c) => c.codePointAt(0));
      let pos = 0;
      while (pos < text.length) {
        let end = pos;
        const space = isSpace(text[pos]);
        while (end < text.length && isSpace(text[end]) === space) end++;
        if (!space && pos <= l.start && l.start < end) {
          let stop = end;
          while (chars && stop > pos && ofKind(kind, text[stop - 1])) stop--;
          const candidate = String.fromCodePoint(...text.slice(pos, chars ? stop : end));
          if (new RegExp(`^${TOKEN.source}`).test(candidate)) return candidate;
        }
        pos = end;
      }
      const m = TOKEN.exec(f.excerpt);
      if (m !== null) return m[0];
      for (let a = r.parentNode; a !== null && a.nodeType === 1; a = a.parentNode) {
        if (a.localName !== 'p' || a.namespaceURI !== 'http://schemas.openxmlformats.org/wordprocessingml/2006/main') continue;
        const ts = a.getElementsByTagNameNS('http://schemas.openxmlformats.org/wordprocessingml/2006/main', 't');
        let sb = '';
        for (let i = 0; i < ts.length; i++) sb += ts.item(i).textContent;
        const n = TOKEN.exec(sb);
        if (n !== null) return n[0];
        break;
      }
    }
  }
  const m = TOKEN.exec(f.excerpt);
  if (m !== null) return m[0];
  const e = f.excerpt;
  if (e !== '' && [...e].length <= 80 && !e.includes('\n')) return javaStrip(e);
  return (l.chain.length === 0 ? '' : `${l.chain.join('>')}>`) + l.part;
}

/** The engine: a package per fixture, loaded once; findings from the warnings and the metadata, as docx4j's adapter makes them. */
export function textsAdapter() {
  const packages = new Map();
  const inspections = new Map();
  /** A fixture's inspection, of a package of its own, once. */
  const inspection = (fixture) => {
    let i = inspections.get(fixture);
    if (i === undefined) inspections.set(fixture, i = WordprocessingMLPackage.load(readFileSync(fixture)).then((pkg) => Inspect.of(pkg)));
    return i;
  };
  /** A fixture's inspection's findings by kind and selector, for the findings table's inspect rows, once. */
  const inspected = new Map();
  const inspectFindings = (fixture) => {
    let found = inspected.get(fixture);
    if (found === undefined) {
      inspected.set(fixture, found = inspection(fixture).then((i) => {
        const entries = unzipSync(new Uint8Array(readFileSync(fixture)));
        const docs = new Map();
        const out = {};
        for (const f of i.findings) {
          const key = `inspect\t${f.kind}\t${selector(entries, docs, f)}`;
          out[key] = String(Number(out[key] ?? 0) + 1);
        }
        return out;
      }));
    }
    return found;
  };
  return {
    implementedStatements: () => [...IMPLEMENTED, HTML_READER_ABSENT],
    async extract(fixture, view, scenario, format) {
      if (format !== 'txt' && format !== 'md') throw new Error(`format ${format}`);
      const options = optionsOf(view, scenario);
      // repair is the load's (REQ-207, CR-031): a package per fixture and setting
      const key = `${fixture}\u0000${options.repair}`;
      let pkg = packages.get(key);
      if (!pkg) packages.set(key, (pkg = await WordprocessingMLPackage.load(readFileSync(fixture), { repair: options.repair })));
      const result = await Texts.of(pkg, options);
      const findings = {};
      for (const w of result.warnings) {
        const key = `warning\t${w.kind}\t${w.selector ?? ''}`;
        findings[key] = String(Number(findings[key] ?? 0) + 1);
      }
      // the inspection's findings by kind and selector, for the inspect rows (an inspection is the package's, whatever the view)
      Object.assign(findings, await inspectFindings(fixture));
      // the properties (core, app, custom) by their own names, as the findings table names them
      for (const [k, v] of Object.entries(result.metadata)) {
        if (v !== null && typeof v === 'object') for (const [pk, pv] of Object.entries(v)) findings[`metadata\t${pk}\t`] = String(pv);
        else findings[`metadata\t${k}\t`] = String(v);
      }
      // Markdown with the package for the quote style's indent, as docx4j's adapter writes it
      return { text: format === 'md' ? await MarkdownExporter.export(result, pkg) : PlainText.of(result), findings };
    },
    /**
     * The inspection (CR-036), in the runner's form, advertised since phase 3's end (REQ-901, 902, 904 to 907 and 1204).
     * REQ-903's `counts` is phase 4's.
     */
    async inspect(fixture) {
      const i = await inspection(fixture);
      return {
        findings: i.findings.map(inspectionRow),
        status: i.status,
        skipped: i.skipped.map(String),
        undecided: i.undecided.map(String),
        limitations: i.limitations,
      };
    },
  };
}

/** A block as the two sides' are compared: its address and the runs' boundaries and offsets, which a join moves, left out. */
function comparable(b) {
  const { address, joined, paraId, source, section, revisions, runs, rows, ...rest } = b;
  const out = [];
  for (const { text, officeOffset, ...format } of runs) {
    const key = JSON.stringify(format);
    const last = out[out.length - 1];
    if (last && last[0] === key && format.kind === 'TEXT') last[1] += text; else out.push([key, text]);
  }
  return { ...rest, runs: out, rows: rows.map((r) => r.cells.map((c) => c.blocks.map(comparable))) };
}

/**
 * The agreement test's engine: the walk's reading, and the resolved copy's with no view logic, each as its plain text, then
 * its Markdown, then its blocks, a line each (docx4j's compares the plain text; WD REQ-406 is of what a view reads, and the
 * Markdown and the block model hold formatting the plain text has no mark for, CR-012 section 33).
 */
export function agreementEngine() {
  const reading = async (result, pkg) => [PlainText.of(result), await new MarkdownExporter().export(result, pkg),
    ...result.blocks.map((b) => JSON.stringify(comparable(b)))].join('\n');
  const options = (view, all) => {
    const o = TextOptions.of({ view });
    if (all) { o.include('headers', 'footers'); o.comments = true; o.hidden = true; o.fieldCodes = true; }
    return o;
  };
  return {
    walk: async (pkg, view, all) => reading(await Texts.of(pkg, options(view, all)), pkg),
    resolved: async (copy, view, all) => reading(await Texts.ofResolved(copy, options(view, all)), copy),
  };
}
