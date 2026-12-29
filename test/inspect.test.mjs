// CR-036 phases 1 and 2: the inspector's frame, inventory and payloads, and the stored stories before any selection (WD
// section 9; docx4j 17.3.7's CR-050). The suite's inspection table holds every kind; until the adapter claims REQ-901
// (phase 3), the kinds built are held to the table's rows of those kinds, by occurrence and field, addresses included,
// and to the status rows (CR-036 section 3); the embedded faces' and metafiles' kinds are phase 3's. Then what the table
// does not pin: read-only, nothing fetched, the editor's view (D2), the address record changing no output (D7), a
// resolving load (D10), and docx4j's InspectTest where phases 1 and 2 reach.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  WordprocessingMLPackage, Inspect, Inspection, InspectFinding, TextOptions, AlternativeFormatInputPart, EmbeddedPackagePart,
  BinaryPart, Namespaces, CustomXmlDataStoragePart, Texts, PlainText, MarkdownExporter, FootnotesPart, HeaderPart,
} from '../dist/index.mjs';
import { PackageTrees, TextContext } from '../dist/model/text/TextContext.mjs';
import { Extractor } from '../dist/model/text/Extractor.mjs';
import { optionsOf } from '../dist/model/text/Texts.mjs';
import { inspectWithin } from '../dist/model/text/Inspect.mjs';
import { scanTags, decode } from '../dist/model/text/InspectPayloads.mjs';
import { compareInspection, table, addressStatement, INSPECTION_FIELDS, INSPECTION_KEY, HTML_READER_ABSENT } from './text-extraction/conformance.mjs';
import { textsAdapter } from './text-extraction/adapter.mjs';
import { unzipSync } from 'fflate';
import { bytesEqual, plain } from './helpers.mjs';

/** Two saves' entries alike, name for name and byte for byte (the zip's own bytes carry each save's time). */
function sameEntries(a, b, message) {
  const x = unzipSync(a), y = unzipSync(b);
  assert.deepEqual(Object.keys(y), Object.keys(x), message);
  for (const name of Object.keys(x)) assert.ok(bytesEqual(x[name], y[name]), `${message}: ${name}`);
}

const here = dirname(fileURLToPath(import.meta.url));
const suite = join(here, 'text-extraction', 'suite', 'phase0');
const load = async (name, options) => WordprocessingMLPackage.load(readFileSync(join(suite, name)), options);

/** The kinds phase 3 builds (CR-036 section 2.3): an embedded face's (D4) and a metafile's text (D5). Every other kind is built. */
const PHASE3 = new Set();
const built = (row) => !PHASE3.has(row.kind);

const inspectionKey = (r) => INSPECTION_KEY.map((k) => r[k] ?? '').join(' | ');

/** The statement an expected address waits for (D7, WD 0.106's REQ-1204 sentence): the runner's rule. */
const addressPending = addressStatement;

const ROWS = table(join(suite, 'expected-inspection.tsv'));
const STATUS = table(join(suite, 'expected-inspection-status.tsv'))
  .filter((s) => (s.capability ?? 'any') === 'any' || s.capability === HTML_READER_ABSENT);

test('CR-036 phases 1 and 2: the table\'s rows of every kind built, by occurrence and field, and every fixture\'s status, skipped and undecided entries', async () => {
  const adapter = textsAdapter();
  const pended = [];
  let compared = 0;
  for (const status of STATUS) {
    const fixture = status.fixture;
    const expected = ROWS.filter((r) => r.fixture === fixture && ((r.capability ?? 'any') === 'any' || r.capability === HTML_READER_ABSENT)
      && (r.pending ?? '') === '' && built(r));
    // through the adapter's hook, in the runner's form
    const inspection = await adapter.inspect(join(suite, fixture));
    const actual = inspection.findings.filter(built);
    const result = { findings: [], status: inspection.status, skipped: inspection.skipped, undecided: inspection.undecided, limitations: inspection.limitations };
    const checked = status;
    // an address in a container the text model doesn't read yet pends, its row's other fields compared (D7)
    const waiting = new Set();
    for (const r of expected) {
      const statement = addressPending(r.address);
      if (statement === undefined) continue;
      waiting.add(inspectionKey(r));
      pended.push(`${fixture} ${r.kind} ${r.address}: ${statement}`);
    }
    compareInspection(fixture, expected.filter((r) => !waiting.has(inspectionKey(r))), checked,
      { ...result, findings: actual.filter((r) => !waiting.has(inspectionKey(r))) });
    compareInspection(fixture, expected.filter((r) => waiting.has(inspectionKey(r))), checked,
      { ...result, findings: actual.filter((r) => waiting.has(inspectionKey(r))) }, INSPECTION_FIELDS.filter((f) => f !== 'address'));
    compared += expected.length;
  }
  assert.equal(compared, 227, 'the 17.3.7 table\'s rows of any environment and an HTML reader absent');
  // the seven addresses in a chart and in embedded packages (D7: CR-012's phases 5c and 5d), as section 2.4 counts them
  assert.deepEqual(pended, [
    'extraction-probe.docx chart.cached body/103/chart:0: REQ-511',
    'extraction-probe.docx embedded.slide_hidden body/139/object:0/slide:1/0: REQ-512',
    'extraction-probe-structure.docx embedded.sheet_hidden body/24/object:0/sheet:1/table/0/0/0: REQ-512',
    'extraction-probe-structure.docx embedded.sheet_very_hidden body/24/object:0/sheet:2/table/0/0/0: REQ-512',
    'extraction-probe-inspect.docx text.hidden body/44/object:0/body/1: REQ-512',
    'extraction-probe-inspect.docx embedded.row_hidden body/64/object:0/sheet:0/table/1/0/0: REQ-512',
    'extraction-probe-inspect.docx embedded.column_hidden body/64/object:0/sheet:0/table/0/1/0: REQ-512',
  ]);
  // the table's undecided entries, compared above: a background, a position, a header's anchor with no one section
  assert.deepEqual(STATUS.filter((s) => s.undecided !== '').map((s) => s.fixture), ['extraction-probe-inspect.docx']);
  // and what is left for phase 3, by kind
  const left = {};
  for (const r of ROWS.filter((r) => !built(r) && ((r.capability ?? 'any') === 'any' || r.capability === HTML_READER_ABSENT))) left[r.kind] = (left[r.kind] ?? 0) + 1;
  assert.deepEqual(left, {});
});

test('CR-036 phase 1: the inspection changes nothing: a save is byte for byte, no untouched part is unmarshalled, a live tree is unchanged', async () => {
  for (const { fixture } of STATUS) {
    const pkg = await load(fixture);
    const before = await pkg.save();
    const untouched = [...pkg.parts].filter((p) => p.isUnmarshalled === false).map((p) => p.partName.name);
    await Inspect.of(pkg);
    sameEntries(before, await pkg.save(), `${fixture}: the save after an inspection`);
    assert.deepEqual([...pkg.parts].filter((p) => p.isUnmarshalled === false).map((p) => p.partName.name), untouched, fixture);
    // a live tree: read, inspected, and read again alike
    const live = await load(fixture);
    const main = live.getMainDocumentPart();
    const tree = plain(await main.getContents());
    const settings = live.getMainDocumentPart().documentSettingsPart;
    const settingsTree = settings ? plain(await settings.getContents()) : undefined;
    await Inspect.of(live);
    assert.deepEqual(plain(main.contents), tree, fixture);
    if (settings) assert.deepEqual(plain(settings.contents), settingsTree, fixture);
  }
});

// --- building packages (docx4j InspectTest's Doc) ---------------------------------------------------

const NS = ' xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  + ' xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml"';
const encode = (s) => new TextEncoder().encode(s);

/** A package built in the test: parts added first, for their relationship ids, then the body. */
class Doc {
  static async create() {
    const d = new Doc();
    d.pkg = await WordprocessingMLPackage.createPackage();
    d.main = d.pkg.getMainDocumentPart();
    return d;
  }

  body = '';
  sectPr = '<w:sectPr/>';

  p(runs) {
    this.body += `<w:p>${runs}</w:p>`;
    return this;
  }

  chunk(name, type, data) {
    const part = new AlternativeFormatInputPart(name, type);
    part.setBytes(data);
    const id = this.main.addTargetPart(part).id;
    this.body += `<w:altChunk r:id="${id}"/>`;
    return id;
  }

  embed(name, docx) {
    const part = new EmbeddedPackagePart(name, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    part.setBytes(docx);
    const id = this.main.addTargetPart(part).id;
    this.p(`<w:r><w:object><o:OLEObject Type="Embed" ProgID="Word.Document.12" ShapeID="_x0000_i1" DrawAspect="Icon" ObjectID="_1" r:id="${id}"/></w:object></w:r>`);
  }

  done() {
    this.main.setBytes(encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document${NS}><w:body>${this.body}${this.sectPr}</w:body></w:document>`));
    return this.pkg;
  }

  async bytes() {
    return this.done().save();
  }
}

const run = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const hidden = (text) => `<w:r><w:rPr><w:vanish/></w:rPr><w:t>${text}</w:t></w:r>`;
const of = (i, kind) => i.findings.filter((f) => f.kind === kind);
const reasons = (i) => new Set(i.skipped.map((e) => e.reason));

function vbaProject() {
  const vba = new BinaryPart('/word/vbaProject.bin', 'application/vnd.ms-office.vbaProject', Namespaces.VBA_PROJECT);
  vba.setBytes(new Uint8Array([1, 2, 3, 4]));
  return vba;
}

/**
 * docx4j's nothingIsFetched: what a chunk, an embedded document's chunk, a field and a relationship name is reported, never
 * fetched (`fetch` and `XMLHttpRequest` throw while the inspection runs).
 */
test('CR-036 phases 1 and 2: nothing is fetched; what would be is reported (docx4j InspectTest.nothingIsFetched)', async () => {
  const base = 'http://cr036-missing.invalid/';
  const inner = await Doc.create();
  inner.chunk('/word/inner.htm', 'text/html', encode(`<html><body><img src='${base}inner.png'></body></html>`));
  inner.p(`<w:fldSimple w:instr=' INCLUDEPICTURE "${base}inner-field.png" \\d '>${run('INNER')}</w:fldSimple>`);
  const d = await Doc.create();
  d.chunk('/word/c1.htm', 'text/html', encode(`<html><head><link rel='stylesheet' href='${base}h.css'><script src='${base}h.js'></script></head>`
    + `<body onload='go()'><p>HTML_CHUNK</p><img src='${base}h.png'></body></html>`));
  d.chunk('/word/c2.xhtml', 'application/xhtml+xml', encode(`<html xmlns='http://www.w3.org/1999/xhtml'><head><link rel='stylesheet' href='`
    + `${base}x.css'/></head><body><p>XHTML_CHUNK</p><p><img src='${base}x.png' alt='x'/></p></body></html>`));
  d.chunk('/word/c3.mht', 'message/rfc822', encode('MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="B"\r\n\r\n--B\r\n'
    + 'Content-Type: text/html; charset="utf-8"\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\n'
    + `<html><head><link rel=3D"stylesheet" href=3D"${base}m.css"></head><body><p>MHT_CHUNK</p></body></html>\r\n--B--\r\n`));
  d.p(`<w:fldSimple w:instr=' INCLUDEPICTURE "${base}f.png" \\d '>${run('PIC')}</w:fldSimple>`);
  d.p(`<w:fldSimple w:instr=' INCLUDETEXT "${base}t.docx" '>${run('INCLUDED')}</w:fldSimple>`);
  d.p(`<w:fldSimple w:instr=' HYPERLINK "${base}page" '>${run('LINK')}</w:fldSimple>`);
  d.embed('/word/embeddings/inner.docx', await inner.bytes());
  d.main.getRelationshipsPart(true).addExternalRelationship(Namespaces.IMAGE, `${base}linked.png`);
  const pkg = d.done();
  const fetched = [];
  const saved = { fetch: globalThis.fetch, XMLHttpRequest: globalThis.XMLHttpRequest };
  globalThis.fetch = (url) => { fetched.push(String(url)); throw new Error('fetched'); };
  globalThis.XMLHttpRequest = class { open(_m, url) { fetched.push(String(url)); throw new Error('fetched'); } };
  let i;
  try {
    i = await Inspect.of(pkg);
    for (const { fixture } of STATUS) await Inspect.of(await load(fixture));
  } finally {
    globalThis.fetch = saved.fetch;
    if (saved.XMLHttpRequest === undefined) delete globalThis.XMLHttpRequest;
    else globalThis.XMLHttpRequest = saved.XMLHttpRequest;
  }
  assert.deepEqual(fetched, []);
  assert.equal(of(i, InspectFinding.ALTCHUNK_EXTERNAL_REF).length, 3);
  assert.equal(of(i, InspectFinding.ALTCHUNK_SCRIPT).length, 1);
  assert.equal(of(i, InspectFinding.RELATIONSHIP_EXTERNAL).length, 1);
  assert.equal(of(i, InspectFinding.FIELD_EXTERNAL).length, 3, 'two here, one in the embedded document');
  assert.equal(of(i, InspectFinding.HYPERLINK_WEB).length, 1);
  assert.deepEqual(of(i, InspectFinding.ALTCHUNK_EXTERNAL_REF).map((f) => f.summary), [
    `${base}h.css ${base}h.js ${base}h.png`, `${base}x.css ${base}x.png`, `${base}m.css`]);
  assert.ok(i.skipped.map(String).includes('depth@/word/embeddings/inner.docx|/word/inner.htm|'), i.skipped.join('; '));
  // without an HTML reader, each HTML chunk is skipped too, its scripts and references found (D6)
  for (const c of ['c1.htm', 'c2.xhtml', 'c3.mht']) assert.ok(i.skipped.map(String).includes(`not_decoded@|/word/${c}|`));
});

/**
 * docx4j's theAnonymisersInventoryIsFound: every part the anonymiser treats as a macro, an ActiveX control, custom XML, an
 * embedding, a chunk or the people part is a finding at that part, and every external relationship is a finding at its
 * relationship. By content type and relationship here, where docx4j tells the parts by class.
 */
test('CR-036 phase 1: the anonymiser\'s inventory is found (docx4j InspectTest)', async () => {
  let parts = 0, relationships = 0;
  for (const name of ['extraction-probe.docx', 'extraction-probe-external.docm', 'extraction-probe-structure.docx', 'extraction-probe-inspect.docx']) {
    const pkg = await load(name);
    const i = await Inspect.of(pkg);
    const at = new Map();
    for (const f of i.findings) {
      if (f.location.chain.length > 0) continue;
      if (!at.has(f.location.part)) at.set(f.location.part, new Set());
      at.get(f.location.part).add(f.kind);
    }
    const mrp = pkg.getMainDocumentPart().relationshipsPart;
    const embedded = new Set(mrp.list.filter((r) => r.type.endsWith('/package') || r.type.endsWith('/oleObject')).map((r) => mrp.getPart(r)));
    for (const p of pkg.parts) {
      const kind = p.contentType === 'application/vnd.ms-office.vbaProject' ? 'part.macro'
        : p.contentType === 'application/vnd.ms-office.activeX+xml' ? 'part.activex'
          // an ink part is related as custom XML is, and typed as a store here (docx4j's class tells them apart)
          : p instanceof CustomXmlDataStoragePart && p.contentType === 'application/xml' ? 'custom_xml'
            : embedded.has(p) ? 'object.embedded'
              : p instanceof AlternativeFormatInputPart ? 'altchunk'
                : p.contentType.endsWith('wordprocessingml.people+xml') ? 'people' : undefined;
      if (kind === undefined) continue;
      parts++;
      assert.ok(at.get(p.partName.name)?.has(kind), `${name}: ${kind} at ${p.partName.name}`);
    }
    for (const rp of [pkg.relationshipsPart, ...[...pkg.parts].map((p) => p.relationshipsPart)]) {
      for (const r of rp?.list ?? []) {
        if (r.targetMode !== 'External') continue;
        relationships++;
        assert.ok(i.findings.some((f) => f.location.chain.length === 0 && f.location.part === rp.partName.name && f.subject === r.target
          && (f.kind === 'relationship.external' || f.kind === 'hyperlink.web')), `${name}: ${r.target}`);
      }
    }
  }
  assert.equal(parts, 19, 'parts checked');
  assert.ok(relationships >= 8, `relationships checked: ${relationships}`);
});

// --- bounds (REQ-907) -----------------------------------------------------------------------------

function page(size) {
  let s = '<html><body>';
  while (s.length < size - 20) s += '<p>A_CHUNK_LINE</p>\n';
  return encode(`${s}</body></html>`);
}

test('CR-036 phase 1: the total bytes stop the inspection, the chunks not decoded skipped (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  const data = page(100 * 1024);
  for (let n = 0; n < 800; n++) d.chunk(`/word/c${String(n).padStart(4, '0')}.txt`, 'text/plain', data);
  const i = await Inspect.of(d.done());
  assert.equal(i.status, 'PARTIAL');
  assert.ok(reasons(i).has(Inspection.LIMIT_TOTAL_BYTES), [...reasons(i)].join());
  assert.equal(i.counts(undefined, 'plain').lowerBound, true);
  const decoded = of(i, InspectFinding.ALTCHUNK).length;
  assert.ok(decoded > 600 && decoded < 700, `chunks decoded: ${decoded}`);
  const stopped = i.skipped.filter((e) => e.reason === Inspection.LIMIT_TOTAL_BYTES && e.location.startsWith('|/word/c')).length;
  assert.equal(stopped, 800 - decoded + 1, 'every chunk not decoded is skipped');
});

test('CR-036 phase 1: a payload over its limit stops alone, a zip as it decompresses (docx4j InspectTest)', async () => {
  const big = await Doc.create();
  const filler = new BinaryPart('/word/media/filler.bin', 'application/octet-stream', Namespaces.IMAGE);
  filler.setBytes(new Uint8Array(17 * 1024 * 1024));
  big.main.addTargetPart(filler);
  big.p(run('BIG'));
  const bigDocx = await big.bytes();
  assert.ok(bigDocx.length < 1024 * 1024, 'the embedded package compresses');
  const d = await Doc.create();
  d.chunk('/word/a-big.htm', 'text/html', new Uint8Array(17 * 1024 * 1024).fill(0x20));
  d.chunk('/word/b-small.htm', 'text/html', encode('<html><body><script>void 0</script></body></html>'));
  d.embed('/word/embeddings/big.docx', bigDocx);
  const i = await Inspect.of(d.done());
  assert.equal(i.status, 'PARTIAL');
  assert.deepEqual(i.skipped.map(String).sort(), ['limit.payload_bytes@|/word/a-big.htm|', 'limit.payload_bytes@|/word/embeddings/big.docx|',
    'not_decoded@|/word/b-small.htm|']);
  assert.equal(of(i, InspectFinding.ALTCHUNK_SCRIPT).length, 1);
  assert.equal(of(i, InspectFinding.OBJECT_EMBEDDED).length, 1);
});

/** docx4j's theFindingsLimitStopsTheInspection: past 10,000 findings, hidden runs here, the inspection stops, PARTIAL. */
test('CR-036 phase 2: past 10,000 findings the inspection stops, what it had not inspected skipped, no address read (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  for (let n = 0; n < Inspect.MAX_FINDINGS + 200; n++) d.p(hidden(`HIDDEN_${n}`));
  const i = await Inspect.of(d.done());
  assert.equal(i.findings.length, Inspect.MAX_FINDINGS);
  assert.equal(i.status, 'PARTIAL');
  assert.ok(i.skipped.map(String).includes('limit.findings@|/word/document.xml|'), i.skipped.join('; '));
  assert.equal(i.counts(undefined, 'plain').lowerBound, true);
  assert.equal(i.findings[0].address, undefined, 'a stopped report is not read through the text model for its addresses');
});

/** The limit reached by what Office would fetch, found first: external relationships alone. */
test('CR-036 phase 1: past 10,000 findings found first the inspection stops before the stories', async () => {
  const d = await Doc.create();
  const rels = d.main.getRelationshipsPart(true);
  for (let n = 0; n < Inspect.MAX_FINDINGS + 200; n++) rels.addExternalRelationship(Namespaces.HYPERLINK, `https://example.com/${n}`);
  d.p(run('LINKS'));
  const i = await Inspect.of(d.done());
  assert.equal(i.findings.length, Inspect.MAX_FINDINGS);
  assert.equal(i.status, 'PARTIAL');
  assert.ok(i.skipped.map(String).includes('limit.findings@|/word/document.xml|'), i.skipped.join('; '));
  assert.equal(i.counts(undefined, 'plain').lowerBound, true);
  assert.equal(i.findings[0].address, undefined);
});

test('CR-036 phase 1: the elements walked are counted while a part is read, and past the budget the inspection stops (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  for (let n = 0; n < 200; n++) d.p(run(`PARAGRAPH_${n}`));
  const pkg = d.done();
  const i = await inspectWithin(pkg, { maxFindings: Inspect.MAX_FINDINGS, maxPayloadBytes: Inspect.MAX_PAYLOAD_BYTES,
    maxTotalBytes: Inspect.MAX_TOTAL_BYTES, maxElements: 500 });
  assert.equal(i.status, 'PARTIAL');
  assert.ok(i.skipped.map(String).includes('limit.elements@|/word/document.xml|'), i.skipped.join('; '));
  assert.equal((await Inspect.of(pkg)).status, 'COMPLETE');
});

// docx4j 3de8d48c5 (VERSION_17_3_10): its walk read the styles part before the package went on the walking stack, so a stop
// there read COMPLETE with nothing inspected; this walk puts the package on the stack first, as docx4j's does since
test('CR-036: the element budget spent in the styles part stops the inspection PARTIAL, the document not inspected (docx4j InspectTest, 3de8d48c5)', async () => {
  const d = await Doc.create();
  d.p(hidden('HIDDEN'));
  const styles = d.main.styleDefinitionsPart;
  const many = Array.from({ length: 300 }, (_, n) => `<w:style w:type="paragraph" w:styleId="Many${n}"><w:name w:val="Many ${n}"/></w:style>`).join('');
  styles.setBytes(encode(new TextDecoder().decode(await styles.getBytes()).replace('</w:styles>', `${many}</w:styles>`)));
  // fewer elements than the styles part alone has
  const i = await inspectWithin(d.done(), { maxFindings: Inspect.MAX_FINDINGS, maxPayloadBytes: Inspect.MAX_PAYLOAD_BYTES,
    maxTotalBytes: Inspect.MAX_TOTAL_BYTES, maxElements: 200 });
  assert.equal(i.status, 'PARTIAL');
  assert.ok(i.skipped.map(String).includes('limit.elements@|/word/document.xml|'), i.skipped.join('; '));
  const whole = await Inspect.of(d.pkg);
  assert.equal(whole.status, 'COMPLETE');
  assert.equal(whole.findings.filter((f) => f.kind === 'text.hidden').length, 1);
});

test('CR-036 phase 1: the skipped entries are listed to 1,000, and the rest counted (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  for (let n = 0; n < 1100; n++) d.chunk(`/word/r${String(n).padStart(4, '0')}.rtf`, 'text/rtf', encode('{\\rtf1 x}'));
  const i = await Inspect.of(d.done());
  assert.equal(i.skipped.length, Inspect.MAX_SKIPPED);
  assert.ok(i.skippedBeyond >= 100, `beyond: ${i.skippedBeyond}`);
  assert.equal(i.status, 'PARTIAL');
});

// --- locations ------------------------------------------------------------------------------------

/**
 * docx4j's nestedLocationsNameTheirPackage: two embedded documents each holding a VBA project and hidden text at one path,
 * four findings at four locations. The hidden text's address in the embedded document (`body/0/object:0/body/0` in docx4j)
 * waits on REQ-512, CR-012's phase 5d (D7).
 */
test('CR-036 phases 1 and 2: two embedded documents each holding a VBA project and hidden text: each finding names its package (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  for (const name of ['/word/embeddings/one.docx', '/word/embeddings/two.docx']) {
    const inner = await Doc.create();
    inner.main.addTargetPart(vbaProject());
    inner.p(hidden('NESTED_HIDDEN'));
    d.embed(name, await inner.bytes());
  }
  const i = await Inspect.of(d.done());
  const macros = of(i, InspectFinding.PART_MACRO);
  assert.deepEqual(macros.map((f) => f.location.toString()), ['/word/embeddings/one.docx|/word/vbaProject.bin|',
    '/word/embeddings/two.docx|/word/vbaProject.bin|']);
  assert.deepEqual(macros.map((f) => f.reveal.toString()), ['unextractable', 'unextractable']);
  assert.deepEqual(macros.map((f) => f.group(undefined, 'plain')), ['active', 'active']);
  const h = of(i, InspectFinding.TEXT_HIDDEN);
  assert.equal(h.length, 2);
  assert.equal(new Set([...macros, ...h].map((f) => f.location.toString())).size, 4);
  for (const f of h) assert.equal(f.location.chain.length, 1);
  assert.equal(h[0].location.path, '/w:document[1]/w:body[1]/w:p[1]/w:r[1]');
  assert.equal(h[0].reveal.toString(), 'options: hidden: true; embedded: true');
  assert.equal(h[0].address, undefined, 'REQ-512: the text model reads no embedded package yet');
  assert.equal(h[0].group(Object.assign(new TextOptions(), { embedded: true }), 'plain'), 'omitted');
  assert.equal(h[0].group(Object.assign(new TextOptions(), { embedded: true, hidden: true }), 'plain'), 'unseen');
});

test('CR-036 phase 1: the revision-session identifiers are one finding, their number its summary (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  d.p(run('RSIDS'));
  const pkg = d.done();
  pkg.getMainDocumentPart().documentSettingsPart.setBytes(encode(`<w:settings${NS}><w:rsids>`
    + '<w:rsidRoot w:val="00A1B2C3"/><w:rsid w:val="00A1B2C3"/><w:rsid w:val="00D4E5F6"/><w:rsid w:val="00778899"/></w:rsids></w:settings>'));
  const rsids = of(await Inspect.of(pkg), InspectFinding.RSIDS);
  assert.equal(rsids.length, 1);
  assert.equal(rsids[0].summary, '4');
  assert.equal(rsids[0].location.path, '/w:settings[1]/w:rsids[1]');
  assert.equal(rsids[0].group(undefined, 'plain'), 'info');
  assert.equal(rsids[0].reveal.form, 'unextractable');
});

test('CR-036 phase 1: w:updateFields is found first and placed with the settings, the document variables before it', async () => {
  const d = await Doc.create();
  d.p(run('SETTINGS'));
  const pkg = d.done();
  pkg.getMainDocumentPart().documentSettingsPart.setBytes(encode(`<w:settings${NS}><w:updateFields w:val="true"/>`
    + '<w:docVars><w:docVar w:name="a" w:val="VAR_A"/><w:docVar w:name="b" w:val="VAR_B"/></w:docVars><w:rsids><w:rsid w:val="00A1B2C3"/></w:rsids></w:settings>'));
  const i = await Inspect.of(pkg);
  assert.deepEqual(i.findings.map((f) => f.kind).filter((k) => k !== 'properties'), ['doc_vars', 'settings.update_fields', 'rsids']);
  const vars = of(i, InspectFinding.DOC_VARS)[0];
  assert.equal(vars.excerpt, 'VAR_A\nVAR_B');
  assert.equal(of(i, InspectFinding.SETTINGS_UPDATE_FIELDS)[0].location.path, '/w:settings[1]/w:updateFields[1]');
  // off, as Word reads it, is no finding
  pkg.getMainDocumentPart().documentSettingsPart.setBytes(encode(`<w:settings${NS}><w:updateFields w:val="off"/></w:settings>`));
  assert.deepEqual(of(await Inspect.of(pkg), InspectFinding.SETTINGS_UPDATE_FIELDS), []);
});

// --- membership (REQ-905) -------------------------------------------------------------------------

/** docx4j's membershipOnTheFixtures, its inventory half: the properties and an embedded workbook's hidden row. */
test('CR-036 phase 1: membership follows the options and the format, on the fixtures (docx4j InspectTest)', async () => {
  const probe = await Inspect.of(await load('extraction-probe.docx'));
  const properties = of(probe, InspectFinding.PROPERTIES)[0];
  assert.equal(properties.group(undefined, 'blocks'), 'info');
  assert.equal(properties.group(undefined, 'markdown'), 'omitted');
  assert.equal(properties.group(Object.assign(new TextOptions(), { metadata: true }), 'plain'), 'info');
  assert.equal(properties.address, undefined);
  const inspect = await Inspect.of(await load('extraction-probe-inspect.docx'));
  const row = of(inspect, InspectFinding.EMBEDDED_ROW_HIDDEN)[0];
  assert.equal(row.group(undefined, 'plain'), 'omitted');
  assert.equal(row.group(Object.assign(new TextOptions(), { embedded: true }), 'plain'), 'unseen');
  assert.deepEqual(row.location.chain, ['/word/embeddings/probe66.xlsx']);
  assert.equal(row.reveal.toString(), 'options: embedded: true');
  const counts = inspect.counts(undefined, 'plain');
  assert.equal(counts.unseen + counts.omitted + counts.active + counts.info, inspect.findings.length);
  assert.equal(counts.lowerBound, true);
});

/** docx4j's membershipFollowsTheOptions: white text in a hidden run, deleted text, text deleted in an insertion and inserted text, under each view and option. */
test('CR-036 phase 2: membership follows the options (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  d.p('<w:r><w:rPr><w:vanish/><w:color w:val="FFFFFF"/></w:rPr><w:t>WHITE_HIDDEN</w:t></w:r>');
  d.p('<w:del w:id="1" w:author="A" w:date="2026-10-19T00:00:00Z"><w:r><w:delText>DELETED_TEXT</w:delText></w:r></w:del>');
  d.p('<w:ins w:id="2" w:author="A" w:date="2026-10-19T00:00:00Z"><w:del w:id="3" w:author="B" w:date="2026-10-19T00:00:00Z">'
    + '<w:r><w:delText>DELETED_IN_INSERTION</w:delText></w:r></w:del></w:ins>');
  d.p('<w:ins w:id="4" w:author="A" w:date="2026-10-19T00:00:00Z"><w:r><w:t>INSERTED​MARK</w:t></w:r></w:ins>');
  const i = await Inspect.of(d.done());
  const defaults = new TextOptions(), hiddenOn = Object.assign(new TextOptions(), { hidden: true });
  const original = Object.assign(new TextOptions(), { view: 'original' }), markup = Object.assign(new TextOptions(), { view: 'markup' });
  const white = of(i, InspectFinding.TEXT_NEAR_BACKGROUND)[0];
  assert.equal(white.group(defaults, 'plain'), 'omitted');
  assert.equal(white.group(hiddenOn, 'plain'), 'unseen');
  assert.equal(of(i, InspectFinding.TEXT_HIDDEN)[0].reveal.toString(), 'options: hidden: true');
  const deleted = of(i, InspectFinding.REVISION_DELETED);
  assert.equal(deleted.length, 2);
  const [plainDeletion, nested] = deleted;
  assert.equal(plainDeletion.group(defaults, 'plain'), 'omitted');
  assert.equal(plainDeletion.group(original, 'plain'), 'unseen');
  assert.equal(plainDeletion.group(markup, 'plain'), 'unseen');
  assert.equal(plainDeletion.address, 'body/1');
  assert.equal(nested.group(original, 'plain'), 'omitted');
  assert.equal(nested.group(markup, 'plain'), 'unseen');
  assert.equal(nested.reveal.toString(), 'options: view: markup');
  const inserted = of(i, InspectFinding.CHARS_ZERO_WIDTH)[0];
  assert.equal(inserted.reveal.form, 'included');
  assert.equal(inserted.group(defaults, 'plain'), 'unseen');
  assert.equal(inserted.group(original, 'plain'), 'omitted', 'inserted content is not in the original view');
  assert.equal(inserted.group(markup, 'plain'), 'unseen');
  assert.equal(of(i, InspectFinding.REVISION_AUTHOR).length, 2);
});

/** docx4j's membershipOnTheFixtures, its stories' half: a picture's description and a comment. */
test('CR-036 phase 2: a picture\'s description and a comment are in the outputs their options name, on the fixtures (docx4j InspectTest)', async () => {
  const probe = await Inspect.of(await load('extraction-probe.docx'));
  const description = of(probe, InspectFinding.ALT_TEXT_DESCRIPTION).find((f) => f.reveal.form === 'options');
  assert.ok(description);
  assert.equal(description.group(undefined, 'plain'), 'omitted');
  assert.equal(description.group(undefined, 'markdown'), 'unseen');
  assert.equal(description.group(Object.assign(new TextOptions(), { altText: true }), 'plain'), 'unseen');
  const comment = of(probe, InspectFinding.COMMENT)[0];
  assert.equal(comment.group(undefined, 'plain'), 'omitted');
  assert.equal(comment.group(Object.assign(new TextOptions(), { view: 'markup' }), 'plain'), 'info');
});

/** Every run of one `w:t` or `w:delText` of two code points or more split into two runs, in any content list. */
function split(content) {
  let n = 0;
  for (let i = 0; i < (content?.length ?? 0); i++) {
    const o = content[i];
    const v = o?.value !== undefined && o?.name !== undefined ? o.value : o;
    if (v?.TYPE_NAME === 'org_docx4j_wml.R' && v.content?.length === 1) {
      const e = v.content[0];
      const local = e?.name?.localPart;
      const text = e?.value;
      if ((local === 't' || local === 'delText') && typeof text?.value === 'string') {
        const cps = [...text.value];
        if (cps.length >= 2) {
          const mid = Math.floor(cps.length / 2);
          const second = { ...v, content: [{ name: e.name, value: { ...text, value: cps.slice(mid).join(''), space: 'preserve' } }] };
          delete second.PARENT;
          text.value = cps.slice(0, mid).join('');
          text.space = 'preserve';
          content.splice(i + 1, 0, o === v ? second : { name: o.name, value: second });
          i++;
          n++;
          continue;
        }
      }
    }
    if (Array.isArray(v?.content)) n += split(v.content);
    else if (Array.isArray(v?.sdtContent?.content)) n += split(v.sdtContent.content);
  }
  return n;
}

/** docx4j's countsSurviveSplitRuns: the counts are the tally of the findings' groups, and splitting every run in two moves none (REQ-906). */
test('CR-036 phase 2: the counts are the findings\' tally, and splitting every run in two moves none of them (docx4j InspectTest)', async () => {
  const options = [undefined, { hidden: true }, { embedded: true }, { comments: true }, { view: 'original' }, { view: 'markup' }]
    .map((o) => (o === undefined ? undefined : Object.assign(new TextOptions(), o)));
  for (const name of ['extraction-probe.docx', 'extraction-probe-external.docm', 'extraction-probe-structure.docx', 'extraction-probe-inspect.docx']) {
    const pkg = await load(name);
    const before = await Inspect.of(pkg);
    const n = split((await pkg.getMainDocumentPart().getContents()).body.content);
    assert.ok(n > 0, `${name}: runs split ${n}`);
    const after = await Inspect.of(pkg);
    for (const o of options) {
      for (const format of ['plain', 'markdown', 'blocks']) {
        const c = before.counts(o, format);
        const tally = { unseen: 0, omitted: 0, active: 0, info: 0 };
        for (const f of before.findings) tally[f.group(o, format)]++;
        for (const g of Object.keys(tally)) assert.equal(c[g], tally[g], `${name} ${g}`);
        assert.deepEqual(after.counts(o, format), c, `${name} ${format} ${o?.view ?? 'defaults'}`);
      }
    }
  }
});

/** docx4j's rowAndCellMarksDecideMembership: a row or cell deleted (inserted) by its own mark is out of the accepted (original) view. */
test('CR-036 phase 2: a row\'s or a cell\'s own mark decides membership, as the text model reads it (docx4j InspectTest)', async () => {
  const mark = ' w:author="A" w:date="2026-10-19T00:00:00Z"/>';
  const d = await Doc.create();
  d.body += '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>'
    + `<w:tr><w:tc><w:p>${run('KEEP')}</w:p></w:tc><w:tc><w:p>${run('KEEP')}</w:p></w:tc></w:tr>`
    + `<w:tr><w:trPr><w:del w:id="1"${mark}</w:trPr><w:tc><w:p>${hidden('ROW_DELETED')}</w:p></w:tc><w:tc><w:p/></w:tc></w:tr>`
    + `<w:tr><w:trPr><w:ins w:id="2"${mark}</w:trPr><w:tc><w:p>${hidden('ROW_INSERTED')}</w:p></w:tc><w:tc><w:p/></w:tc></w:tr>`
    + `<w:tr><w:tc><w:tcPr><w:cellDel w:id="3"${mark}</w:tcPr><w:p>${hidden('CELL_DELETED')}</w:p></w:tc>`
    + `<w:tc><w:tcPr><w:cellIns w:id="4"${mark}</w:tcPr><w:p>${hidden('CELL_INSERTED')}</w:p></w:tc></w:tr></w:tbl>`;
  const pkg = d.done();
  const hiddenOn = Object.assign(new TextOptions(), { hidden: true });
  const original = Object.assign(new TextOptions(), { hidden: true, view: 'original' });
  const accepted = await Texts.plainText(pkg, { hidden: true });
  const rejected = await Texts.plainText(pkg, { hidden: true, view: 'original' });
  const i = await Inspect.of(pkg);
  const byText = new Map(of(i, InspectFinding.TEXT_HIDDEN).map((f) => [f.excerpt, f]));
  assert.deepEqual([...byText.keys()], ['ROW_DELETED', 'ROW_INSERTED', 'CELL_DELETED', 'CELL_INSERTED']);
  for (const f of byText.values()) {
    const deleted = f.excerpt.endsWith('_DELETED');
    assert.equal(accepted.includes(f.excerpt), !deleted, f.excerpt);
    assert.equal(rejected.includes(f.excerpt), deleted, f.excerpt);
    assert.equal(f.group(hiddenOn, 'plain'), deleted ? 'omitted' : 'unseen', f.excerpt);
    assert.equal(f.group(original, 'plain'), deleted ? 'unseen' : 'omitted', f.excerpt);
  }
  assert.equal(byText.get('ROW_DELETED').reveal.toString(), 'options: view: original; hidden: true');
  assert.equal(byText.get('ROW_DELETED').address, 'body/0/1/0/0');
  assert.equal(byText.get('CELL_DELETED').address, 'body/0/3/0/0');
  assert.equal(of(i, InspectFinding.REVISION_DELETED).length, 0, 'a row\'s or a cell\'s mark alone is no deleted text');
});

/** docx4j's placeholderContentNeedsPlaceholders. */
test('CR-036 phase 2: text in a control showing its placeholder is in the output under placeholders: true only (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  d.p('<w:sdt><w:sdtPr><w:showingPlcHdr/></w:sdtPr><w:sdtContent><w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr>'
    + '<w:t>WHITE_PLACEHOLDER</w:t></w:r></w:sdtContent></w:sdt>');
  const pkg = d.done();
  const none = Object.assign(new TextOptions(), { placeholders: false });
  assert.ok((await Texts.plainText(pkg)).includes('WHITE_PLACEHOLDER'));
  assert.ok(!(await Texts.plainText(pkg, { placeholders: false })).includes('WHITE_PLACEHOLDER'));
  const i = await Inspect.of(pkg);
  const white = of(i, InspectFinding.TEXT_NEAR_BACKGROUND)[0];
  assert.equal(white.reveal.form, 'included');
  assert.equal(white.group(undefined, 'plain'), 'unseen');
  assert.equal(white.group(none, 'plain'), 'omitted');
  assert.equal(of(i, InspectFinding.SDT_PLACEHOLDER).length, 1);
});

/** docx4j's notesReferencedFromHeaders. */
test('CR-036 phase 2: a note reached only through a used header is read with the headers; one referenced only from an unused header, never (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  d.p(run('BODY'));
  const notes = new FootnotesPart();
  notes.setBytes(encode(`<w:footnotes${NS}><w:footnote w:id="1"><w:p>${run('UNUSED_HEADER_NOTE')}</w:p></w:footnote>`
    + `<w:footnote w:id="2"><w:p>${run('USED_HEADER_NOTE')}</w:p></w:footnote></w:footnotes>`));
  d.main.addTargetPart(notes);
  const header = (name, noteId) => {
    const h = new HeaderPart(name);
    h.setBytes(encode(`<w:hdr${NS}><w:p>${run('HEADER')}<w:r><w:footnoteReference w:id="${noteId}"/></w:r></w:p></w:hdr>`));
    return d.main.addTargetPart(h).id;
  };
  const used = header('/word/header1.xml', '2');
  header('/word/header2.xml', '1');
  d.sectPr = `<w:sectPr><w:headerReference w:type="default" r:id="${used}"/></w:sectPr>`;
  const pkg = d.done();
  assert.ok(!(await Texts.plainText(pkg)).includes('USED_HEADER_NOTE'));
  assert.ok((await Texts.plainText(pkg, { include: 'headers' })).includes('USED_HEADER_NOTE'));
  assert.ok(!(await Texts.plainText(pkg, { include: 'headers' })).includes('UNUSED_HEADER_NOTE'));
  const i = await Inspect.of(pkg);
  const note = of(i, InspectFinding.NOTE);
  assert.equal(note.length, 1);
  assert.equal(note[0].excerpt, 'USED_HEADER_NOTE');
  assert.equal(note[0].reveal.toString(), 'options: include: headers');
  assert.equal(note[0].group(undefined, 'plain'), 'omitted');
  assert.equal(note[0].group(optionsOf({ include: 'headers' }), 'plain'), 'info');
  assert.ok(of(i, InspectFinding.STORY_UNUSED).map((f) => f.excerpt).includes('UNUSED_HEADER_NOTE'));
});

/**
 * docx4j's smartArtDataTheDrawingDoesNotShow: none in Word's own save of the probe (case 35), one point's where the drawing
 * is stale. Its address in the SmartArt (`body/105/smartart:0/2` in docx4j) waits on REQ-511, CR-012's phase 5c (D7).
 */
test('CR-036 phase 2: SmartArt data its drawing part does not show (docx4j InspectTest)', async () => {
  const bytes = readFileSync(join(here, 'text-extraction', 'suite', 'extraction-probe.word-resave.docx'));
  const pkg = await WordprocessingMLPackage.load(bytes);
  assert.deepEqual(of(await Inspect.of(pkg), InspectFinding.SMARTART_DATA), []);
  const drawing = [...pkg.parts].find((p) => p.partName.name === '/word/diagrams/drawing1.xml');
  const xml = new TextDecoder().decode(unzipSync(bytes)['word/diagrams/drawing1.xml']);
  assert.ok(xml.includes('SMA35_CHILD_TWO'));
  drawing.setXml(xml.replace('SMA35_CHILD_TWO', 'SMA35_STALE'));
  const data = of(await Inspect.of(pkg), InspectFinding.SMARTART_DATA);
  assert.equal(data.length, 1);
  const f = data[0];
  assert.equal(f.excerpt, 'SMA35_CHILD_TWO');
  assert.equal(f.location.part, '/word/diagrams/data1.xml');
  assert.equal(f.location.path, '/dgm:dataModel[1]/dgm:ptLst[1]/dgm:pt[2]');
  assert.equal(f.address, undefined, 'REQ-511: the text model reads no SmartArt yet');
  assert.equal(f.visible, 'no');
  assert.equal(f.reveal.form, 'included');
  assert.equal(f.group(undefined, 'plain'), 'unseen');
  assert.equal(f.group(Object.assign(new TextOptions(), { smartart: false }), 'plain'), 'omitted');
});

// --- the address record changes no output (D7) -----------------------------------------------------

/** Every `.docx` and `.docm` under a directory, recursively. */
function documents(dir) {
  const out = [];
  for (const e of readdirSync(dir, { withFileTypes: true })) {
    if (e.isDirectory()) out.push(...documents(join(dir, e.name)));
    else if (e.name.endsWith('.docx') || e.name.endsWith('.docm')) out.push(join(dir, e.name));
  }
  return out.sort();
}

/**
 * The text model's blocks, plain text and Markdown with the inspector's record on and off: identical, for every document the
 * text goldens read (CR-012 phase 6: test/fixtures/ and test/text-extraction/), in the default reading and one with the
 * options the inspector's readings use most.
 */
test('CR-036 D7: the Extractor\'s address record changes no output', async () => {
  let read = 0, recorded = 0;
  for (const file of [...documents(join(here, 'fixtures')), ...documents(join(here, 'text-extraction'))]) {
    let pkg;
    try {
      pkg = await WordprocessingMLPackage.load(readFileSync(file));
    } catch {
      continue; // a file the load refuses (the suite's refusals)
    }
    for (const init of [{}, { hidden: true, include: 'headers,footers,glossary', comments: true, view: 'markup', field_codes: true }]) {
      const reading = async (record) => {
        const o = optionsOf(init);
        const trees = await PackageTrees.read(pkg);
        const context = new TextContext(trees);
        context.view = o.view;
        if (o.includes.has('glossary')) await trees.readGlossary();
        const x = new Extractor(trees, o, 'view', context);
        if (record) x.sources = new Map();
        const r = x.extract();
        return { blocks: JSON.stringify(r.blocks, (k, v) => (k === 'source' || k === 'PARENT' ? undefined : v)), plain: PlainText.of(r),
          markdown: await MarkdownExporter.export(r), recorded: x.sources?.size ?? 0 };
      };
      let off;
      try {
        off = await reading(false);
      } catch {
        continue; // a package the text model refuses (an unreadable part: CR-012 section 28)
      }
      const on = await reading(true);
      assert.equal(on.blocks, off.blocks, file);
      assert.equal(on.plain, off.plain, file);
      assert.equal(on.markdown, off.markdown, file);
      recorded += on.recorded;
      read++;
    }
  }
  assert.ok(read > 500, `readings: ${read}`);
  assert.ok(recorded > 10000, `sources recorded: ${recorded}`);
});

// --- a resolving load (D10) ------------------------------------------------------------------------

test('CR-036 D10: a part a resolving load took mc:AlternateContent out of is skipped, the inspection PARTIAL', async () => {
  const kept = await Inspect.of(await load('extraction-probe.docx'));
  const resolved = await Inspect.of(await load('extraction-probe.docx', { mcePreprocess: true }));
  assert.ok(of(kept, InspectFinding.MCE_BRANCH).length > 0);
  assert.deepEqual(of(resolved, InspectFinding.MCE_BRANCH).filter((f) => f.location.chain.length === 0 && f.location.part === '/word/document.xml'), []);
  assert.equal(resolved.status, 'PARTIAL');
  assert.ok(resolved.skipped.map(String).includes('mce.resolved@|/word/document.xml|'), resolved.skipped.join('; '));
  // a document holding none is complete under a resolving load
  const structure = await Inspect.of(await load('extraction-probe-structure.docx', { mcePreprocess: true }));
  assert.equal(structure.skipped.filter((e) => e.reason === 'mce.resolved').length, 0);
});

// --- the payloads ---------------------------------------------------------------------------------

/**
 * docx4j's chunkEncodingsAndScriptURIs: a chunk is read in its own encoding (UTF-16 with a byte order mark, a declared
 * charset), and a `javascript:` URI is a handler, not a reference. UTF-16 without a byte order mark is read as its bytes say.
 */
test('CR-036 phase 1: a chunk read in its own encoding, and a javascript: URI a handler (docx4j InspectTest)', async () => {
  const utf16le = (s) => new Uint8Array(Buffer.from(s, 'utf16le'));
  const utf16be = (s) => { const b = Buffer.from(s, 'utf16le'); b.swap16(); return new Uint8Array(b); };
  const d = await Doc.create();
  d.chunk('/word/bom.htm', 'text/html', utf16le('﻿<html><body><script>go()</script></body></html>'));
  d.chunk('/word/be.htm', 'text/html', utf16be('<html><body onload=\'go()\'></body></html>'));
  d.chunk('/word/js.htm', 'text/html', encode('<html><body><a href=\' java\tscript:go()\'>j</a></body></html>'));
  d.chunk('/word/plain.htm', 'text/html', encode('<html><body><p>café</p></body></html>'));
  const i = await Inspect.of(d.done());
  assert.deepEqual(of(i, InspectFinding.ALTCHUNK_SCRIPT).map((f) => f.location.part), ['/word/bom.htm', '/word/js.htm']);
  assert.deepEqual(of(i, InspectFinding.ALTCHUNK_EXTERNAL_REF), []);
  const declared = '<html><head><meta charset=windows-1252></head><body><p>café</p></body></html>';
  assert.equal(decode(new Uint8Array(Buffer.from(declared, 'latin1'))), declared);
  const xhtml = '<?xml version=\'1.0\' encoding=\'ISO-8859-1\'?><html><p>é</p></html>';
  assert.equal(decode(new Uint8Array(Buffer.from(xhtml, 'latin1'))), xhtml);
  assert.equal(scanTags('<a href=\'JavaScript:go()\'>j</a>').script, true);
});

test('CR-036 phase 1: the tag scanner reads 16 MB of script elements in one pass (docx4j InspectTest)', () => {
  const s = '<SCRIPT>x</SCRIPT>'.repeat(Math.ceil((16 << 20) / 18));
  const t0 = Date.now();
  assert.equal(scanTags(s).script, true);
  assert.ok(Date.now() - t0 < 30000);
});

/** docx4j's theTagScannerAgreesWithJsoup, jsoup's answers written out: neither reads a comment or a script's body as markup. */
test('CR-036 phase 1: the tag scanner finds what an HTML parser does (docx4j InspectTest)', () => {
  const cases = [
    ['<p>none</p>', false, []],
    ['<SCRIPT>x</SCRIPT>', true, []],
    ['<body ONLOAD=go()>', true, []],
    ['<img src=http://h/i.png>', false, ['http://h/i.png']],
    ['<img src=\'#frag\'><a href="mailto:x@y">m</a><a href=\'data:,x\'>d</a>', false, []],
    ['<table><tr><td background="b.png">t</td></tr></table>', false, ['b.png']],
    ['<!-- <img src=\'http://h/c.png\'> --><p>c</p>', false, []],
    ['<script>document.write(\'<img src=http://h/w.png>\')</script>', true, []],
    ['<a href = \'rel/page.htm\' >r</a><link rel=stylesheet href=s.css>', false, ['rel/page.htm', 's.css']],
  ];
  for (const [page, script, refs] of cases) assert.deepEqual(scanTags(page), { script, refs }, page);
});

test('CR-036 phase 1: every inspection states REQ-904\'s limitations, each starting with its identifier (docx4j InspectTest)', async () => {
  const i = await Inspect.of(await load('extraction-probe-structure.docx'));
  assert.deepEqual(i.limitations.map((l) => l.substring(0, l.indexOf(':'))), ['layout.covered', 'layout.position', 'layout.clipped',
    'background.image', 'font.careful_swap', 'payload.opaque', 'chart.workbook', 'image.text', 'value.unmeasured', 'intent']);
});

// --- the package as read (load findings, the main part) ---------------------------------------------

test('CR-036 phase 1: what the load read around, and a main part whose root reads as nothing, make the inspection partial', async () => {
  const root = await WordprocessingMLPackage.load(readFileSync(join(here, 'main-part-root', 'or-10-hdr.docx')));
  const i = await Inspect.of(root);
  assert.equal(i.status, 'PARTIAL');
  assert.deepEqual(i.skipped.map(String), ['part.unexpected_root@|/word/document.xml|']);
  const wiring = await WordprocessingMLPackage.load(readFileSync(join(here, 'package-wiring', 'two-main-rels-document-first.docx')), { repair: 'word' });
  const w = await Inspect.of(wiring);
  assert.equal(w.status, 'PARTIAL');
  assert.deepEqual(w.skipped.map(String), [`package.multiple_main_parts@|${wiring.multipleMainParts.partName}|`]);
});

// --- the editor's view (D2) ----------------------------------------------------------------------

/** The editor's `textPackageOver` (ED-008 section 3.1): the package, its main part answering its contents with a tree given. */
function viewOver(pkg, document) {
  const main = pkg.getMainDocumentPart();
  const contents = new Set(['readContents', 'getContents', 'contents']);
  const mainView = new Proxy(main, {
    get(target, prop) {
      if (contents.has(prop)) return prop === 'contents' ? document : () => Promise.resolve(document);
      const value = Reflect.get(target, prop, target);
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
  return new Proxy(pkg, {
    get(target, prop) {
      if (prop === 'getMainDocumentPart') return () => mainView;
      const value = Reflect.get(target, prop, target);
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
}

/** Whether a tree holds a string, PARENT links not followed. */
function holds(node, value, seen = new Set()) {
  if (node === value) return true;
  if (typeof node !== 'object' || node === null || seen.has(node)) return false;
  seen.add(node);
  for (const [k, v] of Object.entries(node)) if (k !== 'PARENT' && holds(v, value, seen)) return true;
  return false;
}

test('CR-036 D2: a host\'s view of the package is inspected with its own main part tree, by every route, the package left untouched', async () => {
  const pkg = await load('extraction-probe-inspect.docx');
  const before = await pkg.save();
  const main = pkg.getMainDocumentPart();
  const id = main.relationshipsPart.list.find((r) => r.target.endsWith('probe66.xlsx')).id;
  // the edited tree: the file's, the paragraph holding the workbook's OLE object deleted
  const edited = await main.readContents();
  edited.body.content = edited.body.content.filter((block) => !holds(block, id));
  const own = await Inspect.of(pkg);
  const viewed = await Inspect.of(viewOver(pkg, edited));
  const embedded = (i) => of(i, InspectFinding.OBJECT_EMBEDDED).map((f) => f.location.part);
  assert.ok(embedded(own).includes('/word/embeddings/probe66.xlsx'));
  assert.ok(!embedded(viewed).includes('/word/embeddings/probe66.xlsx'));
  assert.equal(of(viewed, InspectFinding.EMBEDDED_ROW_HIDDEN).length, 0);
  assert.equal(own.findings.length - viewed.findings.length, 3, 'the object and its row and column');
  // the main document's findings are the edited tree's: after the deleted paragraph, at its paths and addresses, one block up
  const story = (i) => i.findings.filter((f) => f.location.chain.length === 0 && f.location.part === '/word/document.xml');
  const ownHidden = story(own), viewedHidden = story(viewed);
  assert.equal(viewedHidden.length, ownHidden.length);
  const index = (path) => Number(/w:body\[1\]\/w:(?:p|tbl|sdt)\[(\d+)\]/.exec(path)?.[1]);
  let shifted = 0;
  for (let k = 0; k < ownHidden.length; k++) {
    const a = ownHidden[k], b = viewedHidden[k];
    assert.equal(b.excerpt, a.excerpt);
    if (b.location.path === a.location.path) continue;
    shifted++;
    assert.equal(index(b.location.path), index(a.location.path) - 1, b.location.path);
    const block = (x) => Number(/^body\/(\d+)/.exec(x)?.[1]);
    if (a.address !== undefined) assert.equal(block(b.address), block(a.address) - 1, b.address);
  }
  assert.ok(shifted > 0, 'some findings follow the deleted paragraph');
  assert.equal(main.isUnmarshalled, false);
  sameEntries(before, await pkg.save(), 'the package under the view');
});

test('REQ-905, REQ-712: a number the plain text would fuse is information there where ~~ stands at every boundary (docx4j FormattingJoinTest)', async () => {
  const r = (rPr, t) => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const [STRIKE, SUP] = ['<w:strike/>', '<w:vertAlign w:val="superscript"/>'];
  const figures = r(STRIKE, '1.316') + r('', '1.335');
  const joinOf = async (runs) => {
    const found = of(await Inspect.of((await Doc.create()).p(runs).done()), InspectFinding.TEXT_FORMATTING_JOIN);
    assert.equal(found.length, 1, runs);
    return found[0];
  };
  const struck = await joinOf(figures);
  assert.equal(struck.group(new TextOptions(), 'plain'), 'info');
  assert.equal(struck.group(undefined, 'plain'), 'info');
  assert.equal(struck.group(TextOptions.of({ struck: 'asis' }), 'plain'), 'unseen');
  for (const format of ['markdown', 'blocks']) assert.equal(struck.group(TextOptions.of({ struck: 'asis' }), format), 'info');
  // nothing in plain text sets a superscript apart, one boundary of two included
  assert.equal((await joinOf(r('', '48,210') + r(SUP, '3'))).group(new TextOptions(), 'plain'), 'unseen');
  assert.equal((await joinOf(figures + r(SUP, '3'))).group(new TextOptions(), 'plain'), 'unseen');
  assert.equal((await joinOf(r(STRIKE, '1') + r(`<w:dstrike/>${SUP}`, '2'))).group(new TextOptions(), 'plain'), 'unseen', 'struck both sides, one of them raised');
  // two boundaries, each with ~~ at it
  assert.equal((await joinOf(figures + r('<w:dstrike/>', '7'))).group(new TextOptions(), 'plain'), 'info');
});
