// CR-036 phase 1: the inspector's frame, inventory and payloads (WD section 9; docx4j 17.3.7's CR-050). The suite's
// inspection table holds every kind; until the adapter claims REQ-901 (phase 3), each phase holds the kinds it builds to
// the table's rows of those kinds, by occurrence and field, and to the status rows (CR-036 section 3). Then what the
// table does not pin: read-only, nothing fetched, the editor's view (D2), and docx4j's InspectTest where phase 1 reaches.
import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  WordprocessingMLPackage, Inspect, Inspection, InspectFinding, TextOptions, AlternativeFormatInputPart, EmbeddedPackagePart,
  BinaryPart, Namespaces, CustomXmlDataStoragePart,
} from '../dist/index.mjs';
import { inspectWithin } from '../dist/model/text/Inspect.mjs';
import { scanTags, decode } from '../dist/model/text/InspectPayloads.mjs';
import { compareInspection, table, INSPECTION_FIELDS, INSPECTION_KEY, HTML_READER_ABSENT } from './text-extraction/conformance.mjs';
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

/** The kinds phase 1 builds (CR-036 section 2.3), and the relationship form of `hyperlink.web`; the field form is phase 2's. */
const PHASE1 = new Set(['part.macro', 'part.activex', 'part.unknown', 'ink', 'people', 'properties', 'custom_xml', 'doc_vars', 'rsids',
  'settings.update_fields', 'relationship.external', 'altchunk', 'altchunk.script', 'altchunk.external_ref', 'object.embedded',
  'embedded.sheet_hidden', 'embedded.sheet_very_hidden', 'embedded.slide_hidden', 'embedded.row_hidden', 'embedded.column_hidden',
  'embedded.notes']);
const phase1 = (row) => PHASE1.has(row.kind) || (row.kind === 'hyperlink.web' && row.part.includes('/_rels/'));

const inspectionKey = (r) => INSPECTION_KEY.map((k) => r[k] ?? '').join(' | ');

/**
 * The statement an expected address waits for (D7, WD 0.106's REQ-1204 sentence): by the REQ-519 segments it holds. Every
 * other address is phase 2's, and every phase 1 row's other address is empty.
 */
function addressPending(address) {
  if (/(^|\/)(chart|smartart):/.test(address)) return 'REQ-511';
  if (/(^|\/)object:/.test(address)) return 'REQ-512';
  if (/(^|\/)altchunk:/.test(address)) return 'REQ-513';
  return address === '' ? undefined : 'CR-036 phase 2';
}

const ROWS = table(join(suite, 'expected-inspection.tsv'));
const STATUS = table(join(suite, 'expected-inspection-status.tsv'))
  .filter((s) => (s.capability ?? 'any') === 'any' || s.capability === HTML_READER_ABSENT);

test('CR-036 phase 1: the table\'s rows of phase 1\'s kinds, by occurrence and field, and every fixture\'s status and skipped entries', async () => {
  const adapter = textsAdapter();
  const pended = [];
  let compared = 0;
  for (const status of STATUS) {
    const fixture = status.fixture;
    const expected = ROWS.filter((r) => r.fixture === fixture && ((r.capability ?? 'any') === 'any' || r.capability === HTML_READER_ABSENT)
      && (r.pending ?? '') === '' && phase1(r));
    // through the adapter's hook, in the runner's form
    const inspection = await adapter.inspect(join(suite, fixture));
    const actual = inspection.findings.filter(phase1);
    // the undecided entries are phase 2's (a background, a position): none yet, and the table's pend
    assert.deepEqual(inspection.undecided, [], fixture);
    const result = { findings: [], status: inspection.status, skipped: inspection.skipped, undecided: [], limitations: inspection.limitations };
    const checked = { ...status, undecided: '' };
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
  assert.equal(compared, 55, 'the phase 1 rows of the 17.3.7 table');
  // the five embedded packages' rows (D7: CR-012 phase 5d)
  assert.deepEqual(pended, [
    'extraction-probe.docx embedded.slide_hidden body/139/object:0/slide:1/0: REQ-512',
    'extraction-probe-structure.docx embedded.sheet_hidden body/24/object:0/sheet:1/table/0/0/0: REQ-512',
    'extraction-probe-structure.docx embedded.sheet_very_hidden body/24/object:0/sheet:2/table/0/0/0: REQ-512',
    'extraction-probe-inspect.docx embedded.row_hidden body/64/object:0/sheet:0/table/1/0/0: REQ-512',
    'extraction-probe-inspect.docx embedded.column_hidden body/64/object:0/sheet:0/table/0/1/0: REQ-512',
  ]);
  // the table's undecided entries, phase 2's
  assert.deepEqual(STATUS.filter((s) => s.undecided !== '').map((s) => s.fixture), ['extraction-probe-inspect.docx']);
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
    this.main.setBytes(encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document${NS}><w:body>${this.body}<w:sectPr/></w:body></w:document>`));
    return this.pkg;
  }

  async bytes() {
    return this.done().save();
  }
}

const run = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const of = (i, kind) => i.findings.filter((f) => f.kind === kind);
const reasons = (i) => new Set(i.skipped.map((e) => e.reason));

function vbaProject() {
  const vba = new BinaryPart('/word/vbaProject.bin', 'application/vnd.ms-office.vbaProject', Namespaces.VBA_PROJECT);
  vba.setBytes(new Uint8Array([1, 2, 3, 4]));
  return vba;
}

/**
 * docx4j's nothingIsFetched, phase 1's half: what a chunk, an embedded document's chunk and a relationship name is reported,
 * never fetched (`fetch` and `XMLHttpRequest` throw while the inspection runs). The fields' half is phase 2's.
 */
test('CR-036 phase 1: nothing is fetched; what would be is reported (docx4j InspectTest.nothingIsFetched)', async () => {
  const base = 'http://cr036-missing.invalid/';
  const inner = await Doc.create();
  inner.chunk('/word/inner.htm', 'text/html', encode(`<html><body><img src='${base}inner.png'></body></html>`));
  inner.p(run('INNER'));
  const d = await Doc.create();
  d.chunk('/word/c1.htm', 'text/html', encode(`<html><head><link rel='stylesheet' href='${base}h.css'><script src='${base}h.js'></script></head>`
    + `<body onload='go()'><p>HTML_CHUNK</p><img src='${base}h.png'></body></html>`));
  d.chunk('/word/c2.xhtml', 'application/xhtml+xml', encode(`<html xmlns='http://www.w3.org/1999/xhtml'><head><link rel='stylesheet' href='`
    + `${base}x.css'/></head><body><p>XHTML_CHUNK</p><p><img src='${base}x.png' alt='x'/></p></body></html>`));
  d.chunk('/word/c3.mht', 'message/rfc822', encode('MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="B"\r\n\r\n--B\r\n'
    + 'Content-Type: text/html; charset="utf-8"\r\nContent-Transfer-Encoding: quoted-printable\r\n\r\n'
    + `<html><head><link rel=3D"stylesheet" href=3D"${base}m.css"></head><body><p>MHT_CHUNK</p></body></html>\r\n--B--\r\n`));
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

/** docx4j's test fills the limit with hidden runs (phase 2's); here external relationships, found first, do. */
test('CR-036 phase 1: past 10,000 findings the inspection stops, what it had not inspected skipped (docx4j InspectTest)', async () => {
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

test('CR-036 phase 1: the skipped entries are listed to 1,000, and the rest counted (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  for (let n = 0; n < 1100; n++) d.chunk(`/word/r${String(n).padStart(4, '0')}.rtf`, 'text/rtf', encode('{\\rtf1 x}'));
  const i = await Inspect.of(d.done());
  assert.equal(i.skipped.length, Inspect.MAX_SKIPPED);
  assert.ok(i.skippedBeyond >= 100, `beyond: ${i.skippedBeyond}`);
  assert.equal(i.status, 'PARTIAL');
});

// --- locations ------------------------------------------------------------------------------------

/** docx4j's nestedLocationsNameTheirPackage, its macro half (the hidden text is phase 2's). */
test('CR-036 phase 1: two embedded documents each holding a VBA project: two findings, each naming its package (docx4j InspectTest)', async () => {
  const d = await Doc.create();
  for (const name of ['/word/embeddings/one.docx', '/word/embeddings/two.docx']) {
    const inner = await Doc.create();
    inner.main.addTargetPart(vbaProject());
    inner.p(run('NESTED'));
    d.embed(name, await inner.bytes());
  }
  const i = await Inspect.of(d.done());
  const macros = of(i, InspectFinding.PART_MACRO);
  assert.deepEqual(macros.map((f) => f.location.toString()), ['/word/embeddings/one.docx|/word/vbaProject.bin|',
    '/word/embeddings/two.docx|/word/vbaProject.bin|']);
  assert.deepEqual(macros.map((f) => f.reveal.toString()), ['unextractable', 'unextractable']);
  assert.deepEqual(macros.map((f) => f.group(undefined, 'plain')), ['active', 'active']);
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
  assert.equal(main.isUnmarshalled, false);
  sameEntries(before, await pkg.save(), 'the package under the view');
});
