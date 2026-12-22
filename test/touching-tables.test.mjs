// CR-038 phase 1 and the editor's helpers: tables that touch, read and written as Word 365 reads and writes them (docx4j
// CR-098's rule R3). Held to four Word rounds through the portfolio's bridge, each job's own script run here through the
// Word shim on the job's own input, byte for byte what Word ran (each manifest records the input's and the script's SHA-1):
// - phase 0, core-ts-touching-tables (results/, 14 December 2026): body.tables on docx4j's 36 probes, Word's writers;
// - phase 0b, core-ts-touching-tables-0b (results-0b/, 21 December 2026): a joined table's formats (D7), insertTable (D2),
//   tables in controls (D6), the row split (D8), column writes (D9) and every write on a joined table;
// - the delete round, core-ts-touching-tables-delete (results-delete/, 22 December 2026): D15;
// - the split round, core-ts-table-split (results-split/, 22 December 2026): Word's Split Table, for D14.
// And R3 itself, mirroring docx4j's TouchingTablesTest decision cases (3d34a104c), and the helpers (joinTables,
// splitTableAt, deleteParagraphBetweenTables) held to Word's saves. What differs from Word is pinned, each with its reason.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import {
  OpcPackage, WordprocessingMLPackage, parseXml, serializeXml, contentOf, Table,
  apartBecause, tableRunsOf, keptTablePropertiesChange, layoutOf, defaultTableStyleIdOf,
  joinTables, splitTable, splitTableAt, deleteParagraphBetweenTables,
} from '../dist/index.mjs';
import { Word } from '../dist/office-js/index.mjs';
import * as phase0 from './touching-tables/build.mjs';
import * as phase0b from './touching-tables/build-0b.mjs';
import * as deletes from './touching-tables/build-delete.mjs';
import * as splits from './touching-tables/build-split.mjs';
import * as headerRows from './touching-tables/build-header-rows.mjs';

const dir = new URL('./touching-tables/', import.meta.url);
const read = (name) => new Uint8Array(readFileSync(new URL(name, dir)));
const json = (name) => JSON.parse(readFileSync(new URL(name, dir), 'utf8'));
const sha1 = (bytes) => createHash('sha1').update(bytes).digest('hex');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** The browser's two XML classes a script uses, over this package's own parser and serializer. */
class DOMParser { parseFromString(text) { return parseXml(text); } }
class XMLSerializer { serializeToString(node) { return serializeXml(node); } }

/** A check script run through the Word shim on a package, as the bridge runs it in Word: its report. */
async function runScript(script, pkg) {
  await pkg.getBody();
  let click;
  const out = { value: '' };
  const document = { getElementById: (id) => (id === 'out' ? out : { addEventListener: (_, f) => { click = f; } }) };
  const word = { run: (fn) => Word.run(pkg, fn), ChangeTrackingMode: Word.ChangeTrackingMode };
  new Function('document', 'Word', 'Office', 'DOMParser', 'XMLSerializer', script)(document, word, { context: { diagnostics: {} } }, DOMParser, XMLSerializer);
  click();
  for (let i = 0; i < 4000 && !out.value; i++) await new Promise((r) => setTimeout(r, 5));
  return JSON.parse(out.value);
}

// ------------------------------------------------------------------ the rounds' files

/** Each round: its results directory, its build module, and how a job's input is made. */
const ROUNDS = [
  { name: 'phase 0', results: 'results', build: phase0, inputOf: async (input) => (input === 'tt-template.docx' ? phase0.template() : read(`gold-w19/${input}`)) },
  { name: 'phase 0b', results: 'results-0b', build: phase0b, inputOf: (input) => phase0b.inputOf(input) },
  { name: 'the delete round', results: 'results-delete', build: deletes, inputOf: (input) => deletes.templateOf(input) },
  { name: 'the header rows round', results: 'results-header-rows', build: headerRows, inputOf: (input) => headerRows.inputOf(input) },
];

test('CR-038: the rounds\' files are the bridge\'s, and each job\'s input and script are what Word ran, byte for byte', async () => {
  for (const d of ['gold-w19', 'results', 'results-0b', 'results-delete', 'results-split', 'results-header-rows']) {
    const manifest = json(`${d}/manifest.json`);
    for (const { name, sha1: hash } of manifest.files) assert.equal(sha1(read(`${d}/${name}`)), hash, `${d}/${name}`);
  }
  for (const round of ROUNDS) {
    const manifest = json(`${round.results}/manifest.json`);
    assert.equal(manifest.jobs.length, round.build.JOBS.length, round.name);
    for (const job of round.build.JOBS) {
      const recorded = manifest.jobs.find((j) => j.job === job[0]);
      assert.equal(sha1(strToU8(round.build.scriptOf(job))), recorded.scriptSha1, `${job[0]}'s script`);
      assert.equal(sha1(await round.inputOf(job[2])), recorded.inputSha1, `${job[0]}'s input`);
      const result = json(`${round.results}/${job[0]}.result.json`);
      assert.equal(result.opened, 'silent', job[0]);
    }
  }
  const split = json('results-split/manifest.json');
  for (const { name, sha1: hash } of split.inputFiles) assert.equal(sha1(await splits.inputOf(name)), hash, name);
});

// ------------------------------------------------------------------ the reads, held to Office JS's

/** Word's report and the shim's, of one job. */
async function bothReports(round, job) {
  const word = json(`${round.results}/${job[0]}.check-result.json`);
  const pkg = await OpcPackage.load(await round.inputOf(job[2]));
  const ours = await runScript(round.build.scriptOf(job), pkg);
  return { word, ours, pkg };
}

/** A snapshot's tables, paragraphs, controls and tracked changes, the members compared. */
const listed = (snapshot) => snapshot && {
  tables: snapshot.tables, paragraphs: snapshot.paragraphs, controls: snapshot.controls, trackedChanges: snapshot.trackedChanges,
};

/**
 * Word's blocks as this package's `getOoxml` gives them: Office JS's `body.getOoxml()` writes an empty paragraph before the
 * `w:sectPr` that the body doesn't hold (every job, before any write), which this package's doesn't.
 */
const withoutGetOoxmlsParagraph = (blocks) => (blocks ?? []).filter((b, i, all) => !(b.p === '' && all[i + 1]?.other === 'sectPr'));

/** How many rows the blocks' w:tbl elements hold, in all. */
const tableRows = (blocks) => (blocks ?? []).flatMap((b) => (b.tbl !== undefined ? [b.tbl] : b.sdt ? [tableRows(b.sdt)] : [])).reduce((x, y) => x + y, 0);

// Phase 0: the shim lists Word's tables. Pinned: tt-r-tracked-deleted, whose B is deleted by tracked change: the bridge's
// Word shows all markup, so Office JS reads the deleted text there, where this package reads Word's default view (CR-012
// phase 4); the table count and rows agree. The writers phase 1 leaves out (section 7.7) are refused as unsupported.
const UNSUPPORTED = { 'tt-w03-a-after': 'Table.insertTable', 'tt-w04-b-before': 'Table.insertTable', 'tt-w05-b-after': 'Table.insertTable', 'tt-w07-insert-html': 'Body.insertHtml' };

for (const job of phase0.JOBS) {
  test(`CR-038 phase 0: ${job[0]}'s script through the shim lists the tables Office JS listed`, async () => {
    const round = ROUNDS[0];
    const { word, ours } = await bothReports(round, job);
    if (UNSUPPORTED[job[0]]) {
      assert.equal(ours.done, false);
      assert.match(ours.errors.op.message, new RegExp(`Word\\.${UNSUPPORTED[job[0]].replace('.', '\\.')} is not supported`));
      assert.deepEqual(listed(ours.before), listed(word.before));
      assert.equal(word.done, true);
      return;
    }
    assert.deepEqual(ours.errors, {});
    if (job[0] === 'tt-r-tracked-deleted') {
      assert.deepEqual(ours.before.tables.map((t) => [t.rowCount, t.nestingLevel]), word.before.tables.map((t) => [t.rowCount, t.nestingLevel]));
      assert.deepEqual(ours.before.tables[0].values.value.slice(0, 2), word.before.tables[0].values.value.slice(0, 2));
      assert.deepEqual(word.before.tables[0].values.value[2], ['B r1 c1', 'B r1 c2'], 'Word showing all markup reads the deleted text');
      assert.deepEqual(ours.before.tables[0].values.value[2], ['', ''], 'Word\'s default view, here');
      return;
    }
    assert.deepEqual(listed(ours.before), listed(word.before));
    assert.equal(ours.done, word.done);
    assert.deepEqual(listed(ours.after), listed(word.after));
    // D4 (a): the file keeps both w:tbl elements, where Word's getOoxml gives the one table it reads; the rows are the same
    for (const phase of ['before', 'after']) {
      if (!word[phase]) continue;
      assert.equal(tableRows(ours[phase].blocks), tableRows(word[phase].blocks), phase);
      const joins = word[phase].tables.length !== ours[phase].blocks.filter((b) => b.tbl !== undefined).length;
      if (!joins) assert.deepEqual(ours[phase].blocks, withoutGetOoxmlsParagraph(word[phase].blocks), phase);
    }
  });
}

/**
 * Phase 0b's reads, with what is still Word's alone set aside: a table in a content control ends each row `\t\t` in its
 * text, where this package ends it `\r\n`, as for a nested table (check 82). `style`, `headerRowCount`, `isHeader` and
 * `insertTable`'s are Word's since section 7.14.
 */
function asWordReads(snapshot, job) {
  if (!snapshot) return snapshot;
  const tables = snapshot.tables?.map((t) => {
    const out = { ...t };
    const rowEnds = (s) => (typeof s === 'string' ? s.replaceAll('\t\t', '\r\n') : s);
    if (/sdt/.test(job)) {
      if (out.rangeText?.value) out.rangeText = { value: rowEnds(out.rangeText.value) };
      if (out.values?.value) out.values = { value: out.values.value.map((row) => row.map(rowEnds)) };
    }
    return out;
  });
  return { ...listed(snapshot), tables };
}

for (const job of phase0b.JOBS) {
  test(`CR-038 phase 0b: ${job[0]}'s script through the shim reads and writes as Word did`, async () => {
    const round = ROUNDS[1];
    const { word, ours } = await bothReports(round, job);
    assert.equal(ours.done, word.done);
    assert.equal(ours.errors.op?.code, word.errors.op?.code);
    if (job[0] === 'tt-b11-split') {
      // D8: Word splits this table by its rows' tracked property changes (CR-098 §2.3); a Table spans whole w:tbl elements
      assert.deepEqual(word.before.tables.map((t) => t.rowCount.value), [1, 4]);
      assert.deepEqual(ours.before.tables.map((t) => t.rowCount.value), [5]);
      return;
    }
    assert.deepEqual(asWordReads(ours.before, job[0]), asWordReads(word.before, job[0]));
    assert.deepEqual(asWordReads(ours.after, job[0]), asWordReads(word.after, job[0]));
  });
}

/**
 * The table's XML as Word's `getOoxml()` writes it: Word writes a `w:tblLook` in both forms, `04A0` where the table
 * states none (th07 to th10), and names a custom default table style on a table naming none (th11); this package's
 * `getOoxml` writes the table as it stands. So the look is compared as the six flags it reads as, and th11's style aside.
 */
function asWordWrites(xml, job) {
  if (!xml) return xml;
  const flags = (look) => {
    const on = (v) => v === '1' || v === 'true' || v === 'on';
    const attrs = look && ['firstRow', 'lastRow', 'firstColumn', 'lastColumn', 'noHBand', 'noVBand'].some((k) => k in look);
    const bits = look?.val !== undefined && !attrs ? parseInt(look.val, 16) : look ? 0 : 0x4a0;
    return Object.fromEntries(['firstRow', 'lastRow', 'firstColumn', 'lastColumn', 'noHBand', 'noVBand'].map((k, i) =>
      [k, attrs ? on(look[k]) : Boolean(bits & (0x20 << i))]));
  };
  return { ...xml, tblStyle: job === 'th11-custom-default' ? null : xml.tblStyle, tblLook: flags(xml.tblLook) };
}

for (const job of headerRows.JOBS) {
  test(`CR-038 section 7.14: ${job[0]}'s script through the shim reads and writes headerRowCount as Word did`, async () => {
    const round = ROUNDS[3];
    const { word, ours } = await bothReports(round, job);
    assert.deepEqual(ours.errors, word.errors);
    assert.equal(ours.done, word.done);
    for (const phase of ['before', 'after']) {
      if (!word[phase]) { assert.equal(ours[phase], null, phase); continue; }
      assert.deepEqual(ours[phase].tables, word[phase].tables, phase);
      assert.deepEqual(asWordWrites(ours[phase].xml, job[0]), asWordWrites(word[phase].xml, job[0]), phase);
    }
    if (job[0] === 'th11-custom-default') {
      // Word writes the default style's name onto the table (getOoxml and its save); this package leaves it as it is
      assert.equal(word.before.xml.tblStyle, 'HrDefault');
      assert.equal(ours.before.xml.tblStyle, null);
    }
  });
}

for (const job of deletes.JOBS) {
  test(`CR-038 D15: ${job[0]}'s script through the shim deletes as Word did, the content API leaving the tables touching (D4)`, async () => {
    const round = ROUNDS[2];
    const { word, ours } = await bothReports(round, job);
    assert.deepEqual(ours.errors, {});
    assert.equal(ours.done, word.done);
    for (const phase of ['before', 'after']) {
      assert.deepEqual(ours[phase].tables, word[phase].tables, phase);
      assert.deepEqual(ours[phase].paragraphs, word[phase].paragraphs, phase);
      if (job[0] === 'td-07-changes') {
        // Word drops a lone w:tblPrChange on open (section 7.1); the tracked-change listing reads the file, as docx4j's
        assert.deepEqual(word[phase].trackedChanges, []);
        assert.deepEqual(ours[phase].trackedChanges.map(([type]) => type), ['Formatted', 'Formatted']);
      } else {
        assert.deepEqual(ours[phase].trackedChanges, word[phase].trackedChanges, phase);
      }
    }
  });
}

// ------------------------------------------------------------------ the saves of Word's writers

/** A body's blocks in a save: a table as its rows' first cells, a paragraph as its text. */
function blocksOf(docx) {
  const doc = parseXml(strFromU8(unzipSync(docx)['word/document.xml']));
  const body = doc.getElementsByTagNameNS(W, 'body')[0];
  const text = (e) => [...e.getElementsByTagNameNS(W, 't')].map((t) => t.textContent).join('');
  return [...body.childNodes].filter((n) => n.nodeType === 1 && n.localName !== 'sectPr')
    .map((n) => (n.localName === 'tbl' ? `T[${[...n.childNodes].filter((r) => r.localName === 'tr').map((r) => text(r)).join('|')}]` : `p:${text(n)}`));
}

test('CR-038 D2: insertTable\'s saves are Word\'s, block for block (tt-w01, tt-w02, tt-b05, tt-b06)', async () => {
  for (const [round, name] of [[ROUNDS[0], 'tt-w01-body-start'], [ROUNDS[0], 'tt-w02-body-end'], [ROUNDS[1], 'tt-b05-start-para'], [ROUNDS[1], 'tt-b06-end-text']]) {
    const job = round.build.JOBS.find((j) => j[0] === name);
    const pkg = await OpcPackage.load(await round.inputOf(job[2]));
    await runScript(round.build.scriptOf(job), pkg);
    assert.deepEqual(blocksOf(await pkg.save()), blocksOf(read(`${round.results}/${name}.${job[2].replace('.docx', '')}.word.docx`)), name);
  }
});

// ------------------------------------------------------------------ R3 (docx4j TouchingTablesTest's decision cases)

const BORDERS = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders>';
const LOOK = '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>';
const FLOAT = '<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="1"/>';
const CHANGE = (id) => `<w:tblPrChange w:id="${id}" w:author="Probe" w:date="2026-12-08T00:00:00Z"><w:tblPr><w:tblW w:w="0" w:type="auto"/>`
  + `<w:tblInd w:w="113" w:type="dxa"/>${BORDERS}<w:tblLayout w:type="fixed"/>${LOOK}</w:tblPr></w:tblPrChange>`;
const base = () => `<w:tblPr><w:tblW w:w="9026" w:type="dxa"/>${BORDERS}<w:tblLayout w:type="fixed"/>${LOOK}</w:tblPr>`;
const tbl = (name, tblPr, rows = 2, trPr = '') => `<w:tbl>${tblPr}<w:tblGrid><w:gridCol w:w="4513"/><w:gridCol w:w="4513"/></w:tblGrid>`
  + Array.from({ length: rows }, (_, r) => `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${[1, 2].map((c) => `<w:tc><w:tcPr><w:tcW w:w="4513" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${name} r${r + 1} c${c}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr>`).join('')
  + '</w:tbl>';
const a = () => tbl('A', base());
const b = (tblPr) => tbl('B', tblPr);
/** A table as a compare writes it: tracked changes of its grid and of each cell. */
const compared = (t) => t.replace('</w:tblGrid>', '<w:tblGridChange w:id="90"><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid></w:tblGridChange></w:tblGrid>')
  .replaceAll('w:type="dxa"/></w:tcPr>', 'w:type="dxa"/><w:tcPrChange w:id="91" w:author="Probe" w:date="2026-12-08T00:00:00Z"><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr></w:tcPrChange></w:tcPr>');
const TOUCH_GRID = `<w:style w:type="table" w:styleId="TouchGrid"><w:name w:val="Touch Grid"/><w:tblPr>${BORDERS}</w:tblPr></w:style>`;

let created;
/** createPackage()'s parts with these blocks between two empty paragraphs, and the TouchGrid style, as docx4j's test builds it. */
async function packageOf(blocks, extraStyles = '') {
  created ??= unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  const files = { ...created };
  files['word/document.xml'] = strToU8(`<w:document xmlns:w="${W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:p/>${blocks}<w:p/></w:body></w:document>`);
  files['word/styles.xml'] = strToU8(strFromU8(created['word/styles.xml']).replace('</w:styles>', `${TOUCH_GRID}${extraStyles}</w:styles>`));
  return OpcPackage.load(zipSync(files));
}

/** docx4j's `joined(blocks, n)`: the tables Word reads, here `Body.tables`. */
async function tablesOf(blocks) {
  return (await (await packageOf(blocks)).getBody()).tables;
}

test('R3: tables alike join, and a run of three (docx4j same, runOfThree, styleSame, floatSame)', async () => {
  const same = await tablesOf(a() + b(base()));
  assert.equal(same.length, 1);
  assert.equal(same[0].rowCount, 4);
  assert.equal(same[0].parts.length, 2);
  assert.equal((await tablesOf(a() + b(base()) + tbl('C', base()))).map((t) => t.rowCount).join(), '6');
  const styled = base().replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="TouchGrid"/>');
  assert.equal((await tablesOf(tbl('A', styled) + b(styled))).length, 1);
  const floating = base().replace('<w:tblPr>', `<w:tblPr>${FLOAT}`);
  assert.equal((await tablesOf(tbl('A', floating) + b(floating))).length, 1);
});

test('R3: widths, alignment, look, caption, shading and overlap never keep tables apart (docx4j exceptionsJoin)', async () => {
  for (const [from, to] of [
    ['<w:tblW w:w="9026" w:type="dxa"/>', '<w:tblW w:w="5000" w:type="pct"/>'],
    ['<w:tblW w:w="9026" w:type="dxa"/>', '<w:tblW w:w="9026" w:type="dxa"/><w:jc w:val="center"/>'],
    [LOOK, '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="0"/>'],
    [LOOK, `${LOOK}<w:tblCaption w:val="Table B"/>`],
    ['<w:tblLayout', '<w:shd w:val="clear" w:color="auto" w:fill="D9D9D9"/><w:tblLayout'],
    ['<w:tblPr>', '<w:tblPr><w:tblOverlap w:val="never"/>'],
  ]) {
    assert.equal((await tablesOf(a() + b(base().replace(from, to)))).length, 1, to);
  }
});

test('R3: a style, a layout, a direction or a float keeps tables apart, and says which (docx4j style, layout, bidi, floatOne)', async () => {
  for (const [tblPr, why] of [
    [base().replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="TouchGrid"/>'), 'tblStyle'],
    [base().replace('<w:tblLayout w:type="fixed"/>', ''), 'tblLayout'],
    [base().replace('<w:tblW', '<w:bidiVisual/><w:tblW'), 'bidiVisual'],
    [base().replace('<w:tblPr>', `<w:tblPr>${FLOAT}`), 'tblpPr'],
  ]) {
    const tables = await tablesOf(a() + b(tblPr));
    assert.equal(tables.length, 2, why);
    assert.equal(apartBecause(tables[0].tbl, tables[1].tbl, 'TableNormal'), why);
  }
  // two floats at different positions
  const other = FLOAT.replace('w:tblpY="1"', 'w:tblpY="2"');
  assert.equal((await tablesOf(tbl('A', base().replace('<w:tblPr>', `<w:tblPr>${FLOAT}`)) + b(base().replace('<w:tblPr>', `<w:tblPr>${other}`)))).length, 2);
});

test('R3: a bookmark between joins; a paragraph, a control around B or other markup between keeps apart (docx4j bookmarkBetween, paragraphBetween, sdtAroundB)', async () => {
  assert.equal((await tablesOf(`${a()}<w:bookmarkStart w:id="7" w:name="between"/><w:bookmarkEnd w:id="7"/>${b(base())}`)).length, 1);
  assert.equal((await tablesOf(`${a()}<w:p/>${b(base())}`)).length, 2);
  const inControl = await tablesOf(`${a()}<w:sdt><w:sdtPr><w:id w:val="98001"/></w:sdtPr><w:sdtContent>${b(base())}</w:sdtContent></w:sdt>`);
  assert.deepEqual(inControl.map((t) => t.rowCount), [2, 2], 'D6: the body lists the table in the control, apart');
  // any markup but bookmarks keeps them apart, as in docx4j (unmeasured)
  assert.equal((await tablesOf(`${a()}<w:commentRangeStart w:id="3"/>${b(base())}`)).length, 2);
});

test('R3: each decision is between neighbours: A, B in another style, C as A, three tables (docx4j runBrokenInTheMiddle)', async () => {
  const tables = await tablesOf(a() + b(base().replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="TouchGrid"/>')) + tbl('C', base()));
  assert.deepEqual(tables.map((t) => t.rowCount), [2, 2, 2]);
});

test('R3: tracked changes of the properties: one joins, both kept apart, both lone ones dropped and joined (docx4j trackedOld, bothChanged, loneChangesDroppedAndJoined)', async () => {
  const withChange = (tblPr, id) => tblPr.replace('</w:tblPr>', `${CHANGE(id)}</w:tblPr>`);
  assert.equal((await tablesOf(tbl('A', withChange(base(), 1)) + b(base()))).length, 1);
  const both = await tablesOf(compared(tbl('A', withChange(base(), 1))) + compared(b(withChange(base(), 2))));
  assert.equal(both.length, 2);
  assert.equal(apartBecause(both[0].tbl, both[1].tbl, 'TableNormal'), 'tblPrChange');
  // td-07's shape: each change alone, its old properties stating no layout; Word drops both on open (3d34a104c)
  const lone = (id) => `<w:tblPrChange w:id="${id}" w:author="Probe" w:date="2026-12-22T00:00:00Z"><w:tblPr><w:tblW w:w="9000" w:type="dxa"/>${BORDERS}${LOOK}</w:tblPr></w:tblPrChange>`;
  const dropped = await tablesOf(tbl('A', base().replace('</w:tblPr>', `${lone(1)}</w:tblPr>`)) + b(base().replace('</w:tblPr>', `${lone(2)}</w:tblPr>`)));
  assert.equal(dropped.length, 1);
  assert.equal(dropped[0].rowCount, 4);
  assert.equal(keptTablePropertiesChange(dropped[0].tbl), undefined, 'read as dropped');
  assert.ok(dropped[0].tbl.tblPr.tblPrChange, 'and the file keeps it');
});

test('R3: a layout from the old properties of a change Word keeps; a lone change\'s old layout is not read (docx4j layoutFromOld)', async () => {
  const aPr = base().replace('<w:tblLayout w:type="fixed"/>', '').replace('</w:tblPr>', `${CHANGE(1)}</w:tblPr>`);
  const bPr = base().replace('<w:tblW w:w="9026" w:type="dxa"/>', '<w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="113" w:type="dxa"/>');
  const tables = await tablesOf(compared(tbl('A', aPr)) + tbl('B', bPr, 2, '<w:del w:id="9" w:author="Probe" w:date="2026-12-08T00:00:00Z"/>'));
  assert.equal(tables.length, 1, 'A reads fixed from its kept change, as B');
  assert.equal(layoutOf(tables[0].tbl), 'fixed');
  const [alone] = await contentOf(tbl('A', aPr));
  assert.equal(layoutOf(alone.value), 'autofit', 'its change alone is dropped, so its old layout isn\'t read');
});

test('R3 at the default table style: a table naming it reads as one naming none, in every load state (td-03)', async () => {
  const pair = `${tbl('A', base().replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="TableNormal"/>'))}${b(base())}`;
  // a body read before any resolver: the main part noted the styles part's default table style when it was unmarshalled
  const loaded = await packageOf(pair);
  await loaded.getMainDocumentPart().getContents();
  assert.equal(loaded.propertyResolverOrUndefined, undefined);
  assert.equal(defaultTableStyleIdOf(loaded), 'TableNormal');
  assert.equal(loaded.body.tables.length, 1);
  // the styles part unmarshalled, and the resolver built
  const unmarshalled = await packageOf(pair);
  await unmarshalled.unmarshalAll();
  assert.equal(unmarshalled.body.tables.length, 1);
  assert.equal((await (await packageOf(pair)).getBody()).tables.length, 1);
  // a body with no package compares the names as written
  const created = await WordprocessingMLPackage.createPackage();
  assert.equal(defaultTableStyleIdOf(created), 'TableNormal');
});

test('R3 across a kept mc:AlternateContent: a table in the selected branch joins the one beside it, by both load routes', async () => {
  const blocks = `${a()}<mc:AlternateContent><mc:Choice Requires="w14">${b(base())}</mc:Choice><mc:Fallback>${b(base())}</mc:Fallback></mc:AlternateContent>${tbl('C', base())}`;
  for (const mcePreprocess of [false, true]) {
    const pkg = await packageOf(blocks);
    const loaded = mcePreprocess ? await OpcPackage.load(await pkg.save(), { mcePreprocess }) : pkg;
    const tables = (await loaded.getBody()).tables;
    assert.deepEqual(tables.map((t) => t.rowCount), [6], `mcePreprocess ${mcePreprocess}`);
    assert.equal(tables[0].inBranch, !mcePreprocess);
    if (!mcePreprocess) assert.throws(() => tables[0].addRows('End', 1), /read-only/, 'a part in a branch makes the table read-only (CR-013 D4)');
  }
  // tableRunsOf reads the list as a reader sees it
  const pkg = await packageOf(blocks);
  const runs = tableRunsOf((await pkg.getBody()).content, 'TableNormal');
  assert.deepEqual(runs.map((run) => run.length), [3]);
});

// ------------------------------------------------------------------ a Table over several w:tbl (section 7.2)

/** touching-tables-same: two alike tables of 2 rows, joined. */
async function joinedSame() {
  const pkg = await OpcPackage.load(read('gold-w19/touching-tables-same.docx'));
  const body = await pkg.getBody();
  return { pkg, body, table: body.tables[0] };
}

test('section 7.2: a joined table\'s reads count across its parts; its element is its first part\'s; addresses name each w:tbl', async () => {
  const { body, table } = await joinedSame();
  const [first, second] = table.parts;
  assert.equal(table.element, first.element);
  assert.equal(table.tbl, first.element.value);
  // made from B's w:tbl, the same table
  const fromB = new Table(second.element, second.container, body);
  assert.equal(fromB.element, first.element);
  assert.equal(fromB.rowCount, 4);
  assert.deepEqual(table.rows.map((r) => r.rowIndex), [0, 1, 2, 3]);
  const cell = table.getCell(2, 1);
  assert.equal(cell.text, 'B r1 c2');
  assert.equal(cell.rowIndex, 2);
  assert.equal(cell.parentTable.element, first.element, 'a cell in B is in the joined table');
  assert.equal(body.addressOf(cell), `body/${second.container.indexOf(second.element)}/0/1`, 'B\'s cell keeps its own w:tbl\'s address');
  assert.equal(cell.paragraphs[0].parentTableCell.parentTable.rowCount, 4);
  assert.equal(table.nestingLevel, 1);
  assert.equal(table.getParagraphAfter().text, 'P01 after');
  assert.equal(table.getParagraphBefore().text, 'touching-tables-same');
  assert.match(table.getRange().text, /^A r1 c1\tA r1 c2\r\nA r2 c1\tA r2 c2\r\nB r1 c1\tB r1 c2\r\nB r2 c1\tB r2 c2\r\n$/);
  // Body.select maps either part's w:tbl to the one table
  const selected = await body.select('//w:tbl');
  assert.deepEqual(selected.map((s) => s instanceof Table && s.rowCount), [4, 4]);
});

test('section 7.2: a joined table\'s writes keep it joined, untracked and tracked; no part is left empty', async () => {
  let { body, table } = await joinedSame();
  table.styleBuiltIn = 'TableGrid';
  assert.deepEqual(table.parts.map((p) => p.element.value.tblPr.tblStyle.val), ['TableGrid', 'TableGrid']);
  assert.equal(body.tables.length, 1);
  table.shadingColor = '#FFFF00';
  assert.deepEqual(table.parts.map((p) => p.element.value.tblPr.shd.fill), ['FFFF00', 'FFFF00']);
  table.addRows('End', 1, [['E1', 'E2']]);
  assert.deepEqual(table.parts.map((p) => p.element.value.content.length), [2, 3], 'into the last part');
  table.addRows('Start', 1, [['S1', 'S2']]);
  assert.deepEqual(table.parts.map((p) => p.element.value.content.length), [3, 3], 'into the first part');
  table.rows[3].insertRows('Before', 1, [['R1', 'R2']]);
  assert.deepEqual(table.parts.map((p) => p.element.value.content.length), [3, 4], 'in the row\'s own part');
  table.deleteRows(3, 4);
  assert.equal(table.parts.length, 1, 'B\'s w:tbl went with its last row');
  assert.deepEqual(table.values.map((r) => r[0]), ['S1', 'A r1 c1', 'A r2 c1']);
  // tracked: the rows stay, marked, and both parts too
  ({ body, table } = await joinedSame());
  body.package_.changeTrackingMode = 'TrackAll';
  table.deleteRows(1, 2);
  assert.equal(table.parts.length, 2);
  assert.deepEqual(table.rows.map((r) => r.tr.trPr?.del !== undefined), [false, true, true, false]);
  ({ body, table } = await joinedSame());
  body.package_.changeTrackingMode = 'TrackAll';
  table.delete();
  assert.equal(table.parts.length, 2);
  assert.ok(table.rows.every((r) => r.tr.trPr?.del !== undefined));
  // untracked, every part goes
  ({ body, table } = await joinedSame());
  const blocks = body.content.length;
  table.delete();
  assert.equal(body.content.length, blocks - 2);
  assert.equal(body.tables.length, 0);
});

/** Every table a body holds, as `Table`s: its own, then each cell's, depth first. */
function allTables(tables) {
  return tables.flatMap((t) => [t, ...allTables(t.rows.flatMap((r) => r.cells.flatMap((c) => c.tables)))]);
}

test('D16: outline() keeps an entry per w:tbl, each part of a joined table naming the table it is read as', async () => {
  const { body } = await joinedSame();
  assert.deepEqual((await body.outline()).tables, [
    { address: 'body/1', rows: 2, cols: 2, joinedTable: 'body/1' },
    { address: 'body/2', rows: 2, cols: 2, joinedTable: 'body/1' },
  ]);
  // only some blocks: B's entry still names the table from A's address
  assert.deepEqual((await body.outline(undefined, undefined, { blocks: [2] })).tables,
    [{ address: 'body/2', rows: 2, cols: 2, joinedTable: 'body/1' }]);
  // a table on its own names none
  const apart = await (await OpcPackage.load(read('gold-w19/touching-tables-style.docx'))).getBody();
  assert.ok((await apart.outline()).tables.every((t) => !('joinedTable' in t)));
  // a view that leaves a part out (B's rows all deleted, the accepted view): the part left names the table still,
  // as Body.tables reads it
  const deleted = await (await OpcPackage.load(read('gold-w19/touching-tables-tracked-deleted.docx'))).getBody();
  assert.deepEqual((await deleted.outline()).tables, [{ address: 'body/1', rows: 2, cols: 2, joinedTable: 'body/1' }]);
  assert.deepEqual(deleted.tables.map((t) => t.rowCount), [4]);
  // on every phase 0 input, the entries name the tables Body.tables reads, in cells and controls too (the markup
  // view, which leaves no table out)
  for (const input of readdirSync(new URL('gold-w19/', dir)).filter((n) => n.endsWith('.docx'))) {
    const b = await (await OpcPackage.load(read(`gold-w19/${input}`))).getBody();
    const entries = new Map((await b.outline({ view: 'markup' })).tables.map((t) => [t.address, t]));
    let joined = 0;
    for (const table of allTables(b.tables)) {
      const addresses = table.parts.map((part) => b.addressOf(part));
      if (addresses.length < 2) { assert.equal(entries.get(addresses[0])?.joinedTable, undefined, `${input}: ${addresses[0]}`); continue; }
      joined += addresses.length;
      for (const address of addresses) assert.equal(entries.get(address)?.joinedTable, addresses[0], `${input}: ${address}`);
      assert.equal(addresses.reduce((n, a) => n + entries.get(a).rows, 0), table.rowCount, `${input}: rows`);
    }
    assert.equal([...entries.values()].filter((t) => t.joinedTable).length, joined, `${input}: no other entry names one`);
  }
});

test('D16: outline() names a joined table across a kept mc:AlternateContent, by both load routes', async () => {
  const blocks = `${a()}<mc:AlternateContent><mc:Choice Requires="w14">${b(base())}</mc:Choice><mc:Fallback>${b(base())}</mc:Fallback></mc:AlternateContent>${tbl('C', base())}`;
  for (const mcePreprocess of [false, true]) {
    const pkg = await packageOf(blocks);
    const body = await (mcePreprocess ? await OpcPackage.load(await pkg.save(), { mcePreprocess }) : pkg).getBody();
    const tables = (await body.outline()).tables;
    const first = body.addressOf(body.tables[0].parts[0]);
    assert.equal(tables.length, 3, `mcePreprocess ${mcePreprocess}`);
    assert.ok(tables.every((t) => t.joinedTable === first), `mcePreprocess ${mcePreprocess}: ${JSON.stringify(tables)}`);
  }
});

test('section 7.2: one part deleted by its rows, the editor companion\'s route (D16): partTbl names each row\'s w:tbl', async () => {
  let { body, table } = await joinedSame();
  const [first, second] = table.parts;
  assert.deepEqual(table.rows.map((r) => r.partTbl), [first, first, second, second].map((p) => p.element.value));
  const partRows = (t) => t.rows.filter((r) => r.partTbl === t.parts[1].element.value);
  body.package_.changeTrackingMode = 'TrackAll';
  for (const row of partRows(table)) row.delete();
  assert.deepEqual(table.rows.map((r) => r.tr.trPr?.del !== undefined), [false, false, true, true], 'only B\'s rows marked');
  assert.equal(table.parts.length, 2);
  // untracked, the part goes with its last row
  ({ body, table } = await joinedSame());
  for (const row of partRows(table)) row.delete();
  assert.equal(table.parts.length, 1);
  assert.deepEqual(table.values.map((r) => r[0]), ['A r1 c1', 'A r2 c1']);
});

test('D9: columns are written to every part on one grid, and refused on two with nothing changed', async () => {
  const { table } = await joinedSame();
  table.addColumns('End', 1, [['C1'], ['C2'], ['C3'], ['C4']]);
  assert.deepEqual(table.values.map((r) => r[2]), ['C1', 'C2', 'C3', 'C4']);
  table.getCell(0, 0).deleteColumn();
  assert.deepEqual(table.values[3], ['B r2 c2', 'C4']);
  const pkg = await OpcPackage.load(read('gold-w19/touching-tables-grid-shift.docx'));
  const shifted = (await pkg.getBody()).tables[0];
  const before = JSON.stringify(shifted.values);
  const general = (e) => e.code === 'GeneralException' && e.name === 'GeneralException';
  assert.throws(() => shifted.addColumns('End', 1), general);
  assert.throws(() => shifted.deleteColumns(0, 1), general);
  assert.throws(() => shifted.getCell(0, 0).insertColumns('After', 1), general);
  assert.equal(JSON.stringify(shifted.values), before);
});

test('D7: a joined table is formatted as one, each row under its own part\'s look, in Paragraph.text\'s hidden runs too', async () => {
  // a style hiding its last row's text: A's last row is no last row in the joined table, B's is
  const hide = '<w:style w:type="table" w:styleId="TouchHide"><w:name w:val="Touch Hide"/><w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>'
    + '<w:tblStylePr w:type="lastRow"><w:rPr><w:vanish/></w:rPr></w:tblStylePr></w:style>';
  const look = '<w:tblLook w:val="0020" w:firstRow="0" w:lastRow="1" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>';
  const styled = base().replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="TouchHide"/>').replace(LOOK, look);
  const pkg = await packageOf(tbl('A', styled) + tbl('B', styled), hide);
  const [table] = (await pkg.getBody()).tables;
  assert.deepEqual(table.rows.map((r) => r.cells[0].paragraphs[0].text), ['A r1 c1', 'A r2 c1', 'B r1 c1', '']);
  // B's look off: B's last row isn't formatted at all (tt-b02)
  const off = await packageOf(tbl('A', styled) + tbl('B', styled.replace(look, LOOK)), hide);
  assert.deepEqual((await off.getBody()).tables[0].rows.map((r) => r.cells[0].paragraphs[0].text), ['A r1 c1', 'A r2 c1', 'B r1 c1', 'B r2 c1']);
});

test('D6: a table in a block control or custom XML is the body\'s, and a cell\'s, at any depth; a control\'s tables its own', async () => {
  const pkg = await packageOf(`<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent><w:sdt><w:sdtPr><w:id w:val="2"/></w:sdtPr><w:sdtContent>${a()}${b(base())}</w:sdtContent></w:sdt></w:sdtContent></w:sdt>`
    + `<w:customXml w:element="x">${tbl('C', base())}</w:customXml>`);
  const body = await pkg.getBody();
  assert.deepEqual(body.tables.map((t) => t.rowCount), [4, 2]);
  assert.deepEqual(body.contentControls.map((c) => c.tables.map((t) => t.rowCount)), [[4], [4]]);
  // R3 never joins across a control's edge, nor across custom XML's
  assert.equal(body.tables[0].getParagraphAfter().text, 'C r1 c1');
});

test('D2: insertTable writes no table against a table, in any body; tracked, the split mark is an insertion', async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  const body = pkg.body;
  body.insertTable(1, 1, 'End', [['N']]);
  const shape = () => body.content.map((e) => (e.value.TYPE_NAME === 'org_docx4j_wml.Tbl' ? 'T' : 'p'));
  assert.deepEqual(shape(), ['T', 'p'], 'a body holding nothing: the table, then a paragraph');
  body.insertTable(1, 1, 'Start', [['S']]);
  assert.deepEqual(shape(), ['T', 'p', 'T', 'p'], 'before a table: a paragraph after the new one');
  body.insertTable(1, 1, 'End', [['E']]);
  assert.deepEqual(shape(), ['T', 'p', 'T', 'p', 'T', 'p'], 'after an empty last paragraph: split around the new table');
  assert.equal(body.tables.length, 3);
  // in a cell, as before (CR-002 section 55.6)
  const cell = body.tables[0].getCell(0, 0);
  cell.body.insertTable(1, 1, 'End', [['X']]);
  assert.deepEqual(cell.body.content.map((e) => (e.value.TYPE_NAME === 'org_docx4j_wml.Tbl' ? 'T' : 'p')), ['p', 'T', 'p']);
  // tracked: the paragraph's text stays before the table, its new mark inserted; its own mark after it
  pkg.changeTrackingMode = 'TrackAll';
  body.insertParagraph('LAST', 'End');
  body.insertTable(1, 1, 'End', [['Z']]);
  const content = body.content;
  const last = content[content.length - 1].value;
  const split = content[content.length - 3].value;
  assert.equal(content[content.length - 2].value.TYPE_NAME, 'org_docx4j_wml.Tbl');
  assert.ok(split.pPr.rPr.ins, 'the first half\'s mark is inserted');
  assert.equal(last.content?.length ?? 0, 0, 'the paragraph\'s own mark comes after the table');
});

test('section 7.14, side finding 1: a table naming no style reads the default table style\'s name, as Office JS', async () => {
  // gold-w19's tables name none, td-03's names TableNormal: Office JS reads 'Table Normal' for both
  const none = await (await OpcPackage.load(read('gold-w19/touching-tables-style-same.docx'))).getBody();
  assert.ok(none.tables.every((t) => t.styleId === '' || t.style !== ''));
  const plain = await (await OpcPackage.load(await headerRows.inputOf('th-on.docx'))).getBody();
  const [table] = plain.tables;
  assert.equal(table.styleId, '');
  assert.equal(table.style, 'Table Normal');
  assert.equal(table.styleBuiltIn, 'Other');
  table.styleId = 'TableNormal';
  assert.equal(table.style, 'Table Normal', 'naming the default reads the same');
  // the display name and Word's stored one both set it, with the styles part read or not
  for (const name of ['Table Normal', 'Normal Table']) {
    table.style = '';
    table.style = name;
    assert.equal(table.styleId, 'TableNormal', name);
  }
  const unread = await (await OpcPackage.load(await headerRows.inputOf('th-on.docx'))).getBody();
  unread.tables[0].style = 'Normal Table';
  assert.equal(unread.tables[0].styleId, 'TableNormal');
  // a package whose default table style is its own: that style's name, as Word reads it (the round's th11)
  const custom = await OpcPackage.load(await headerRows.inputOf('th-on-custom-default.docx'));
  assert.equal((await custom.getBody()).tables[0].style, 'Hr Default');
  await custom.unmarshalAll();
  assert.equal(custom.body.tables[0].style, 'Hr Default');
});

test('section 7.14, side finding 3: insertTable writes Office JS\'s Table Grid and tblLook, and the style is defined on save', async () => {
  const pkg = await OpcPackage.load(await phase0b.inputOf('tt-0b-paras.docx'));
  const body = await pkg.getBody();
  const table = body.insertTable(2, 2, 'End', [['N1', 'N2'], ['N3', 'N4']]);
  assert.equal(table.style, 'Table Grid');
  assert.equal(table.styleBuiltIn, 'TableGrid');
  const word = unzipSync(read('results-0b/tt-b06-end-text.tt-0b-paras.word.docx'));
  const tblPrOf = (xml) => xml.match(/<w:tbl>(?:(?!<\/w:tbl>)[\s\S])*?N1/)[0].match(/<w:tblPr>[\s\S]*?<\/w:tblPr>/)[0]
    .replace(/<w:tblW [^>]*\/>/, (w) => (/w:w="0"/.test(w) && /w:type="auto"/.test(w) ? '<w:tblW auto/>' : w))
    .replace(/<w:tblLook ([^>]*)\/>/, (_, attrs) => `<w:tblLook ${attrs.split(' ').sort().join(' ')}/>`);
  const ours = unzipSync(await pkg.save());
  assert.equal(tblPrOf(strFromU8(ours['word/document.xml'])), tblPrOf(strFromU8(word['word/document.xml'])));
  // a package whose styles part lacks Table Grid gets Word's on save, as Word's own insertTable adds it
  const bare = await WordprocessingMLPackage.createPackage();
  const styles = (await bare.getMainDocumentPart().styleDefinitionsPart.getContents()).style;
  styles.splice(styles.findIndex((st) => st.styleId === 'TableGrid'), 1);
  (await bare.getBody()).insertTable(1, 1, 'End');
  const saved = strFromU8(unzipSync(await bare.save())['word/styles.xml']);
  assert.match(saved, /w:styleId="TableGrid"/);
});

test('D10: nestingLevel and the paragraphs either side, ItemNotFound at a story\'s edge', async () => {
  const pkg = await OpcPackage.load(read('gold-w19/touching-tables-cell.docx'));
  const body = await pkg.getBody();
  const [outer] = body.tables;
  const inner = outer.getCell(0, 0).tables[0];
  assert.equal(outer.nestingLevel, 1);
  assert.equal(inner.nestingLevel, 2);
  assert.equal(inner.rowCount, 4, 'the touching pair in a cell, joined');
  const created = await WordprocessingMLPackage.createPackage();
  created.body.content.push(...(await contentOf(a())));
  const only = created.body.tables[0];
  const notFound = (e) => e.code === 'ItemNotFound';
  assert.throws(() => only.getParagraphAfter(), notFound);
  assert.throws(() => only.getParagraphBefore(), notFound);
});

// ------------------------------------------------------------------ the editor's helpers, held to Word's saves

/** Each table in a save, in document order, nested ones after their table: what a join or split writes. */
function tablesIn(docx) {
  const doc = parseXml(strFromU8(unzipSync(docx)['word/document.xml']));
  const kids = (e) => (e ? [...e.childNodes].filter((n) => n.nodeType === 1) : []);
  const child = (e, n) => kids(e).find((c) => c.localName === n);
  const attrs = (e) => [...e.attributes].filter((x) => !/^(rsid|paraId|textId)/.test(x.localName) && x.prefix !== 'xmlns' && x.name !== 'xmlns')
    .map((x) => `${x.localName}=${x.value}`).sort().join(',');
  const canon = (e) => `${e.localName}(${attrs(e)})${kids(e).length ? `{${kids(e).map(canon).join(' ')}}` : ''}`;
  const text = (e) => [...e.getElementsByTagNameNS(W, 't')].map((t) => t.textContent).join('');
  return [...doc.getElementsByTagNameNS(W, 'tbl')].map((t) => ({
    tblPr: kids(child(t, 'tblPr')).filter((c) => c.localName !== 'tblPrChange').map(canon),
    grid: kids(child(t, 'tblGrid')).filter((c) => c.localName === 'gridCol').map((c) => c.getAttributeNS(W, 'w')),
    rows: kids(t).filter((c) => c.localName === 'tr').map((tr) => ({
      trPr: kids(child(tr, 'trPr')).filter((c) => c.localName !== 'cnfStyle').map(canon).join(' '),
      ex: kids(child(tr, 'tblPrEx')).map(canon).join(' '),
      cells: kids(tr).filter((c) => c.localName === 'tc').map((tc) => `${kids(child(tc, 'tcPr')).filter((c) => c.localName !== 'cnfStyle').map(canon).join(' ')}|${text(tc)}`),
    })),
  }));
}

/** The touching pair of `w:tbl` elements in a body or a cell's list, with the bookmarks between. */
function touchingPair(body) {
  const lists = [body.content];
  for (const t of body.tables) for (const row of t.rows) for (const cell of row.cells) lists.push(cell.body.content);
  for (const list of lists) {
    for (let i = 0; i < list.length; i++) {
      if (list[i].value?.TYPE_NAME !== 'org_docx4j_wml.Tbl') continue;
      let j = i + 1;
      while (j < list.length && /^bookmark/.test(list[j].name?.localPart ?? '')) j++;
      if (list[j]?.value?.TYPE_NAME === 'org_docx4j_wml.Tbl') return { list, i, j };
    }
  }
  return undefined;
}

// Word's own save normalises beyond the join, and these are pinned: a direct w:tblBorders its table style states alike is
// dropped on any save (tt-r-style's B too, unjoined); an indented second table's grid is laid out by Word itself (docx4j's
// FixedTableGrids approximates it): the rows' w:gridAfter and w:wAfter on A agree, the columns don't.
const STYLE_BORDERS = new Set(['tt-r-bandsize', 'tt-r-look-styled', 'tt-r-style-same']);
const WORD_GRID = new Set(['tt-r-ind', 'tt-r-ind-autofit', 'tt-r-tracked-deleted']);

test('D13: joinTables writes each of phase 0\'s joined pairs as Word\'s save writes it', async () => {
  let exact = 0;
  for (const job of phase0.JOBS.filter(([name]) => name.startsWith('tt-r-'))) {
    const [name, , input] = job;
    const word = tablesIn(read(`results/${name}.${input.replace('.docx', '')}.word.docx`));
    const pkg = await OpcPackage.load(read(`gold-w19/${input}`));
    const body = await pkg.getBody();
    const pair = touchingPair(body);
    if (!pair) continue;
    const { list, i, j } = pair;
    const apart = apartBecause(list[i].value, list[j].value, defaultTableStyleIdOf(pkg));
    if (apart !== undefined) { assert.equal(word.length, tablesIn(read(`gold-w19/${input}`)).length, `${name}: Word kept them apart too`); continue; }
    const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.readContents();
    const joined = joinTables(list[i].value, list[j].value, { styles, between: list.slice(i + 1, j) });
    list.splice(i, j - i + 1, joined);
    pkg.checkLossOnSave = false;
    const ours = tablesIn(await pkg.save());
    assert.equal(ours.length, word.length, name);
    if (STYLE_BORDERS.has(name)) {
      assert.deepEqual(ours.map((t) => ({ ...t, tblPr: t.tblPr.filter((x) => !x.startsWith('tblBorders')) })), word, name);
    } else if (WORD_GRID.has(name)) {
      assert.deepEqual(ours.map((t) => t.rows.map((r) => r.cells.map((c) => c.split('|')[1]))), word.map((t) => t.rows.map((r) => r.cells.map((c) => c.split('|')[1]))), name);
      // where both are fixed, B is put at its indentation, as docx4j's join puts it: A's rows end sooner by it, as Word's
      // save has them; an autofit pair is put at A's left edge, where Word's save widens B by the indentation
      if (name !== 'tt-r-ind-autofit') assert.deepEqual(ours[0].rows.slice(0, 2).map((r) => r.trPr), word[0].rows.slice(0, 2).map((r) => r.trPr), `${name}: A's rows end sooner, by B's indentation`);
      assert.notDeepEqual(ours[0].grid, word[0].grid);
    } else {
      assert.deepEqual(ours, word, name);
      exact++;
    }
  }
  assert.equal(exact, 21, 'every joined pair but the six pinned, the pair in a cell among them');
});

test('D13: joinTables leaves its tables untouched, puts the bookmarks between in B\'s first paragraph, and takes B\'s caption (docx4j bookmarkBetween, captionFromB)', async () => {
  const [ta, bookmarkStart, bookmarkEnd, tb] = await contentOf(`${a()}<w:bookmarkStart w:id="7" w:name="between"/><w:bookmarkEnd w:id="7"/>${b(base().replace(LOOK, `${LOOK}<w:tblCaption w:val="Table B"/>`))}`);
  const before = JSON.stringify([ta.value.tblGrid, tb.value.content.length]);
  const joined = joinTables(ta.value, tb.value, { between: [bookmarkStart, bookmarkEnd] });
  assert.equal(JSON.stringify([ta.value.tblGrid, tb.value.content.length]), before);
  const rows = joined.value.content;
  assert.equal(rows.length, 4);
  const firstOfB = rows[2].value.content[0].value.content[0].value;
  assert.deepEqual(firstOfB.content.slice(0, 2).map((e) => e.name.localPart), ['bookmarkStart', 'bookmarkEnd']);
  assert.equal(joined.value.tblPr.tblCaption.val, 'Table B');
  assert.equal(joinTables(ta.value, { ...tb.value, tblGrid: undefined }), undefined, 'no grid: not joined');
});

/** Each split case: which table and above which row (cases.tsv; split/README.md). */
const SPLITS = { s01: ['T', 2], s02: ['T', 2], s03: ['T', 0], s04: ['T', 3], s05: ['T', 2], s06: ['T', 2], s07: ['T', 2], s08: ['T', 2], s09: ['N', 2], s10: ['C', 2], s11: ['T', 2], s12: ['T', 2], s13: ['T', 2], s14: ['T2', 0], s15: ['T', 1] };
const splitCases = () => readFileSync(new URL('results-split/cases.tsv', dir), 'utf8').split('\n').filter((l) => /^s\d/.test(l)).map((l) => l.split('\t'));

/** The split's input, and the table and list `SPLITS` names. */
async function splitTarget(c, input) {
  const pkg = await OpcPackage.load(await splits.inputOf(input));
  const body = await pkg.getBody();
  const [which, row] = SPLITS[c];
  let list = body.content;
  const tables = () => list.filter((e) => e.value?.TYPE_NAME === 'org_docx4j_wml.Tbl');
  if (which === 'N') list = body.tables[0].getCell(0, 0).body.content;
  if (which === 'C') list = body.contentControls[0].element.value.sdtContent.content;
  return { pkg, body, list, element: which === 'T2' ? tables()[1] : tables()[0], row };
}

/** The blocks of a save: each paragraph's text and mark revision, each table. */
function splitShape(docx) {
  const doc = parseXml(strFromU8(unzipSync(docx)['word/document.xml']));
  const revision = (p) => [...p.getElementsByTagNameNS(W, 'rPr')].flatMap((r) => [...r.childNodes].filter((n) => n.localName === 'ins' || n.localName === 'del').map((n) => n.localName)).join();
  const text = (e) => [...e.getElementsByTagNameNS(W, 't')].map((t) => t.textContent).join('');
  const blocks = [];
  const visit = (list) => {
    for (const n of list) {
      if (n.nodeType !== 1) continue;
      if (n.localName === 'p') blocks.push(`p:${text(n)}${revision(n) ? `[${revision(n)}]` : ''}`);
      else if (n.localName === 'tbl') blocks.push('T');
      else if (n.localName === 'sdt') visit([...n.getElementsByTagNameNS(W, 'sdtContent')[0].childNodes]);
    }
  };
  visit([...doc.getElementsByTagNameNS(W, 'body')[0].childNodes]);
  return blocks;
}

test('D14: splitTableAt writes each of Word\'s 17 splits as Word\'s save writes them', async () => {
  let exact = 0;
  for (const [c, file, input, call] of splitCases()) {
    if (call === 'AcceptAll' || call === 'RejectAll') continue;
    const { pkg, body, list, element, row } = await splitTarget(c, input);
    if (file.includes('-on')) pkg.changeTrackingMode = 'TrackAll';
    const split = splitTableAt(element, list, row, { tracker: body.changeTracker });
    assert.equal(split.first === undefined, row === 0, file);
    if (c === 's15') {
      // the second half touches the second w:tbl, and Word's save writes them as one (D4 (a) here; the editor joins them)
      assert.equal(body.tables.length, 2, 'read as Word reads them: two tables');
      const pair = touchingPair(body);
      pair.list.splice(pair.i, 2, joinTables(pair.list[pair.i].value, pair.list[pair.j].value));
    }
    pkg.checkLossOnSave = false;
    const saved = await pkg.save();
    const word = read(`results-split/${file}`);
    assert.deepEqual(splitShape(saved), splitShape(word), `${file}: the blocks`);
    let ours = tablesIn(saved);
    const theirs = tablesIn(word);
    if (c === 's11') {
      // B's borders, every side none, merged into the second table's w:tblPr: Word's save drops them, which reads the same
      // in a table with no style; written here as merged
      assert.ok(ours[1].tblPr.some((x) => x.startsWith('tblBorders') && !x.includes('single')));
      ours = ours.map((t, i) => (i === 1 ? { ...t, tblPr: t.tblPr.filter((x) => !x.startsWith('tblBorders')) } : t));
    } else {
      exact++;
    }
    assert.deepEqual(ours, theirs, file);
  }
  assert.equal(exact, 15);
});

test('D14: a tracked split\'s mark is its one revision; Accept All keeps the split, Reject All joins the tables again (s01)', async () => {
  for (const [resolve, file] of [['acceptAllRevisions', 's01-on-accepted.docx'], ['rejectAllRevisions', 's01-on-rejected.docx']]) {
    const { pkg, body, list, element, row } = await splitTarget('s01', 'split-plain.docx');
    pkg.changeTrackingMode = 'TrackAll';
    splitTableAt(element, list, row, { tracker: body.changeTracker });
    assert.equal(body.getTrackedChanges().length, 1);
    await pkg[resolve]();
    const word = read(`results-split/${file}`);
    assert.deepEqual(body.tables.map((t) => t.rowCount), resolve === 'acceptAllRevisions' ? [2, 2] : [4]);
    assert.equal(tablesIn(word).length, body.tables.length);
    if (resolve === 'rejectAllRevisions') {
      // D4 (a): the two w:tbl elements stay, read as one; joined, they are Word's save
      const pair = touchingPair(body);
      pair.list.splice(pair.i, 2, joinTables(pair.list[pair.i].value, pair.list[pair.j].value));
      pkg.checkLossOnSave = false;
      assert.deepEqual(tablesIn(await pkg.save()), tablesIn(word));
    }
  }
});

test('D14: splitTable refuses a row it can\'t split above, and leaves its table untouched', async () => {
  const [t] = await contentOf(a());
  assert.throws(() => splitTable(t.value, 2), /No row 2/);
  const before = JSON.stringify(t.value.content.length);
  const split = splitTable(t.value, 1);
  assert.equal(JSON.stringify(t.value.content.length), before);
  assert.deepEqual([split.first.value.content.length, split.second.value.content.length], [1, 1]);
  assert.equal(split.between.value.content?.length ?? 0, 0);
});

test('D15: deleteParagraphBetweenTables deletes as Word did on each of the delete round\'s pairs', async () => {
  for (const [name, , input, op] of deletes.JOBS) {
    const pkg = await OpcPackage.load(await deletes.templateOf(input));
    const body = await pkg.getBody();
    const content = body.content;
    const index = content.findIndex((e, k) => k > 0 && e.value?.TYPE_NAME === 'org_docx4j_wml.P' && content[k - 1].value?.TYPE_NAME === 'org_docx4j_wml.Tbl');
    if (op === 'delete-between-tracked') pkg.changeTrackingMode = 'TrackAll';
    const styles = await pkg.getMainDocumentPart().styleDefinitionsPart.readContents();
    const did = deleteParagraphBetweenTables(content, index, { styles, defaultTableStyleId: defaultTableStyleIdOf(pkg), tracker: body.changeTracker });
    assert.equal(did, { 'td-01-alike': 'joined', 'td-03-default-named': 'joined', 'td-07-changes': 'joined', 'td-08-alike-tracked': 'marked', 'td-09-style-tracked': 'marked' }[name] ?? 'touching', name);
    pkg.checkLossOnSave = false;
    const saved = await pkg.save();
    const word = read(`results-delete/${name}.${input.replace('.docx', '')}.word.docx`);
    assert.deepEqual(splitShape(saved), splitShape(word), name);
    let ours = tablesIn(saved);
    // Word drops a w:tblStyle naming the default table style on open (td-03), and a lone w:tblPrChange (td-07), which
    // tablesIn leaves out; the join writes A's w:tblPr as the file has it
    if (name === 'td-03-default-named') ours = ours.map((t) => ({ ...t, tblPr: t.tblPr.filter((x) => !x.startsWith('tblStyle')) }));
    if (name === 'td-07-changes') assert.ok(body.tables[0].tbl.tblPr.tblPrChange, 'A\'s lone change kept as the file has it');
    assert.deepEqual(ours, tablesIn(word), name);
  }
});
