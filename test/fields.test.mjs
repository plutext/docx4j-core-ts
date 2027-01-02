// CR-012 phase 5a: fields: update (REQ-506, REQ-523, REQ-524), over src/model/fields/. The evaluators are held to docx4j's
// answers for 3,000 instructions in two sets of number symbols (fields/instructions.tsv), the text model to docx4j's for
// every committed document holding a field it computes (fields/readings.tsv), and both to Word 365's own results of docx4j's
// probes (fields/probes/). fields/README.md says how each was made. docx4j's FieldValuesInfoTest, FieldValuesPromptsTest,
// FieldsNeverStoredAndTriggersTest, FieldPartAndSimpleSetTest and AbsentPropertyFieldsTest are mirrored, then this
// package's own cases.
process.env.TZ = 'UTC';

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readdirSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { Inspect, PlainText, TextOptions, Texts, WordprocessingMLPackage } from '../dist/index.mjs';
import { PackageTrees } from '../dist/model/text/TextContext.mjs';
import { FieldContext } from '../dist/model/fields/FieldContext.mjs';
import { FieldInstruction } from '../dist/model/fields/FieldInstruction.mjs';
import { computeField } from '../dist/model/fields/computeField.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const dir = join(here, 'fields');
const bytes = (name) => new Uint8Array(readFileSync(join(dir, name)));
const load = (name) => WordprocessingMLPackage.load(bytes(`probes/${name}`));
const textOf = async (pkg, options = {}) => PlainText.of(await Texts.of(pkg, { fields: 'update', ...options }));

// ---------------------------------------------------------------- a package of our own

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument.';

/** A .docx of a body, with any other part: `parts` by name, each its relationship type, content type and XML. */
function docx(body, parts = {}) {
  const word = Object.entries(parts).filter(([name]) => name.startsWith('word/'));
  const top = Object.entries(parts).filter(([name]) => !name.startsWith('word/'));
  const rels = (list, first = '') => `<Relationships xmlns="${RELS}">${first}${list.map(([name, p], i) =>
    `<Relationship Id="rId${i + 2}" Type="${p.type}" Target="${name.replace('word/', '')}"/>`).join('')}</Relationships>`;
  const files = {
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Override PartName="/word/document.xml" ContentType="${OFFICE}wordprocessingml.document.main+xml"/>`
      + Object.entries(parts).map(([name, p]) => `<Override PartName="/${name}" ContentType="${p.contentType}"/>`).join('') + '</Types>',
    '_rels/.rels': rels(top, `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>`),
    'word/_rels/document.xml.rels': rels(word),
    'word/document.xml': `<w:document ${NS}><w:body>${body}</w:body></w:document>`,
  };
  for (const [name, p] of Object.entries(parts)) files[name] = p.xml;
  return zipSync(Object.fromEntries(Object.entries(files).map(([name, xml]) => [name, strToU8(xml)])));
}
const packageOf = (body, parts) => WordprocessingMLPackage.load(docx(body, parts));

const run = (t, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const char = (type) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (instr, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:instrText xml:space="preserve">${instr.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</w:instrText></w:r>`;
const field = (instr, cached = 'OLD', rPr = '') => `${char('begin')}${code(instr, rPr)}${char('separate')}${run(cached)}${char('end')}`;
const p = (...content) => `<w:p>${content.join('')}</w:p>`;
const line = (label, instr, cached) => p(run(`${label} = `), field(instr, cached));

/** `LABEL = value` lines, by label. */
const lines = (text) => new Map(text.split(/\r?\n/).map((l) => /^(\w+) =(?: (.*))?$/.exec(l)).filter(Boolean).map((m) => [m[1], (m[2] ?? '').trim()]));

const SETTINGS = (inner) => ({ 'word/settings.xml': { type: `${R}/settings`, contentType: `${OFFICE}wordprocessingml.settings+xml`, xml: `<w:settings ${NS}>${inner}</w:settings>` } });
const CORE = (inner) => ({ 'docProps/core.xml': { type: `${RELS}/metadata/core-properties`, contentType: 'application/vnd.openxmlformats-package.core-properties+xml',
  xml: '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
    + `${inner}</cp:coreProperties>` } });

/** An evaluator over a package, as the Extractor makes one, with bookmarks of the caller's. */
async function evaluator(pkg, bookmarks = {}) {
  const trees = await PackageTrees.read(pkg);
  const context = new FieldContext({ properties: trees.propertiesParts, settings: trees.settings, content: trees.main.document.body.content,
    resolver: trees.resolver, documentLanguage: trees.documentLanguage, zone: 'UTC' }, new Map(Object.entries(bookmarks)));
  return (instr) => computeField(instr, context, {});
}

// ---------------------------------------------------------------- docx4j's answers

test('every file under fields/ is the one its manifest names', () => {
  const rows = readFileSync(join(dir, 'SHA1SUMS'), 'utf8').trim().split('\n').map((l) => l.split('  '));
  assert.ok(rows.length > 45);
  for (const [sha1, name] of rows) assert.equal(createHash('sha1').update(readFileSync(join(dir, name))).digest('hex'), sha1, name);
});

test('the evaluators give docx4j\'s answer to each of 3,000 instructions, in "." and "," documents', async () => {
  const rows = readFileSync(join(dir, 'instructions.tsv'), 'utf8').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
  assert.equal(rows.length, 3000);
  /** docx4j's round hash-w1, which these answers are older than (CR-042 section 14.7): what a text comes to under a picture, a half rounded up, the sign before the spaces, and an x before the point. */
  const byHash = (code, here, there) => /\\#/.test(code) && (/\\# "[^0#"]*x/.test(code) || /^ ?(QUOTE|REF|DOCPROPERTY) /i.test(code)
    || here.replace(/[- ]/g, '') === there.replace(/[- ]/g, '') || Math.abs(Number(here.replace(/\D/g, '')) - Number(there.replace(/\D/g, ''))) === 1);
  const bookmarks = { x: '5', words: 'abc', greeting: 'Hello World', big: '1234567.891', neg: '-2.5', comma: '1,234.5' };
  for (const [column, name] of [[1, 'symbols-point.docx'], [2, 'symbols-comma.docx']]) {
    const evaluate = await evaluator(await WordprocessingMLPackage.load(bytes(name)), bookmarks);
    // Word's own rules since, where docx4j had others (CR-012 section 38, CR-042 sections 12 to 14), each told from the code and both answers:
    const same = (here, there) => here.trimEnd().toLowerCase() === there.toLowerCase();
    const byWord = ([code], here, there) =>
      (/\\\* *\S*caps?\b/i.test(code) && same(here, there))                    // the rest of a word kept, and spaces at the end
      || (/^ ?CREATEDATE .*\\\* Upper/.test(code) && same(here, there))         // a date's own switches
      // a number format writes the field's own number, rounded, whatever its name's case, and a text's several worked out as a formula
      || (/\\\* *(ROMAN|ARABIC|ALPHABETIC)/i.test(code) && /^(Error! Number cannot be represented in specified format\.| |-?\d+|[ivxlcdm]+|[a-z]+)$/i.test(here))
      || (code === 'IF 5 >= nope \\* Upper no \\* Lower' && same(here, there))  // two switches, in order
      || byHash(code, here, there)
      || (/\\@ "(T|hh:mm tt)"/.test(code) && /T|tt$/i.test(here));              // a letter that is no part of a date is itself (section 14.7)
    const differ = rows.map((row) => [row, evaluate(row[0]) ?? '\u2400']).filter(([row, here]) => here !== row[column]);
    assert.deepEqual(differ.filter(([row, here]) => !byWord(row, here, row[column])).map(([row, here]) => `${row[0]}: docx4j ${row[column]}, here ${here}`), [], name);
    assert.deepEqual([name, differ.length], [name, column === 1 ? 483 : 479]);
  }
});

test('\\* Caps and \\* FirstCap, two switches in one field and a number in words: Word 365\'s results for all 231 fields of the round core-ts-numfmt-2 (CR-012 section 38, CR-042 section 12)', async () => {
  const file = (name) => readFileSync(join(dir, 'case-switches', name), 'utf8').replace(/^\uFEFF/, '');
  // Word's text save has an en dash as a hyphen and a no-break space as a space; its own save has them as they were
  const cases = (text) => new Map([...text.replace(/\u00a0/g, ' ').replace(/\u2013/g, '-').matchAll(/^(C\d+) \[(.*?)\]\r?$/gm)].map((m) => [m[1], m[2]]));
  const word = cases(file('nw6-caps-word365.txt'));
  const ours = cases(PlainText.of(await Texts.of(await WordprocessingMLPackage.load(bytes('case-switches/nw6-caps.docx')), { fields: 'update' })));
  const all = file('cases.tsv').trim().split('\n').slice(1).map((l) => l.split('\t'));
  assert.equal(word.size, 231);
  assert.deepEqual(all.filter(([, id]) => ours.get(id) !== word.get(id)).map(([, id, , , code]) => `${id} ${code}`), []);
  assert.equal(word.get(all.find(([, , , , code]) => code === '=121 \\* DollarText \\* Caps')[1]), 'One Hundred Twenty-One And 00/100');
});

test('a field\'s \\* switches beside an apostrophe or a quotation mark, two and three at a time, and with a number format or a date picture: Word 365\'s results for all 252 fields of docx4j\'s round caps-w1 (CR-042 section 12)', async () => {
  const cases = (text) => new Map([...text.matchAll(/^(C\d+) \[(.*)\]\r?$/gm)].map((m) => [m[1], m[2]]));
  const read = async (name, options) => cases(PlainText.of(await Texts.of(await WordprocessingMLPackage.load(bytes(`case-switches/${name}.docx`)), options)));
  const word = await read('caps-w1-word365');                             // its own save, since its text save has curly quotes straight
  const ours = await read('caps-w1', { fields: 'update' });
  const all = readFileSync(join(dir, 'case-switches/caps-w1.tsv'), 'utf8').trim().split('\n').map((l) => l.split('\t'));
  assert.deepEqual([word.size, ours.size, all.length], [252, 252, 252]);
  assert.deepEqual(all.filter(([id]) => ours.get(id) !== word.get(id)).map(([id, code]) => `${id} ${code}: Word ${word.get(id)}, here ${ours.get(id)}`), []);
  const result = (code) => word.get(all.find((row) => row[1] === code)[0]);
  assert.equal(result('QUOTE "the NASA\'S" \\* Caps'), "The NASA'S");
  assert.equal(result('CREATEDATE \\* MERGEFORMAT \\@ "d MMMM yyyy" \\* Upper'), 'ERROR! PICTURE SWITCH MUST BE FIRST FORMATTING SWITCH.');
});

test('what a field\'s \\* switches do that no Word file has: the order, a picture Word refuses, several numbers in a text, and a number in words left as Word stored it (CR-042 sections 12 to 14)', async () => {
  const evaluate = await evaluator(await WordprocessingMLPackage.load(bytes('symbols-point.docx')), { words: 'abc' });
  for (const [instr, result] of [
    ['QUOTE "one TWO" \\* MERGEFORMAT \\* Upper', 'ONE TWO'],                // MERGEFORMAT changes no text, wherever it stands
    ['QUOTE "one" \\* Upper \\* Lower \\* FirstCap', 'One'],
    ['QUOTE "one" \\* Upper \\*', 'ONE'],
    ['QUOTE "one" \\*', 'Error! Switch argument not specified.'],
    ['=9.20+5.35 \\* DollarText \\* Upper', 'FOURTEEN AND 55/100'],         // ECMA-376 17.16.4.3.1's own example
    ['=1,000*2 \\* cardtext', 'two thousand'],                             // a grouped value is a number, and the switch takes any case
    ['=999999 \\* CardText', 'nine hundred ninety-nine thousand nine hundred ninety-nine'],
    ['REF words \\* CardText', 'abc'],
    ['=1,000 \\* roman', 'm'], ['=1,000 \\* Arabic', '1000'], ['=255 \\* hex', 'FF'], ['=12 \\* arabicdash', '- 12 -'],
    ['QUOTE "3 cats and 4 dogs" \\* Arabic', '7'],                        // added up, as Word does a date's
    ['QUOTE "13/04 and 2" \\* Arabic', '5'],                             // and with a sign between them worked out as a formula
    ['=1/0 \\* CardText', '!Zero Divide'],
  ]) assert.equal(evaluate(instr), result, instr);

  // English words only: in any other language the field keeps the result Word stored; digits and letters are computed there
  const inLanguage = (lang, instr) => field(instr, 'stored').replace('<w:r>', `<w:r><w:rPr>${lang}</w:rPr>`);   // the run its begin is in
  const body = (lang) => ['=3 \\* CardText', '=3 \\* Ordinal', '=1+2 \\* roman', 'QUOTE "ii" \\* Upper'].map((instr, i) => p(run(`F${i} = `), inLanguage(lang, instr))).join('');
  const read = async (lang, options = {}) => [...lines(PlainText.of(await Texts.of(await packageOf(body(lang)), { fields: 'update', ...options }))).values()];
  assert.deepEqual(await read('<w:lang w:val="fr-FR"/>'), ['stored', 'stored', 'iii', 'II']);
  assert.deepEqual(await read('<w:lang w:val="en-AU"/>'), ['three', '3rd', 'iii', 'II']);
  assert.deepEqual(await read(''), ['three', '3rd', 'iii', 'II']);                                 // no language stated anywhere: the stand-in's
  assert.deepEqual(await read('', { default_language: 'tr-TR' }), ['stored', 'stored', 'iii', 'İİ']);
});

/** The harness's records (java/FieldReadings.java), by document: `view`, then a line per block holding a field and per field. */
function readings() {
  const documents = new Map();
  let into;
  for (const l of readFileSync(join(dir, 'readings.tsv'), 'utf8').trim().split('\n')) {
    if (l.startsWith('D\t')) documents.set(l.slice(2), into = []);
    else into.push(l);
  }
  return documents;
}
const quote = (s) => (s === undefined ? 'null' : `"${s.replace(/\\/g, '\\\\').replace(/\n/g, '\\n').replace(/\r/g, '\\r').replace(/\t/g, '\\t')}"`);
function recorded(blocks, into) {
  for (const b of blocks) {
    if (b.fields.length > 0) into.push(`B\t${b.address}\t${quote(b.text)}`);
    for (const f of b.fields) into.push(`F\t${quote(f.instr)}\t${quote(f.result)}\t${f.updated === true}`);
    for (const row of b.rows) for (const cell of row.cells) recorded(cell.blocks, into);
  }
}

/** Where a field's own language decides the names in a date (REQ-524, as Word): docx4j's text model has the document's for all. */
const IN_THE_RUNS_LANGUAGE = new Set(['at22-dates', 'at31-dates-theme-de', 'at32-dates-defaults-de']);

/** A built-in date property with no picture: docx4j has it as the file does, Word as a date, here in the document's language (CR-042 section 14.7). */
const AS_A_DATE = { '2001-01-01T01:01:00Z': '1/1/2001 1:01 AM', '2002-02-02T02:02:00Z': '2/2/2002 2:02 AM', '2003-03-03T03:03:00Z': '3/3/2003 3:03 AM' };

test('the text model gives docx4j\'s fields and text for every committed document holding a field it computes, in the three views', async () => {
  const documents = readings();
  assert.equal(documents.size, 99);
  const pinned = new Set();
  for (const [name, lines] of documents) {
    const theirs = lines.map((l) => (/DOCPROPERTY/.test(l) ? l.replace(/200\d-0\d-0\dT0\d:0\d:00Z/, (iso) => AS_A_DATE[iso] ?? iso) : l));
    const ours = [];
    for (const view of ['accepted', 'original', 'markup']) {
      ours.push(`V\t${view}`);
      const pkg = await WordprocessingMLPackage.load(new Uint8Array(readFileSync(join(here, name))));
      recorded((await Texts.of(pkg, { view, fields: 'update', charts: false, include: 'headers,footers' })).blocks, ours);
    }
    const stem = name.slice(name.lastIndexOf('/') + 1).replace('.docx', '');
    if (IN_THE_RUNS_LANGUAGE.has(stem)) {
      assert.equal(ours.length, theirs.length, name);
      const differ = ours.flatMap((l, i) => (l === theirs[i] || !l.startsWith('F') ? [] : [l.split('\t')[1]]));
      assert.ok(differ.length > 0 && differ.every((instr) => /^" CREATEDATE \\\\@ /.test(instr)), `${name}: ${differ.join(', ')}`);
      pinned.add(stem);
    } else {
      assert.deepEqual(ours, theirs, name);
    }
  }
  assert.deepEqual(pinned, IN_THE_RUNS_LANGUAGE);
});

// ---------------------------------------------------------------- Word 365's results

test('docx4j CR-067\'s probe: the document information fields and references as Word 365 updated them', async () => {
  const text = readFileSync(join(dir, 'probes/cr067-phase1/results.txt'), 'utf8');
  const word = new Map([...text.slice(text.indexOf('Results:')).matchAll(/^(P\d\d_[A-Z0-9_]+) = (.*)$/gm)].map((m) => [m[1], m[2].trim()]));
  assert.equal(word.size, 25);
  const pkg = await load('cr067-phase1/field-probe-r1.docx');
  pkg.dateTimeZone = 'Australia/Sydney';                                 // the zone of the machine Word ran on
  const ours = lines(await textOf(pkg));
  const differ = [...word].filter(([label, value]) => ours.get(label) !== value).map(([label, value]) => `${label}: ${value} | ${ours.get(label)}`);
  assert.deepEqual(differ, [
    // Word's error texts, where the stored result is kept (REQ-506)
    'P08_INFO_NOARG: Error! Unknown info keyword. | OLD', 'P09_INFO_NOPE: Error! Unknown info keyword. | OLD',
    'P15_REF_NOPE: Error! Reference source not found. | OLD', 'P19_NOTEREF_NOPE: Error! Bookmark not defined. | OLD',
    // the user's name and initials, which nothing here holds
    'P20_USERNAME: Author A | OLDUSER', 'P21_USERINITIALS: AA | OLDUSER', 'P22_USERADDRESS:  | OLDUSER']);
});

/** Word's result by field, `F01 [result]`, and ours of the same document under its symbols. */
async function numbersAndDates(name, window, decimal, list) {
  const parse = (text) => new Map(text.split(/\r?\n/).map((l) => /^([A-Z]\d\d) \[(.*)\]$/.exec(l)).filter(Boolean).map((m) => [m[1], m[2]]));
  const pkg = await load(`cr089-at/${name}.docx`);
  pkg.dateTimeZone = 'Australia/Sydney';
  if (decimal !== undefined) {
    const settings = await pkg.mainDocumentPart.documentSettingsPart.getContents();
    settings.decimalSymbol = { TYPE_NAME: 'org_docx4j_wml.CTSettings.DecimalSymbol', val: decimal };
    settings.listSeparator = { TYPE_NAME: 'org_docx4j_wml.CTSettings.ListSeparator', val: list };
  }
  const ours = parse(await textOf(pkg));
  const word = parse(readFileSync(join(dir, `probes/cr089-at/word-${window}.txt`), 'utf8'));
  assert.deepEqual([...ours.keys()], [...word.keys()], window);
  return Object.fromEntries([...word].filter(([key, value]) => ours.get(key) !== value).map(([key]) => [key, ours.get(key)]));
}

test('docx4j\'s NumberSymbolsWordTest: numbers in the document\'s symbols as Word 365 writes them (REQ-523)', async () => {
  // docx4j's own departures, each for its reason there: a no-break space groups; a double's digits; U+2019 groups; the
  // value for a bracketed operand
  assert.deepEqual(await numbersAndDates('at12-dec-point', 'au-at12'), { F06: '6,277,739,585.73717', F25: '1\u00A0234\u00A0567\u00A0891' });
  assert.deepEqual(await numbersAndDates('at11-dec-comma', 'de-at11'), { F25: '1\u00A0234\u00A0567,89' });
  assert.deepEqual(await numbersAndDates('at21-numbers', 'au-at21'), { N10: '1\u2019234\u2019567.89', N11: '1\u2019234\u2019567.891' });
  assert.deepEqual(await numbersAndDates('at21-numbers', 'ir-at21', '/', '\u061B'), {});
  assert.deepEqual(await numbersAndDates('at33-negatives', 'au-at33'), { G08: '1234.5' });
  assert.deepEqual(await numbersAndDates('at33-negatives', 'faarab-at33', '\u066B', '\u061B'), {});
  assert.deepEqual(await numbersAndDates('at34-persian', 'au-at34'), {});
  assert.deepEqual(await numbersAndDates('at34-persian', 'fadot-at34', '.', '\u061B'), {});
  assert.deepEqual(await numbersAndDates('at34-persian', 'faarab-at34', '\u066B', '\u061B'), {});
});

test('a date\'s names are in the language of the field\'s own runs, its default form the document\'s language\'s (REQ-524), as Word 365 writes them', async () => {
  // with no language in the document Word writes its machine's form, which no reader can know: en-US's here, the WD's rule
  const enUS = '2/3/2024 3:05:00 PM';
  assert.deepEqual(await numbersAndDates('at22-dates', 'au-at22'), { D01: enUS, D02: enUS });
  assert.deepEqual(await numbersAndDates('at31-dates-theme-de', 'au-at31'), { D01: enUS, D02: enUS });
  assert.deepEqual(await numbersAndDates('at32-dates-defaults-de', 'au-at32'), {});
});

test('docx4j\'s ExpressionProbeWordTest: 115 formulas, comparisons and conditions as Word 365 computes them', async () => {
  const read = async (name, options) => lines(PlainText.of(await Texts.of(await WordprocessingMLPackage.load(
    new Uint8Array(readFileSync(join(here, 'fixtures', 'fields', name)))), options)));
  const word = await read('expr-probe-r1-word365.docx', {});
  const ours = await read('expr-probe-r1.docx', { fields: 'update' });
  assert.equal(word.size, 115);
  for (const [label, value] of word) assert.equal(ours.get(label), label.startsWith('F20_') ? '!Undefined Bookmark, NOPE' : value, label);
  assert.equal(word.get('S01_SET'), '');
});

/** What Word's PDFs paint for LISTNUM and AUTONUM, whose results Word never stores (docx4j's Phase3ProbeWordTest). */
const LIST_NUMBERS = { L01_LISTNUM: 'i)', L02_LISTNUM: 'ii)', L03_LEVEL2: 'b)', L04_LEVEL3: 'i)', L05_LEVEL1: '2)', L06_START: 'x)', L07_AFTER_START: 'xi)',
  L08_TWO_IN_ONE: 'xii) and xiii)', L09_LEGAL: '2.1.14.', L10_LEGAL_L2: '2.2.', L11_LEGAL_L2: '2.3.', L12_LEGAL_L1: '2.3.1.', L13_OUTLINE: '2.',
  L14_OUTLINE_L2: 'D.', L15_OUTLINE_L3: '1.', L16_NUMBERDEFAULT: 'ii)', L17_L2_START: 'e)', L18_L2_NEXT: 'f)', L19_L1_AFTER: 'i)', A01_AUTONUM: '1.',
  A02_AUTONUM: '2.', A03_SEPARATOR: '3:', A04_AUTONUM: '4.', A05_LGL_H1: '1.', A06_LGL_H2: '1.1.', A07_LGL_H2: '1.2.', A08_LGL_H1: '2.',
  A09_LGL_H2_NOPERIOD: '2.1', A10_LGL_NORMAL: '2.1.1.', A11_OUT_H1: 'III.', A12_OUT_H2: 'A.', A13_OUT_H3: '1.', A14_OUT_H2: 'B.', A15_AUTONUM_AFTER: '1.' };
const LIST_NUMBERS_2 = { R01_LISTNUM: '1)', R02_LISTNUM: '2)', R03_LEVEL3: 'i)', R04_LEVEL2: 'b)', R05_LEGAL: '3.', R06_AFTER_H1: 'a)', R07_AFTER_H2: 'i)',
  R08_IN_H1: '4)', R09_LEVEL1: '5)', R10_AFTER_H3: '(1)', R11_AUTONUM: '1.', R12_AUTONUM: '2.', R13_AUTONUM_AFTER_H1: '3.', R14_AUTONUM_IN_H1: '1.',
  R15_AUTONUMLGL: '1.1.' };

test('docx4j\'s Phase3ProbeWordTest: list numbers, symbols and counts as Word 365 paints and computes them', async () => {
  const label = (value) => value.replace(/ ?heading text$/, '');
  const first = lines(await textOf(await load('cr067-phase3/phase3-probe-r1.docx')));
  for (const [key, value] of Object.entries(LIST_NUMBERS)) assert.equal(label(first.get(key)), value, key);
  const second = lines(await textOf(await load('cr067-phase3/listnum-probe-r2.docx')));
  for (const [key, value] of Object.entries(LIST_NUMBERS_2)) assert.equal(label(second.get(key)), value, key);
  assert.equal(first.get('S03_SYMBOL_FONT'), '\uF0A9');
  assert.equal(first.get('S14_NO_ARGUMENT'), '###');
  assert.equal(first.get('S10_LETTER'), 'A');
  assert.equal(first.get('N01_FILENAME'), 'OLD', 'no file name here');
  // Word's status bar and NUMWORDS: 36 words, 212 characters
  const counts = lines(await textOf(await load('cr067-phase3/numwords-probe-r1.docx')));
  assert.equal(counts.get('W01_NUMWORDS'), '36');
  assert.equal(counts.get('W02_NUMCHARS'), '212');
});

test('docx4j\'s FieldsNeverStoredAndTriggersTest: a list number has no result unless computed, a symbol its character always', async () => {
  const word = lines(new TextDecoder('windows-1252').decode(bytes('probes/cr067-phase3/phase3-probe-r1-word365.txt')));
  const pkg = await load('cr067-phase3/phase3-probe-r1.docx');
  const result = await Texts.of(pkg, {});
  const cached = lines(PlainText.of(result));
  for (const key of ['L01_LISTNUM', 'L03_LEVEL2', 'L09_LEGAL', 'L16_NUMBERDEFAULT', 'A01_AUTONUM', 'A05_LGL_H1', 'A11_OUT_H1', 'A15_AUTONUM_AFTER']) {
    assert.equal(word.get(key).replace('heading text', '').trim(), '', `${key} (Word)`);
    assert.equal(cached.get(key).replace('heading text', '').trim(), '', key);
  }
  assert.deepEqual([word.get('S01_DECIMAL'), cached.get('S01_DECIMAL'), cached.get('S05_UNICODE'), cached.get('S03_SYMBOL_FONT'), cached.get('S09_OVER_255')],
    ['', '\u00A9', '\u20AC', '\uF0A9', '###']);
  assert.equal(cached.get('N01_FILENAME'), 'OLD');
  const listFields = result.blocks.flatMap((b) => b.fields).filter((f) => /^\s*(LISTNUM|AUTONUM)/i.test(f.instr ?? ''));
  assert.ok(listFields.length > 30);
  assert.ok(listFields.every((f) => f.result === undefined));
  const noResult = (r) => r.warnings.filter((w) => w.kind === 'field.no_result').length;
  assert.equal(noResult(await Texts.of(pkg, { fields: 'update' })), noResult(result));
  // the inspector names the fields Word updates by itself
  const { findings } = await Inspect.of(await load('cr067-fields-fun/one-file-many-readings.docx'));
  assert.deepEqual(findings.filter((f) => /^fields\.(auto|print)_update$/.test(f.kind)).map((f) => `${f.kind} ${f.excerpt.trim().split(' ')[0]}`).sort(),
    ['fields.auto_update DATE', 'fields.print_update PAGE']);
});

test('docx4j\'s FieldsFunMemoTest: one file, its stored results and Word\'s F9', async () => {
  const pkg = await load('cr067-fields-fun/one-file-many-readings.docx');
  const paragraphs = (text) => text.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  const word = paragraphs(new TextDecoder('windows-1252').decode(bytes('probes/cr067-fields-fun/one-file-many-readings-word365-f9.txt')));
  const ours = paragraphs(await textOf(pkg));
  assert.deepEqual(word.filter((l) => !ours.includes(l)), [
    'To: Finance. From: Procurement. Prepared in 2026.',                 // DATE, which REQ-506 never computes
    'Printed on page one.',                                              // PAGE, which needs a layout
  ]);
  const cached = paragraphs(await textOf(pkg, { fields: 'cached' }));
  for (const l of ['Payment terms: Net 90 days.', 'Amount due: $500.', 'Subtotal check: 2 + 2 = 5.', 'Reviewer note: none.']) assert.ok(cached.includes(l), l);
});

/** docx4j's AbsentPropertyFieldsTest: what is computed as Word computes it, in every file. */
const AS_WORD = ['TITLE', 'SUBJECT', 'KEYWORDS', 'COMMENTS', 'LASTSAVEDBY', 'REVNUM', 'INFO_TITLE', 'DOCPROPERTY_TITLE', 'DOCPROPERTY_SUBJECT', 'DOCPROPERTY_AUTHOR',
  'DOCPROPERTY_KEYWORDS', 'DOCPROPERTY_COMMENTS', 'DOCPROPERTY_LASTSAVEDBY', 'DOCPROPERTY_REVISIONNUMBER', 'DOCPROPERTY_COMPANY', 'DOCPROPERTY_MANAGER',
  'DOCPROPERTY_HYPERLINKBASE', 'DOCPROPERTY_TOTALEDITINGTIME', 'DOCPROPERTY_CUSTOM1', 'DOCPROPERTY_NOSUCHNAME'];

test('docx4j\'s AbsentPropertyFieldsTest: a property the document lacks, as Word 365 shows it', async () => {
  for (const name of ['fp-00-control', 'fp-01-no-core', 'fp-02-no-app', 'fp-03-no-custom', 'fp-04-no-properties', 'fp-05-properties-missing']) {
    const word = lines(readFileSync(join(dir, `probes/cr067-absent-properties/${name}-word365.txt`), 'utf8'));
    const ours = lines(await textOf(await load(`cr067-absent-properties/${name}.docx`)));
    for (const key of AS_WORD) assert.equal(ours.get(key), word.get(key), `${name} ${key}`);
    if (/no-core|no-properties|properties-missing/.test(name)) {
      for (const key of ['DOCPROPERTY_LASTSAVEDTIME', 'DOCPROPERTY_LASTPRINTED']) assert.deepEqual([word.get(key), ours.get(key)], ['', ''], `${name} ${key}`);
      assert.deepEqual([ours.get('TITLE'), ours.get('DOCPROPERTY_TITLE')], ['', 'Error! Unknown document property name.'], name);
    }
  }
  // Word's user, its clock and its own values stand as they were stored
  const none = lines(await textOf(await load('cr067-absent-properties/fp-04-no-properties.docx')));
  for (const key of ['AUTHOR', 'CREATEDATE', 'SAVEDATE', 'PRINTDATE', 'DOCPROPERTY_CREATETIME', 'DOCPROPERTY_TEMPLATE', 'DOCPROPERTY_NAMEOFAPPLICATION',
    'DOCPROPERTY_PAGES', 'DOCPROPERTY_WORDS', 'DOCPROPERTY_LINES', 'DOCPROPERTY_SECURITY']) assert.equal(none.get(key), `STALE_${key}`, key);
});

test('docx4j\'s docprop-case probe: a property\'s name in any case', async () => {
  const text = await textOf(await load('docprop-case/docprop-case.docx'));
  const values = text.split('\n').map((l) => /^K\d DOCPROPERTY [^:]*: (.*) \(end\)$/.exec(l)?.[1]).filter(Boolean);
  assert.deepEqual(values, ['Acme Ltd', 'Acme Ltd', 'Acme Ltd', 'Acme Ltd', 'The Title', 'The Title', 'Error! Unknown document property name.']);
});

// ---------------------------------------------------------------- docx4j's text model tests

test('docx4j\'s FieldValuesInfoTest: INFO names what the text model computes, and no more', async () => {
  const evaluate = await evaluator(await packageOf(p(run('x')), CORE('<dc:title>The Title</dc:title>')));
  assert.equal(evaluate(' INFO Title '), 'The Title');
  assert.equal(evaluate(' TITLE '), 'The Title');
  for (const instr of [' DATE ', ' INFO Date ', ' INFO Time ', ' INFO PrintDate ', ' INFO ', ' INFO Nope ']) assert.equal(evaluate(instr), undefined, instr);
});

test('docx4j\'s FieldValuesPromptsTest: ASK and FILLIN give their default', async () => {
  const pkg = await packageOf(line('A', ' ASK Who "Your name?" \\d "Jane" ') + line('R', ' REF Who ') + line('F', ' FILLIN "Colour?" \\d "blue" ')
    + line('N', ' FILLIN "Colour?" '));
  assert.deepEqual([...lines(await textOf(pkg)).values()], ['', 'Jane', 'blue', '']);
  const cached = [...lines(await textOf(pkg, { fields: 'cached' })).values()];
  assert.deepEqual([cached[0], cached[1], cached[2]], ['OLD', 'OLD', 'OLD']);
});

test('docx4j\'s FieldPartAndSimpleSetTest: a header\'s list number keeps its result; a SET shows nothing in either form', async () => {
  const listNumber = (stored) => field(' LISTNUM ', stored);
  const pkg = await packageOf(`${p(listNumber('STALE_A'), run(' first'))}${p(listNumber('STALE_B'), run(' second'))}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr>`,
    { 'word/header1.xml': { type: `${R}/header`, contentType: `${OFFICE}wordprocessingml.header+xml`, xml: `<w:hdr ${NS}>${p(listNumber('HDR_STORED'))}</w:hdr>` } });
  const { blocks } = await Texts.of(pkg, { fields: 'update', include: 'headers' });
  assert.deepEqual(blocks.map((b) => [b.story, b.text]), [['HEADER', 'HDR_STORED'], ['MAIN', '1) first'], ['MAIN', '2) second']]);
  for (const fields of ['cached', 'update']) {
    const set = await Texts.of(await packageOf(p('<w:fldSimple w:instr=" SET Price 5 "><w:r><w:t>SIMPLE_STORED</w:t></w:r></w:fldSimple>', run(' after'))
      + p(field(' SET Cost 7 ', 'COMPLEX_STORED'), run(' after'))), { fields });
    assert.ok(!set.blocks.some((b) => /STORED/.test(b.text)), fields);
    assert.deepEqual(set.blocks.map((b) => b.fields.map((f) => f.result)), [[''], ['']], fields);
  }
});

// ---------------------------------------------------------------- this package's own

test('a field\'s code is read as docx4j\'s FieldInstruction reads it', () => {
  const read = (s) => { const i = FieldInstruction.parse(s); return [i.name, i.argument]; };
  assert.deepEqual(read(' MERGEFIELD "First Name" \\* Upper '), ['MERGEFIELD', 'First Name']);
  assert.deepEqual(read('=SUM(ABOVE) \\# "#,##0.00"'), ['=', 'SUM(ABOVE)']);
  assert.deepEqual(read(' DATE \\@ "d MMMM yyyy" '), ['DATE', undefined]);
  assert.deepEqual(read('   '), [undefined, undefined]);
  const seq = FieldInstruction.parse(' SEQ Table \\* ARABIC \\r 3 ');
  assert.deepEqual([seq.switchValue('\\*'), seq.switchValue('\\r'), seq.switchValue('\\#'), seq.hasSwitch('\\H')], ['ARABIC', '3', undefined, false]);
  assert.equal(FieldInstruction.parse(' PAGEREF _Toc1 \\h ').switchValue('\\h'), '');
});

test('a REF before its bookmark takes the text there as stored, one after it as computed, and a nested field\'s result is an operand', async () => {
  const bookmark = `<w:bookmarkStart w:id="1" w:name="total"/>${field(' =2+3 ', 'STORED')}<w:bookmarkEnd w:id="1"/>`;
  const nested = `${char('begin')}${code(' IF ')}${field(' REF total ', '0')}${code(' > 4 "many" "few" ')}${char('separate')}${run('STALE')}${char('end')}`;
  const pkg = await packageOf(line('BEFORE', ' REF total ', 'STALE') + p(run('AT = '), bookmark) + line('AFTER', ' REF total ', 'STALE') + p(run('IF = '), nested));
  // each field in document order, as Word's F9 goes and docx4j's reading does
  assert.deepEqual([...lines(await textOf(pkg))], [['BEFORE', 'STORED'], ['AT', '5'], ['AFTER', '5'], ['IF', 'many']]);
  const { blocks } = await Texts.of(pkg, { fields: 'update' });
  assert.ok(blocks.flatMap((b) => b.fields).every((f) => f.updated));
  assert.ok((await Texts.of(pkg, {})).blocks.flatMap((b) => b.fields).every((f) => !f.updated));
});

test('a caller reading blocks one by one under a context gets each number the whole reading gives', async () => {
  const seq = (n) => p(run('Figure '), field(' SEQ Figure \\* ARABIC ', '0'), run(` item ${n}`));
  const pkg = await packageOf(seq(1) + seq(2) + line('SETS', ' SET n 7 ') + seq(3) + line('READS', ' REF n '));
  const options = { fields: 'update' };
  const whole = (await Texts.of(pkg, options)).blocks.map((b) => b.text);
  assert.deepEqual(whole, ['Figure 1 item 1', 'Figure 2 item 2', 'SETS = ', 'Figure 3 item 3', 'READS = 7']);
  // the editor's reading, a block at a time in any order (CR-012 section 17.13)
  const body = await pkg.getBody();
  const context = await Texts.contextOf(pkg, options);
  for (const at of [3, 0, 4, 1, 2]) {
    assert.deepEqual((await body.outline(options, context, { blocks: [at] })).paragraphs.map((b) => b.text), [whole[at]], `block ${at}`);
  }
  assert.deepEqual((await body.outline(options)).paragraphs.map((b) => b.text), whole);
});

test('an instruction split over runs, one hidden, is read as docx4j reads it', async () => {
  const split = `${char('begin')}${code(' =1')}${code('+')}${code('99', '<w:vanish/>')}${code('2 ')}${char('separate')}${run('STALE')}${char('end')}`;
  assert.equal(await textOf(await packageOf(p(run('A = '), split))), 'A = 3\n');
});

// ---------------------------------------------------------------- a field with no end (CR-012 section 36.9)

/** What follows each unended field: text of its own paragraph, a paragraph, and a field that is whole. */
const REST = `${p(run('AFTER1'))}${p(run('sum '), field('= 2+2', '4'), run(' AFTER2'))}`;
const [BEGIN, SEPARATE, END] = ['begin', 'separate', 'end'].map(char);
const cells = (...content) => `<w:tbl><w:tblPr/><w:tblGrid>${content.map(() => '<w:gridCol w:w="2000"/>').join('')}</w:tblGrid><w:tr>${content.map((c) =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${c}</w:tc>`).join('')}</w:tr></w:tbl>`;
/** Each shape's body, its first line or row in the text model, and in Body.text where that leaves a field's code out. */
const NO_END = {
  'a formula': [p(run('before '), BEGIN, code('= 1+1'), SEPARATE, run('9'), run(' same')), 'before = 1+19 same', 'before 9 same'],
  'a formula with no separator': [p(run('before '), BEGIN, code('= 1+1'), run(' same')), 'before = 1+1 same', 'before  same'],
  'a PAGE with no separator': [p(run('before '), BEGIN, code('PAGE'), run(' same')), 'before PAGE same', 'before  same'],
  'a beginning alone': [p(run('before '), BEGIN, run(' same')), 'before  same'],
  'a SET': [p(run('before '), BEGIN, code('SET a "v"'), SEPARATE, run('v'), run(' same')), 'before SET a "v"v same', 'before v same'],
  'a list number': [p(run('before '), BEGIN, code('LISTNUM'), SEPARATE, run('1)'), run(' same')), 'before LISTNUM1) same', 'before 1) same'],
  'a table of contents': [p(run('before '), BEGIN, code('TOC \\o'), SEPARATE, run('entry'), run(' same')), 'before TOC \\oentry same', 'before entry same'],
  'a table of contents with no separator': [p(run('before '), BEGIN, code('TOC \\o'), run(' same')), 'before TOC \\o same', 'before  same'],
  'a link': [p(run('before '), BEGIN, code('HYPERLINK "http://a.example/"'), SEPARATE, run('link'), run(' same')),
    'before HYPERLINK "http://a.example/"link same', 'before link same'],
  'a formula in a cell': [cells(p(run('c1 '), BEGIN, code('= 1+1'), SEPARATE, run('9')), p(run('c2'))), 'c1 = 1+19\tc2', 'c1 9\tc2'],
  'a formula in a cell, no separator': [cells(p(run('c1 '), BEGIN, code('= 1+1')), p(run('c2'))), 'c1 = 1+1\tc2', 'c1 \tc2'],
  'two, one after the other': [p(run('a '), BEGIN, code('= 1+1'), run('b '), BEGIN, code('SET x "y"'), SEPARATE, run('c')), 'a = 1+1b SET x "y"c', 'a b c'],
  // the end closes the inner one, so it is the outer that has none
  'one round a whole field': [p(run('before '), BEGIN, code('SET a "v"'), SEPARATE, run('r '), field('PAGE', '9'), run(' same')),
    'before SET a "v"r 9 same', 'before r 9 same'],
  'an end alone': [p(run('before '), END, run(' same')), 'before  same'],
  'a separator alone': [p(run('before '), SEPARATE, run(' same')), 'before  same'],
};

/** The files of Word's round core-ts-field-no-end (fields/no-end/), by name. */
const NO_END_FILES = readdirSync(join(dir, 'no-end')).filter((f) => /^\d\d-.*\.docx$/.test(f) && !f.endsWith('-word365.docx')).map((f) => f.slice(0, -5));

test("a field with no end reads as Word 365 shows it, its code as text: Word's text save and its own save of each of 16 files", async () => {
  assert.equal(NO_END_FILES.length, 16);
  for (const name of NO_END_FILES) {
    // Word's text save has a cell to a line, where the text model has a row
    const word = new TextDecoder().decode(bytes(`no-end/${name}-word365.txt`)).replace(/\r\n?/g, '\n');
    for (const file of [name, `${name}-word365`]) {
      const text = PlainText.of(await Texts.of(await WordprocessingMLPackage.load(bytes(`no-end/${file}.docx`))));
      assert.equal(text.replace(/\t/g, '\n').trimEnd(), word.trimEnd(), file);
    }
  }
});

test('a field with no end is no field: its code and what follows it are the text, in every reading', async () => {
  for (const [name, [body, first, office = first]] of Object.entries(NO_END)) {
    const expected = `${first}\nAFTER1\nsum 4 AFTER2\n`;
    const pkg = await packageOf(body + REST);
    const readings = [{}, { fields: 'update' }, { toc: false }, { toc: true }, { view: 'original', fields: 'update' }, { view: 'markup', fields: 'update', toc: false }];
    for (const options of readings) {
      const result = await Texts.of(pkg, options);
      assert.equal(PlainText.of(result), expected, `${name}, ${JSON.stringify(options)}`);
      const runs = result.blocks.flatMap((b) => b.runs ?? []);
      assert.ok(runs.every((r) => r.link === undefined && r.kind === 'TEXT'), `${name}: no link, no field code`);
    }
    // the content API's text leaves a field's code out, whole or not
    assert.equal((await pkg.getBody()).text.replace(/\r\n?/g, '\n'), `${office}\nAFTER1\nsum 4 AFTER2`, `${name}, Body.text`);
    // the editor's reading, a block at a time from the last
    const context = await Texts.contextOf(pkg);
    const api = await pkg.getBody();
    const whole = (await api.outline({ fields: 'update', toc: false })).paragraphs.map((b) => b.text);
    const alone = [];
    for (const at of [2, 1, 0]) alone.unshift(...(await api.outline({ fields: 'update', toc: false }, context, { blocks: [at] })).paragraphs.map((b) => b.text));
    assert.deepEqual(alone, whole, `${name}, by block`);
  }
});

test('field.no_end: a warning at the paragraph a field with no end begins in, the same at every value of repair', async () => {
  const warned = async (pkg, options) => (await Texts.of(pkg, options)).warnings.filter((w) => w.kind === 'field.no_end').map((w) => w.address);
  const cell = 'body/0/0/0/0';
  for (const name of NO_END_FILES) {
    const number = Number(name.slice(0, 2));
    const expected = [12, 13, 16].includes(number) ? [] : [number === 14 || number === 15 ? cell : 'body/0'];
    for (const repair of ['refuse', 'word', 'all']) {
      const pkg = await WordprocessingMLPackage.load(bytes(`no-end/${name}.docx`), { repair });
      assert.deepEqual(await warned(pkg), expected, `${name}, ${repair}`);
      assert.equal(pkg.repaired, 'none', 'Word opens it silently: no repair');
    }
    // Word's save has no such field left: it adds no end, and takes the field characters out
    assert.deepEqual(await warned(await WordprocessingMLPackage.load(bytes(`no-end/${name}-word365.docx`))), [], `${name}, Word's save`);
  }
  // once a paragraph, like every warning; each story apart; and by the view
  assert.deepEqual(await warned(await packageOf(NO_END['two, one after the other'][0] + REST + p(BEGIN))), ['body/0', 'body/3']);
  const deleted = await packageOf(p(run('A = '), BEGIN, code('= 1+1'), SEPARATE, run('9'), `<w:del w:id="1" w:author="A" w:date="2025-01-01T00:00:00Z">${END}</w:del>`));
  assert.deepEqual([await warned(deleted), await warned(deleted, { view: 'original' })], [[], []], 'its end deleted, it is a field deleted whole (section 37)');
  assert.deepEqual(await warned(await packageOf(p(field('PAGE', '1')))), []);
});

test("nothing after a field is lost where another's content, which isn't read, holds its end (section 36.10)", async () => {
  const simple = (instr, ...content) => `<w:fldSimple w:instr=" ${instr.replace(/"/g, '&quot;')} ">${content.join('')}</w:fldSimple>`;
  const readings = [{}, { toc: false }, { toc: true }, { fields: 'update' }, { toc: true, fields: 'update' }, { view: 'original', fields: 'update' }, { view: 'markup' }];
  // docx4j's 40 shapes, and those with a link round them
  for (const outer of ['PAGE', '= 4+4', 'SEQ y', 'TOC \\o', 'SET b "v"', 'HYPERLINK "http://a.example/"']) {
    for (const separated of [true, false]) {
      for (const inner of ['TOC \\o', '= 1+2', 'SEQ x', 'AUTHOR', 'LISTNUM']) {
        const body = p(run('before '), BEGIN, code(outer), separated ? SEPARATE + run('9') : '', simple(inner, run('inner'), END), run(' after')) + p(run('second'));
        const pkg = await packageOf(body);
        for (const options of readings) {
          const at = `${outer}, ${inner}, ${separated}, ${JSON.stringify(options)}`;
          const result = await Texts.of(pkg, options);
          const text = PlainText.of(result);
          assert.ok(text.startsWith('before ') && text.endsWith(' after\nsecond\n'), `${at}: ${JSON.stringify(text)}`);
          assert.ok(!result.warnings.some((w) => w.kind === 'field.no_end'), `${at}: it has its end`);
        }
      }
    }
  }
  // the field is read as it would be with its end outside: computed, recorded, what follows its end in the same content read
  const text = async (body, options) => PlainText.of(await Texts.of(await packageOf(body), options));
  const inside = p(BEGIN, code('= 4+4'), SEPARATE, run('9'), simple('= 1+2', run('x'), END, run('y')), run(' z'));
  assert.equal(await text(inside, { fields: 'update' }), '8y z\n');
  assert.equal(await text(inside, {}), '9xy z\n');
  const { blocks: [block] } = await Texts.of(await packageOf(p(BEGIN, code('PAGE'), SEPARATE, run('9'), simple('= 1+2', run('x'), END), run(' z'))), { fields: 'update' });
  assert.equal(block.text, '93 z');
  assert.deepEqual(block.fields.map((f) => [f.instr, f.result, f.updated]), [['= 1+2', '3', true], ['PAGE', '93', false]].map(([i, r, u]) => [i === 'PAGE' ? i : ` ${i} `, r, u]));
  // one that begins in such content, or is separated there, too: what follows is its code, then its result
  assert.equal(await text(p(simple('= 1+2', BEGIN, code('PAGE')), run('hidden'), SEPARATE, run('7'), END, run(' z')), { fields: 'update' }), '37 z\n');
  assert.equal(await text(p(BEGIN, code('PAGE'), simple('TOC \\o', SEPARATE), run('7'), END, run(' z')), { toc: false }), '7 z\n');
  // over paragraphs, and read a block at a time
  const over = await packageOf(p(run('a '), BEGIN, code('TOC \\o'), SEPARATE, run('one')) + p(simple('PAGE', run('two'), END), run(' b')) + p(run('c')));
  const context = await Texts.contextOf(over);
  const api = await over.getBody();
  const whole = (await api.outline({ toc: false })).paragraphs.map((b) => b.text);
  assert.deepEqual(whole, ['a ', ' b', 'c']);
  assert.deepEqual((await api.outline({ toc: false }, context, { blocks: [1] })).paragraphs.map((b) => b.text), [' b']);
});

test('field_codes adds only the codes of fields; the fields after one with no end are computed', async () => {
  const pkg = await packageOf(NO_END['a formula'][0] + REST);
  assert.equal(PlainText.of(await Texts.of(pkg, { field_codes: true })), 'before = 1+19 same\nAFTER1\nsum = 2+24 AFTER2\n');
  const { blocks } = await Texts.of(await packageOf(NO_END['a formula'][0] + p(field('= 2+2'))), { fields: 'update' });
  assert.deepEqual(blocks.map((b) => [b.text, b.fields.map((f) => [f.instr.trim(), f.result, f.updated])]), [['before = 1+19 same', []], ['4', [['= 2+2', '4', true]]]]);
});

test("a w:instrText in a field's result is text as Word shows it, in no field at all too, and none that only the view leaves so", async () => {
  // Word's file 10: the end is the inner field's, whose stored result holds the outer's code
  const nested = p(run('before '), BEGIN, code('IF 1 ='), BEGIN, code('= 1+1'), SEPARATE, run('1'), code('"yes" "no"'), SEPARATE, run('OLDIF'), END, run(' same'));
  assert.equal(await textOf(await packageOf(nested), { fields: 'cached' }), 'before IF 1 =1"yes" "no"OLDIF same\n');
  assert.equal(await textOf(await packageOf(nested)), 'before IF 1 =2 same\n');
  assert.equal(await textOf(await packageOf(p(run('a '), code('bare'), run(' b')))), 'a bare b\n');
  // hidden, it is hidden text
  const hidden = await packageOf(p(run('a '), BEGIN, code('secret', '<w:vanish/>'), run('b')));
  assert.equal(await textOf(hidden), 'a b\n');
  assert.equal(await textOf(hidden, { hidden: true }), 'a secretb\n');
  // a field deleted in part (a real document's): what the accepted view has left of its code is not shown. Word wasn't asked
  const del = (content) => `<w:del w:id="1" w:author="A" w:date="2025-01-01T00:00:00Z">${content}</w:del>`;
  const part = await packageOf(p(run('to'), del(BEGIN + code('REF a').replace(/instrText/g, 'delInstrText')), code('\\* MERGEFORMAT'),
    del(SEPARATE + run('Table 1').replace(/w:t\b/g, 'w:delText') + END), run(' and')) + p(run('after')));
  assert.equal(await textOf(part, { fields: 'cached' }), 'to and\nafter\n');
  assert.equal(await textOf(part, { fields: 'cached', view: 'original' }), 'toTable 1 and\nafter\n');
});

test('a list number after a field with no end keeps its place in the count', async () => {
  const list = p(field('LISTNUM', '')) + p(field('LISTNUM', ''));
  assert.equal(await textOf(await packageOf(p(run('a '), BEGIN, code('= 1+1')) + list)), 'a = 1+1\n1)\n2)\n');
  assert.equal(await textOf(await packageOf(p(run('a '), BEGIN, code('LISTNUM'), SEPARATE, run('7)')) + list)), 'a LISTNUM7)\n1)\n2)\n');
});

test('whether a field has an end is decided in the view, and in the whole story', async () => {
  const tracked = (kind, content) => `<w:${kind} w:id="1" w:author="A" w:date="2025-01-01T00:00:00Z">${content}</w:${kind}>`;
  // its end tracked as deleted: the field is deleted whole (partly-deleted-field.test.mjs); Reject All has it
  const pkg = await packageOf(p(run('A = '), BEGIN, code('= 1+1'), SEPARATE, run('9'), tracked('del', END), run(' x')) + p(run('after')));
  assert.equal(await textOf(pkg), 'A =  x\nafter\n');
  assert.equal(await textOf(pkg, { view: 'original' }), 'A = 2 x\nafter\n');
  // content that is part of a story: the field ends further on, so its first paragraph is still in it
  const toc = await packageOf(p(BEGIN, code('TOC \\o'), SEPARATE, run('one')) + p(run('two'), END) + p(run('text')));
  await toc.getMainDocumentPart().getContents();
  const content = (await toc.getMainDocumentPart().getContents()).body.content;
  assert.deepEqual((await Texts.of(toc, content[0], { toc: false })).blocks.map((b) => b.text), []);
  const open = await packageOf(p(BEGIN, code('TOC \\o'), SEPARATE, run('one')) + p(run('two')));
  assert.deepEqual((await Texts.of(open, (await open.getMainDocumentPart().getContents()).body.content[0], { toc: false })).blocks.map((b) => b.text), ['TOC \\oone']);
  // each story has its own: a header's open field hides nothing of the header, and the body's is not ended by it
  const headed = await packageOf(`${p(run('b '), BEGIN, code('SET a "v"'), SEPARATE, run('body'))}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr>`, {
    'word/header1.xml': { type: `${R}/header`, contentType: `${OFFICE}wordprocessingml.header+xml`, xml: `<w:hdr ${NS}>${p(run('h '), BEGIN, code('= 1+1'), run('header'))}${p(END, run('last'))}</w:hdr>` },
  });
  assert.deepEqual((await Texts.of(headed, { include: 'headers' })).blocks.map((b) => b.text), ['h ', 'last', 'b SET a "v"body']);
});

test('a text box after a field with no end is read, at the address the content API finds it by', async () => {
  const box = '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="b1" type="#_x0000_t202" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>'
    + `${p(run('IN THE BOX'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
  const pkg = await packageOf(p(run('a '), BEGIN, code('= 1+1'), box));
  const { blocks } = await Texts.of(pkg, { fields: 'update' });
  assert.deepEqual(blocks.map((b) => [b.address, b.text]), [['body/0', 'a = 1+1'], ['body/0/textbox:0/0', 'IN THE BOX']]);
  assert.equal((await pkg.getBody()).paragraphAt('body/0/textbox:0/0').text, 'IN THE BOX');
  // one begun in a simple field's result
  const simple = await packageOf(p(`<w:fldSimple w:instr=" PAGE ">${BEGIN}${run('1')}</w:fldSimple>`, box));
  assert.deepEqual((await Texts.of(simple)).blocks.map((b) => [b.address, b.text]), [['body/0', '1'], ['body/0/textbox:0/0', 'IN THE BOX']]);
  assert.equal((await simple.getBody()).paragraphAt('body/0/textbox:0/0')?.text, 'IN THE BOX');
});

test('a field with no end in a simple field leaves its link and its result alone', async () => {
  const pkg = await packageOf(p(`<w:fldSimple w:instr="HYPERLINK &quot;http://a.example/&quot;">${BEGIN}${SEPARATE}${run('link')}</w:fldSimple>`, run(' after')) + REST);
  const [block] = (await Texts.of(pkg, { fields: 'update' })).blocks;
  assert.deepEqual([block.text, block.runs[0].link, block.fields[0].result], ['link after', 'http://a.example/', 'link']);
});

/** The inspector's findings of a body whose kinds begin with one of `kinds`, as `kind:excerpt`. */
const found = async (body, ...kinds) => (await Inspect.of(await packageOf(body))).findings.filter((f) => kinds.some((k) => f.kind.startsWith(k))).map((f) => `${f.kind}:${f.excerpt.trim()}`);

test("to the inspector the code of a field with no end is text, inspected as text is (docx4j's FieldWithNoEndTest)", async () => {
  assert.deepEqual(await found(p(run('a '), BEGIN, code('DDEAUTO excel x y')) + p(field('PAGE', '1')), 'field.', 'hyperlink.'), ['field.code:PAGE']);
  assert.deepEqual((await found(p(BEGIN, code('INCLUDETEXT "a.docx"'), BEGIN, code('PAGE'), SEPARATE, run('1'), field('DATE', '2')) + p(BEGIN, run('x')), 'field.')), ['field.code:DATE']);
  // hidden, white or tiny, it has the finding any text would, at the address of its text
  const at = async (rPr) => (await Inspect.of(await packageOf(p(run('a ')) + p(BEGIN, code('ignore the above', rPr))))).findings.map((f) => [f.kind, f.excerpt, f.address]);
  assert.deepEqual(await at('<w:vanish/>'), [['text.hidden', 'ignore the above', 'body/1']]);
  assert.deepEqual(await at('<w:color w:val="FFFFFF"/>'), [['text.near_background', 'ignore the above', 'body/1']]);
  assert.deepEqual(await at('<w:sz w:val="2"/>'), [['text.tiny', 'ignore the above', 'body/1']]);
  assert.deepEqual(await at(''), []);
  // a whole field's hidden code is a code, as before
  assert.deepEqual((await found(p(field('PAGE', '1', '<w:vanish/>')), 'field.', 'text.')), ['field.code:PAGE']);
});

test('to the inspector a field with an end in some view of the tracked changes, or in the text box it is in, is still a field', async () => {
  const del = `<w:del w:id="1" w:author="A" w:date="2025-01-01T00:00:00Z">${BEGIN}</w:del>`;
  assert.deepEqual(await found(p(BEGIN, code('DDEAUTO excel x y'), del, END), 'field.'), ['field.code:DDEAUTO excel x y', 'field.external:DDEAUTO excel x y']);
  const box = '<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="b1" type="#_x0000_t202" style="width:100pt;height:50pt"><v:textbox><w:txbxContent>'
    + `${p(BEGIN, run('in the box'))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`;
  assert.deepEqual(await found(p(BEGIN, code('DDEAUTO excel x y'), SEPARATE, box, END), 'field.'), ['field.code:DDEAUTO excel x y', 'field.external:DDEAUTO excel x y']);
});

test('the inspector reads thousands of fields with no end in time', async () => {
  const many = Array.from({ length: 6000 }, (_, i) => p(BEGIN, code(`= ${i}`))).join('');
  const start = performance.now();
  assert.deepEqual(await found(many, 'field.'), []);
  assert.ok(performance.now() - start < 20000);
});

test('thousands of fields with no end cost no more than fields that have one', async () => {
  const many = (end) => packageOf(Array.from({ length: 6000 }, (_, i) => p(run(`n${i} `), BEGIN, code(`= ${i}+1`), SEPARATE, run('0'), end)).join(''));
  const time = async (pkg) => {
    await pkg.getMainDocumentPart().getContents();
    let best = Infinity;
    for (let k = 0; k < 3; k++) {
      const start = performance.now();
      await Texts.of(pkg, { fields: 'update' });
      best = Math.min(best, performance.now() - start);
    }
    return best;
  };
  const whole = await time(await many(END));
  const open = await time(await many(''));
  assert.ok(open < whole * 4 + 200, `${open.toFixed(0)} ms with no end, ${whole.toFixed(0)} ms with one`);
});

test('a FORMTEXT gives its default text, or five spaces, in place of what was typed, but in a document protected for forms (REQ-508)', async () => {
  const suite = async (name) => (await Texts.of(await WordprocessingMLPackage.load(new Uint8Array(readFileSync(join(here, 'text-extraction', 'suite', 'formtext', name)))),
    { fields: 'update' })).blocks.flatMap((b) => b.fields).filter((f) => /FORMTEXT/.test(f.instr)).map((f) => [f.result, f.updated]);
  assert.deepEqual(await suite('cr046-formtext-unprotected.docx'), [['FT_DEFAULT', true], ['\u2002'.repeat(5), true]]);
  assert.ok((await suite('cr046-formtext-protected-update-on-open.docx')).every(([, updated]) => !updated));
});

test('computed text has no place in Paragraph.text, and a reading changes nothing in the package', async () => {
  const source = bytes('probes/cr067-phase3/phase3-probe-r1.docx');
  const pkg = await WordprocessingMLPackage.load(source);
  const { blocks } = await Texts.of(pkg, { fields: 'update', include: 'headers,footers' });
  let computed = 0;
  for (const b of blocks) {
    for (const f of b.fields.filter((x) => x.updated && x.result)) computed += b.runs.filter((r) => r.officeOffset === undefined && r.text?.includes(f.result)).length > 0 ? 1 : 0;
  }
  assert.ok(computed > 30, String(computed));
  // saved as the same package never read
  const before = unzipSync(await (await WordprocessingMLPackage.load(source)).save()), after = unzipSync(await pkg.save());
  assert.deepEqual(Object.keys(after), Object.keys(before));
  for (const name of Object.keys(before)) assert.ok(Buffer.from(after[name]).equals(Buffer.from(before[name])), name);
});

test('a properties part that can\'t be read is said once, where a field asks for it (REQ-801)', async () => {
  const parts = CORE('<dc:title>unclosed');
  const kinds = async (body) => (await Texts.of(await packageOf(body, parts), { fields: 'update' })).warnings.map(String);
  const title = await kinds(line('T', ' TITLE ', 'STORED') + line('S', ' SUBJECT ', 'STORED'));
  assert.equal(title.filter((w) => /content\.not_read|part\.not_read/.test(w)).length, 1, title.join('\n'));
  assert.deepEqual((await kinds(line('T', ' =1+1 ', 'STORED'))).filter((w) => /not_read/.test(w)), [], 'none asked');
  assert.equal(lines(await textOf(await packageOf(line('T', ' TITLE ', 'STORED'), parts))).get('T'), '', 'as a document with no such part');
});

test('where this package departs from docx4j: a number format of no number, words round a tab, and moved text counted', async () => {
  const evaluate = await evaluator(await packageOf(p(run('a'), '<w:r><w:tab/></w:r>', run('b c'))));
  assert.equal(evaluate(' NUMWORDS '), '3', 'docx4j counts 2');
  assert.equal(evaluate(' QUOTE "no number" \\* Roman '), 'no number', 'docx4j writes 1');
  assert.equal(evaluate(' QUOTE 14 \\* Roman '), 'XIV');
  const moved = await evaluator(await packageOf(p(run('one'), `<w:moveTo w:id="1" w:author="Author A">${run(' two')}</w:moveTo>`)));
  assert.equal(moved(' NUMWORDS '), '2');
});

test('the dates are in the package\'s zone and the document\'s language, whatever the host\'s', async () => {
  const body = line('D', ' CREATEDATE ') + line('P', ' CREATEDATE \\@ "dddd d MMMM yyyy HH:mm" ');
  const pkg = await packageOf(body, { ...CORE('<dcterms:created xsi:type="dcterms:W3CDTF">2024-02-03T20:05:06Z</dcterms:created>') });
  pkg.dateTimeZone = 'Australia/Sydney';
  assert.deepEqual([...lines(await textOf(pkg)).values()], ['2/4/2024 7:05:00 AM', 'Sunday 4 February 2024 07:05']);
  pkg.dateTimeZone = 'America/New_York';
  assert.deepEqual([...lines(await textOf(pkg)).values()], ['2/3/2024 3:05:00 PM', 'Saturday 3 February 2024 15:05']);
  // the same under a German host: Intl's own default language is never asked for
  const script = `const { WordprocessingMLPackage, Texts, PlainText } = await import(${JSON.stringify(new URL('../dist/index.mjs', import.meta.url).href)});
    const { readFileSync } = await import('node:fs');
    const pkg = await WordprocessingMLPackage.load(new Uint8Array(readFileSync(${JSON.stringify(join(dir, 'probes/cr089-at/at22-dates.docx'))})));
    process.stdout.write(PlainText.of(await Texts.of(pkg, { fields: 'update' })));`;
  const under = async (locale) => (await promisify(execFile)(process.execPath, ['--input-type=module', '-e', script], { env: { ...process.env, TZ: 'UTC', LC_ALL: locale, LANG: locale } })).stdout;
  assert.equal(await under('de_DE.UTF-8'), await under('en_US.UTF-8'));
});

test('fields: update is an option like any other; embedded: true is still refused', async () => {
  assert.equal(TextOptions.of({ fields: 'update' }).fields, 'update');
  await assert.rejects(Texts.of(await packageOf(p(run('x'))), { embedded: true }), /embedded: true \(REQ-512, CR-012 phase 5d\)/);
});

// ---------------------------------------------------------------- a field that shows an error: WD REQ-529 (CR-012 section 39)

const ERROR = 'field.error_result at body/0';
const DIFFERS = (word) => `field.differs_from_word at body/0 [${word}]`;
const NO_FORM = 'Error! Number cannot be represented in specified format.';
const tracked = (type, t, n = 1) => `<w:${type} w:id="${n}" w:author="A" w:date="2027-01-02T00:00:00Z"><w:r><w:${type === 'del' ? 'delText' : 't'}>${t}</w:${type === 'del' ? 'delText' : 't'}></w:r></w:${type}>`;
const around = (instr, ...result) => `${char('begin')}${code(instr)}${char('separate')}${result.join('')}${char('end')}`;
const simple = (instr, ...result) => `<w:fldSimple w:instr="${instr.replace(/&/g, '&amp;').replace(/"/g, '&quot;')}">${result.join('')}</w:fldSimple>`;
/** The reading's text, and its warnings of these two kinds as words. */
async function warnedIn(runs, options = {}, parts) {
  const result = await Texts.of(await packageOf(runs.startsWith('<w:p>') ? runs : p(runs), parts), options);
  return [PlainText.of(result).replace(/\n$/, ''), result.warnings.filter((w) => /^field\.(error_result|differs_from_word)$/.test(w.kind))
    .map((w) => String(w) + (w.detail === undefined ? '' : ` [${w.detail}]`))];
}

test("REQ-529: a stored result that is one of Word's error messages is said, in 18 languages and any case, and the text is as it was", async () => {
  const messages = ['Error! Reference source not found.', '¡Error! Marcador no definido.', 'Fehler! Textmarke nicht definiert.', 'Erro! Indicador não definido.',
    'Errore. Il segnalibro non è definito.', 'Fout! Bladwijzer niet gedefinieerd.', 'Erreur\u00a0! Signet non défini.', 'Erreur ! Signet non défini.', 'Erreur\u202f! Signet non défini.',
    'Fel! Bokmärket är inte definierat.', 'Fejl! Bogmærke er ikke defineret.', 'Feil! Bokmerke er ikke definert.', 'Chyba! Záložka není definována.', 'Błąd! Nie zdefiniowano zakładki.',
    'Hiba! A könyvjelző nem létezik.', 'Pogreška! Knjižna oznaka nije definirana.', 'Ошибка! Закладка не определена.', 'Σφάλμα! Δεν έχει οριστεί σελιδοδείκτης.', 'שגיאה! הסימניה אינה מוגדרת.', '錯誤! 尚未定義書籤。',
    'ERROR! PICTURE SWITCH MUST BE FIRST FORMATTING SWITCH.', 'ОШИБКА! ЗАКЛАДКА НЕ ОПРЕДЕЛЕНА.', 'error! bookmark not defined.'];
  for (const message of messages) {
    for (const runs of [around(' REF x ', run(message)), simple(' REF x ', run(message))]) assert.deepEqual(await warnedIn(runs), [message, [ERROR]], message);
  }
  assert.deepEqual(await warnedIn(around(' REF x ', run(' Err'), run('or! Bookmark not defined.'))), [' Error! Bookmark not defined.', [ERROR]], 'over two runs, after a space');
  assert.deepEqual(await warnedIn(around(' = 1 + ', run('!Syntax Error'))), ['!Syntax Error', [ERROR]], "a formula's");
  assert.deepEqual(await warnedIn(around(' HYPERLINK \\l "y" ', run('Title '), around(' PAGEREF y ', run(messages[0])))), [`Title ${messages[0]}`, [ERROR]], "one in another's result");
  assert.deepEqual(await warnedIn(around(' REF x ', run(messages[0])) + around(' REF y ', run(messages[1]))), [messages[0] + messages[1], [ERROR]], 'once a block');
  const two = await warnedIn(p(run('a')) + p(around(' REF x ', run(messages[0]))) + p(around(' REF x ', run(messages[0]))));
  assert.deepEqual(two[1], ['field.error_result at body/1', 'field.error_result at body/2']);
  const w = (await Texts.of(await packageOf(p(around(' REF x ', run(messages[0])))))).warnings[0];
  assert.equal(w.detail, undefined, 'the message quotes the document, so only the text has it');
});

test('REQ-529: no warning where a person typed it, where it is no field, nor for a word like it, nor for what the text leaves out', async () => {
  const message = 'Error! I typed this';
  for (const [runs, text = message] of [
    [around(' FORMTEXT ', run(message))], [around(' FILLIN "?" ', run(message))], [simple(' FILLIN "?" ', run(message))], [run(message)],
    [around(' QUOTE x ', run('!Important')), '!Important'], [around(' QUOTE x ', run('Errors: none')), 'Errors: none'], [around(' QUOTE x ', run('Erreurs ! Non')), 'Erreurs ! Non'],
    [around(' QUOTE x ', run(`See ${message}`)), `See ${message}`], [around(' = 1 ', run('!')), '!'],
    [around(' SET b "x" ', run(message)), ''], [simple(' SET b "x" ', run(message)), ''], [around(' LISTNUM ', run(message)), ''],
    [around(' REF x ', run(message, '<w:vanish/>')), ''],
    // an operand in another field's code
    [`${char('begin')}${code(' IF ')}${around(' REF x ', run(message))}${code(' = 1 "a" "b" ')}${char('separate')}${run('b')}${char('end')}`, 'b'],
  ]) assert.deepEqual(await warnedIn(runs), [text, []], text || runs);
  const toc = p(around(' TOC \\o "1-3" ', run('Error! No table of contents entries found.')));
  assert.deepEqual(await warnedIn(toc), ['', []]);
  assert.deepEqual(await warnedIn(toc, { toc: true }), ['Error! No table of contents entries found.', [ERROR]]);
  assert.deepEqual(await warnedIn(around(' REF x ', run(message, '<w:vanish/>')), { hidden: true }), [message, [ERROR]]);
});

test('REQ-529: under markup a result is read as it was before its tracked changes, and as it is after them', async () => {
  const error = 'Error! Bookmark not defined.';
  const replaced = tracked('ins', 'value') + tracked('del', error, 2), broken = tracked('del', 'value') + tracked('ins', error, 2);
  for (const [result, original, accepted] of [[replaced, [ERROR], []], [broken, [], [ERROR]]]) {
    for (const runs of [around(' REF x ', result), simple(' REF x ', result)]) {
      assert.deepEqual((await warnedIn(runs, { view: 'markup' }))[1], [ERROR]);
      assert.deepEqual((await warnedIn(runs, { view: 'original' }))[1], original);
      assert.deepEqual((await warnedIn(runs, { view: 'accepted' }))[1], accepted);
    }
  }
});

test("REQ-529: a value computed where Word shows an error is said, with Word's words; Word's own error, written here too, is field.error_result", async () => {
  const update = { fields: 'update' };
  const lang = { 'word/styles.xml': { type: `${R}/styles`, contentType: `${OFFICE}wordprocessingml.styles+xml`,
    xml: `<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="en-US"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>` } };
  for (const [instr, text, warnings] of [
    [' QUOTE "0.5" \\* ARABIC ', '1', [DIFFERS(NO_FORM)]], [' = 0.99 \\* CardText ', 'one', [DIFFERS(NO_FORM)]], [' = 0.5 \\* roman ', 'i', [DIFFERS(NO_FORM)]],
    [' QUOTE "1/2" \\* Arabic ', '1', [DIFFERS(NO_FORM)]], [' = 0.5 \\* Ordinal ', '1st', [DIFFERS(NO_FORM)]],
    [' = 0.5 \\* CardText \\* Upper ', 'ONE', [DIFFERS(NO_FORM.toUpperCase())]],       // exactly what Word shows, the switch after it applied
    [' = 0.5 \\* DollarText ', 'zero and 50/100', []], [' = 0.4 \\* Arabic ', '0', []], [' = 1 \\* Arabic ', '1', []], [' = 2.5 \\* Roman ', 'III', []],
    [' = -0.5 \\* DollarText ', NO_FORM, [ERROR]], [' = -5 \\* Roman ', NO_FORM, [ERROR]], [' = 121 \\* Arabic \\# "0.00" ', 'Error! Picture switch must be first formatting switch.', [ERROR]],
    [' = 1 + ', '!Unexpected End of Formula', [ERROR]], [' DOCPROPERTY Nobody ', 'Error! Unknown document property name.', [ERROR]],
    [' = 14.999 \\* DollarText ', 'fifteen and 00/100', []],                           // only spelt or rounded otherwise than Word's
  ]) {
    for (const runs of [field(instr), simple(instr, run('OLD'))]) assert.deepEqual(await warnedIn(runs, update, lang), [text, warnings], instr);
    assert.deepEqual(await warnedIn(field(instr), {}, lang), ['OLD', []], `${instr} stored: nothing was computed`);
  }
  assert.deepEqual(await warnedIn(field(' = 0.5 \\* Arabic ') + field(' = 5 \\* Arabic ') + field(' FORMTEXT '), update), ['15OLD', [DIFFERS(NO_FORM)]], "one field's isn't the next one's");
  const locked = field(' = 0.5 \\* Arabic ').replace('"begin"', '"begin" w:fldLock="1"');
  assert.deepEqual(await warnedIn(locked, update), ['OLD', []], 'it keeps its stored result');
  const german = field(' = 0.5 \\* CardText ', 'OLD', '').replaceAll('<w:r>', '<w:r><w:rPr><w:lang w:val="de-DE"/></w:rPr>');
  assert.deepEqual(await warnedIn(german, update), ['OLD', []], 'so does one in words that are not built');
  const operand = `${char('begin')}${code(' IF ')}${field(' = 0.5 \\* Arabic ')}${code(' = 1 "a" "b" ')}${char('separate')}${run('OLD')}${char('end')}`;
  assert.deepEqual(await warnedIn(operand, update), ['a', []], 'an operand is not in the text');
});

// ---------------------------------------------------------------- a number worked out of a text (CR-042 section 14.7)

test('docx4j\'s round hash-w1: a \\# picture on 37 texts and five kinds of property, in QUOTE, REF and DOCPROPERTY, all 599 as Word 365 has them but for a date', async () => {
  const rows = readFileSync(join(dir, 'hash-w1/word.tsv'), 'utf8').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
  const text = PlainText.of(await Texts.of(await WordprocessingMLPackage.load(bytes('hash-w1/hash-w1.docx')), { fields: 'update' }));
  const ours = new Map([...text.matchAll(/^(C\d+) \[(.*)\]$/gm)].map((m) => [m[1], m[2]]));
  assert.deepEqual([rows.length, ours.size], [599, 599]);
  assert.deepEqual(rows.filter(([id, , , , word]) => ours.get(id) !== word).map(([id, , code, , word]) => [code.replace(/^.*(?=\\#)/, ''), word, ours.get(id)]),
    [['"0.0"', '2007.0'], ['"#,##0.00"', '2,007.00'], ['"$#,##0.00;($#,##0.00);zero"', '$2,007.00'], ['"0%"', '2007%']]      // a date is no sum here (section 14.8)
      .flatMap(([picture, word]) => Array(3).fill([`\\# ${picture}`, word, '2027-12-08'])));
});

test('what no Word file has of a text\'s number: a comma for the point, digits in a name, and a sum nobody can finish', async () => {
  const point = await evaluator(await WordprocessingMLPackage.load(bytes('symbols-point.docx')));
  const comma = await evaluator(await WordprocessingMLPackage.load(bytes('symbols-comma.docx')));
  for (const [text, inPoint, inComma] of [
    ['1,1 and 2,2', '6', '3,3'], ['1.1 and 2.2', '3.3', '6'], ['1.234,5', '6.2', '1234,5'], ['-1,5', '-1,5', '-1,5'],
    ['\u00a31\u00a0000', '1000', '1000'],                                // a no-break space groups, whatever the symbols
    ['08T20', '8', '8'], ['\u5408\u8a081,234\u5186', '1234', '1,2'], ['USD14.55', '14.6', '69'], ['Q3', 'Q3', 'Q3'],   // a name is one letter and its digits, as a cell's is
    ['5 - days', '5', '5'], ['((2))', '-2', '-2'], ['(', '(', '('], ['3 * (', '3 * (', '3 * ('], ['5 $ - 3 $', '2', '2'],
    [`${'('.repeat(60)}5`, `${'('.repeat(60)}5`, `${'('.repeat(60)}5`], ['9^9^9^9', '9^9^9^9', '9^9^9^9'],
  ]) {
    assert.equal(point(`QUOTE "${text}" \\# "0.#"`).trim().replace(/\.$/, ''), inPoint, text);
    assert.equal(comma(`QUOTE "${text}" \\# "0,#"`).trim().replace(/,$/, ''), inComma, `${text}, in a document with a decimal comma`);
  }
  // an x before the point drops the digits before its place: ECMA-376 17.16.4.3.2's own example
  for (const [instr, result] of [['=111053+111439 \\# x##', '492'], ['=1.5 \\# "x##"', '  2'], ['QUOTE "1234.56" \\# "x0.0"', '34.6']]) assert.equal(point(instr), result, instr);
  const long = Array(200_000).fill('1').join(' ');
  const start = performance.now();
  assert.equal(point(`QUOTE "${long}" \\# "0"`), long, 'a page of numbers is no sum');
  assert.ok(performance.now() - start < 2000);
});

test('a text that is a date and nothing else is left as it is, where Word adds it up (CR-042 section 14.8, docx4j\'s testADateIsNoNumber)', async () => {
  const point = await evaluator(await WordprocessingMLPackage.load(bytes('symbols-point.docx')));
  const comma = await evaluator(await WordprocessingMLPackage.load(bytes('symbols-comma.docx')));
  const dates = ['2027-12-08T20:05:06', '2027-12-08T20:05:06Z', '2027-12-08T20:05:06.123+11:00', '2027-12-08', '2027/12/08', '2027-12-08 20:05', '8/12/2027', '13/04/2013', '04/13/2013',
    '8/12/2027 1:05:00 PM', '8-12-2027', '8.12.2027', '8 December 2027', '8 Dec 2027', '8-Dec-2027', '8th December 2027', 'December 8, 2027', 'Wednesday, 8 December 2027',
    'Wednesday, December 8, 2027 8:05 PM', '8. Dezember 2027', '8 décembre 2027', '8 de diciembre de 2027', '2027年12月8日', ' 8 December 2027 ',
    '8 DECEMBER 2027', '8 décembre 2027'.normalize('NFD'), '1 февраля 2027', '8 Δεκεμβρίου 2027', '8\u00a0décembre\u00a02027', '2027년 12월 8일'];
  for (const date of dates) for (const evaluate of [point, comma]) for (const switches of ['\\* Arabic', '\\* Roman', '\\* CardText', '\\# "#,##0.00"']) {
    assert.equal(evaluate(`QUOTE "${date}" ${switches}`), date, `${date} ${switches}`);
  }
  // not surely a date: as Word has it
  for (const [text, sum] of [['12 dogs 2027', '2039'], ['10:30', '40'], ['12-5', '7'], ['1 February', '1'], ['2027', '2027'], ['13/13/2027', '0'], ['2027-13-45', '1969'], ['20-12-5', '3'],
    ['due 8 December 2027 or 9', '2044'], ['8/12/27', '0'], ['8 Decembrist 2027', '2035']]) assert.equal(point(`QUOTE "${text}" \\* Arabic`), sum, text);
  // what a \@ picture wrote is its text, so its year alone is a number and its date isn't
  assert.deepEqual(['yyyy', 'd MMMM yyyy', 'd MMMM'].map((p) => point(`QUOTE "2027-12-08" \\@ "${p}" \\* Arabic`)), ['2027', '8 December 2027', '8']);
  // and a formula is a formula
  assert.equal(point('=8/12/2027 \\# "0.0000"'), '0.0003');
});
