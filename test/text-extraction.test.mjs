// CR-012 phases 0, 2 and 3: the text extraction specification's conformance suite (D8 a), its agreement
// test (D8 b) and the understood set (REQ-306), and this package's text model held to them.
//
// test/text-extraction/suite/ is docx4j's docx4j-core-tests text-extraction/ directory, copied
// unedited by scripts/copy-text-extraction-suite.mjs at the commit manifest.json names; the runner
// (text-extraction/conformance.mjs) mirrors docx4j's ExtractionConformance, and the tests below
// mirror its ExtractionConformanceTest's checks of the protocol, which use built tables and engines.
// Phase 2 installs the engine (text-extraction/adapter.mjs, docx4j's TextsAdapter): the rows whose
// statements it claims run, and the others stay pending with their phase. Phase 3 adds Markdown (format md).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, relative, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  WordprocessingMLPackage, UNDERSTOOD_NAMESPACES, TRAVERSAL_NAMESPACES,
} from '../dist/index.mjs';
import {
  table, normalize, count, verify, verifyGolden, verifyWordSave, imageDestinations, run, INSPECTION_TABLE, INSPECTION_STATUS,
  INSPECTION_LIMITATIONS, HTML_READER_ABSENT, HTML_READER_PRESENT,
} from './text-extraction/conformance.mjs';
import { agreement, agreementFixtures, REFUSED } from './text-extraction/agreement.mjs';
import { textsAdapter, agreementEngine, IMPLEMENTED } from './text-extraction/adapter.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const root = dirname(here);
const base = join(here, 'text-extraction');
const phase0 = join(base, 'suite', 'phase0');
/** docx4j CR-069's suite (`dpp/README.md`), beside phase0. */
const dpp = join(base, 'suite', 'dpp');
const manifest = JSON.parse(readFileSync(join(base, 'manifest.json'), 'utf8'));

/** The Texts adapter (docx4j TextsAdapter), CR-012 phase 2. */
const ENGINE = textsAdapter();

const scratch = (name) => mkdtempSync(join(tmpdir(), `${name}-`));
const sha1 = (file) => createHash('sha1').update(readFileSync(file)).digest('hex');
function filesUnder(dir) {
  const out = [];
  const walk = (d) => {
    for (const e of readdirSync(d, { withFileTypes: true })) {
      if (e.isDirectory()) walk(join(d, e.name));
      else out.push(relative(root, join(d, e.name)).split(sep).join('/'));
    }
  };
  walk(dir);
  return out;
}

// ---------------------------------------------------------------- the copy

test('the suite is docx4j\'s, unedited: every file as manifest.json records it, and nothing more', () => {
  assert.match(manifest.docx4j.commit, /^[0-9a-f]{40}$/);
  for (const f of manifest.files) assert.equal(sha1(join(root, f.path)), f.sha1, `${f.path} (docx4j ${f.docx4j})`);
  const listed = new Set(manifest.files.map((f) => f.path));
  for (const dir of ['suite', 'revisions']) {
    for (const file of filesUnder(join(base, dir))) assert.ok(listed.has(file), `${file} is not docx4j's: recopy, never edit`);
  }
});

test('the suite\'s case statements and README rows match WD Appendix A and the approved additions', () => {
  // docx4j ExtractionConformanceTest.requirementsAndReadmeMatchAppendixA
  const support = join(base, 'suite', 'support');
  const appendix = table(join(support, 'appendix-a-statements.tsv'));
  const generated = table(join(phase0, 'case-statements.tsv'));
  assert.equal(appendix.length, 52);
  const additions = table(join(support, 'additional-case-statements.tsv'));
  // 53-54 (WD 0.5), 55-57 (extraction-probe-structure.docx), 58-67 (extraction-probe-inspect.docx, CR-050), 68-74 (the
  // same fixture, the text a picture draws, CR-050 phase 3), 75-82 (the same fixture, an integer attribute beyond Word's
  // storage width, CR-066 phase 4), 83-85 (extraction-probe-opaque.docx: two embedded PDFs and a picture whose only text
  // is drawn, docx4j 17.3.6)
  assert.equal(additions.length, 33);
  appendix.push(...additions);
  assert.equal(generated.length, 85);
  const readme = readFileSync(join(phase0, 'README.md'), 'utf8');
  appendix.forEach((row, i) => {
    assert.equal(generated[i].case, row.case);
    assert.equal(generated[i].statements, row.statements);
    const section = readme.split(`### Case ${i + 1}:`)[1].split('### Case ')[0];
    for (const line of section.split('\n')) {
      if (line.startsWith('| `')) assert.ok(line.endsWith(`| ${row.statements} |`), line);
    }
  });
});

// ---------------------------------------------------------------- the protocol

test('REQ-1201: normalisation keeps the characters that matter', () => {
  assert.equal(normalize('{++ $MTH32\\_A$ ++}'), 'MTH32A');
  assert.equal(normalize('ZW48_SP​LIT'), 'ZW48SP​LIT');
  assert.equal(normalize('TAG48_MARK\u{E0041}\u{E0042}'), 'TAG48MARK\u{E0041}\u{E0042}');
  assert.notEqual(normalize('a­b'), normalize('ab'));
  assert.notEqual(normalize('a‑b'), normalize('ab'));
  assert.equal(count('MTH32\\_A', 'MTH32_A'), 1);
  // Java's \s is the ASCII six and \p{Z} the separators: U+FEFF (JavaScript's \s) is kept
  assert.equal(normalize('A B C\u000bD﻿E'), 'ABCD﻿E');
  // a marker inside a longer marker of the suite is not counted
  assert.equal(count('FLD19_RESULT_TWO FLD19_RESULT', 'FLD19_RESULT', ['FLD19_RESULT_TWO']), 1);
});

test('a marking must be right before normalisation', () => {
  verify('{-- TC10_MOVED --}{++ TC10_MOVED ++}', 'TC10_MOVED', 'del+ins', 'move');
  assert.throws(() => verify('{-- TC9_NEW --}', 'TC9_NEW', 'ins', 'wrong marking'), /marking ins/);
});

test('the golden reader normalises as REQ-1201 says and finds a change', () => {
  const dir = scratch('golden');
  const golden = join(dir, 'example.accepted.txt');
  writeFileSync(golden, 'A_B\n');
  verifyGolden(golden, 'A\\_B');
  assert.throws(() => verifyGolden(golden, 'A_C'), /expected AB/);
});

test('a Markdown golden ignores image destinations and compares alt text (REQ-703)', () => {
  const dir = scratch('golden-md');
  const golden = join(dir, 'example.md');
  writeFileSync(golden, 'See ![IMG\\_ALT \\[1\\]](…) here.\n');
  verifyGolden(golden, 'See ![IMG\\_ALT \\[1\\]](data:image/png;base64,iVBORw0KGgo=) here.\n');
  verifyGolden(golden, 'See ![IMG\\_ALT \\[1\\]](images/image1.png) here.\n');
  assert.throws(() => verifyGolden(golden, 'See ![IMG\\_OTHER](images/image1.png) here.\n'), /IMGALT/);
  const text = join(dir, 'example.accepted.txt');
  writeFileSync(text, '![a](…)\n');
  assert.throws(() => verifyGolden(text, '![a](x.png)'));
});

const EMPTY_TOKENS = 'case\ttoken\taccepted\toriginal\tmarkup\toption\twith_option\tfixture\tstatements\n';
const EMPTY_FINDINGS = 'case\tfixture\tchannel\tkind\tselector\tscenario\texpected\tstatements\n';
const EMPTY_GOLDENS = 'fixture\tcase\tview\tscenario\tformat\tgolden\tstatements\n';

test('an engine\'s rows and a published golden are checked, and a golden that differs fails', async () => {
  const dir = scratch('suite');
  writeFileSync(join(dir, 'expected-tokens.tsv'), `${EMPTY_TOKENS}9\tTC9_NEW\t1\t0\tins\t\t\tfixture.docx\tREQ-402, REQ-403\n`);
  writeFileSync(join(dir, 'expected-findings.tsv'), EMPTY_FINDINGS);
  writeFileSync(join(dir, 'goldens.tsv'), `${EMPTY_GOLDENS}fixture.docx\t0\taccepted\tdefault\ttxt\tfixture.accepted.txt\tREQ-402\n`);
  writeFileSync(join(dir, 'fixture.accepted.txt'), 'TC9_NEW\n');
  const engine = {
    // an engine says which of the two HTML-reader capabilities it has; the goldens need "absent"
    implementedStatements: () => ['REQ-402', 'REQ-403', HTML_READER_ABSENT],
    extract: async (p, view) => ({ text: view === 'original' ? '' : view === 'markup' ? '{++ TC9_NEW ++}' : 'TC9_NEW', findings: {} }),
  };
  const result = await run(dir, engine);
  assert.equal(result.report.length, 5); // header, three views and the golden
  assert.ok(!result.report.join('\n').includes('PENDING'));
  writeFileSync(join(dir, 'fixture.accepted.txt'), 'BROKEN\n');
  await assert.rejects(run(dir, engine), /fixture\.accepted\.txt/);
});

test('the presentation and glossary order assertions run in every view, and a wrong order fails', async () => {
  const dir = scratch('ordered-suite');
  writeFileSync(join(dir, 'expected-tokens.tsv'), EMPTY_TOKENS);
  writeFileSync(join(dir, 'expected-findings.tsv'), EMPTY_FINDINGS);
  writeFileSync(join(dir, 'goldens.tsv'), EMPTY_GOLDENS);
  writeFileSync(join(dir, 'expected-order.tsv'), 'case\tfixture\tscenario\ttokens\tstatements\n'
    + '53\tfixture.docx\tembedded: true\tFIRST53_SHAPE > LAST53_SHAPE\tREQ-512\n');
  let reversed = false;
  const engine = {
    implementedStatements: () => ['REQ-512'],
    extract: async (p, view, scenario) => {
      assert.equal(scenario, 'embedded: true');
      return { text: reversed ? 'LAST53_SHAPE FIRST53_SHAPE' : 'FIRST53_SHAPE LAST53_SHAPE', findings: {} };
    },
  };
  const result = await run(dir, engine);
  assert.equal(result.report.length, 4);
  assert.ok(!result.report.join('\n').includes('PENDING'));
  reversed = true;
  await assert.rejects(run(dir, engine), /wrong order/);
});

test('an inspection is compared by occurrence: a finding missing, doubled or of another group fails', async () => {
  const dir = scratch('inspected');
  writeFileSync(join(dir, 'expected-tokens.tsv'), EMPTY_TOKENS);
  writeFileSync(join(dir, 'expected-findings.tsv'), EMPTY_FINDINGS);
  writeFileSync(join(dir, 'goldens.tsv'), EMPTY_GOLDENS);
  const header = 'fixture\tcase\tkind\tchain\tpart\tpath\tstart\tend_path\tend\taddress\tvisible\treveal\tplain\tmarkdown'
    + '\tblocks\thidden\tembedded\tcomments\texcerpt_length\texcerpt_cut\tselector\tsummary\n';
  const one = 'f.docx\t1\ttext.hidden\t\t/word/document.xml\t/w:document[1]/w:body[1]/w:p[1]/w:r[1]\t0\t\t4\tbody/0\tno'
    + '\toptions: hidden: true\tomitted\tomitted\tomitted\tunseen\tomitted\tomitted\t4\tfalse\tA_B\t\n';
  const two = one.replace('w:p[1]', 'w:p[2]').replace('body/0', 'body/1');
  writeFileSync(join(dir, INSPECTION_TABLE), header + one + two);
  writeFileSync(join(dir, INSPECTION_STATUS), 'fixture\tstatus\tskipped\tundecided\nf.docx\tCOMPLETE\t\t\n');
  const expected = table(join(dir, INSPECTION_TABLE));
  let reported = expected;
  const engine = {
    implementedStatements: () => ['REQ-901', 'REQ-902', 'REQ-904', 'REQ-905', 'REQ-906', 'REQ-907', 'REQ-1204', HTML_READER_ABSENT],
    extract: () => { throw new Error('not an extraction'); },
    inspect: async () => ({ findings: reported, status: 'COMPLETE', skipped: [], undecided: [], limitations: INSPECTION_LIMITATIONS }),
  };
  const result = await run(dir, engine);
  assert.ok(result.report.includes(`f.docx\t0\tinspection\t-\t${HTML_READER_ABSENT}\tPASS\t`));
  const moved = { ...expected[1], plain: 'unseen' };
  for (const wrong of [[expected[0]], [expected[0], expected[1], expected[1]], [expected[0], moved]]) {
    reported = wrong;
    await assert.rejects(run(dir, engine), /inspection differs/, `a wrong inspection passed: ${wrong.length}`);
  }
});

test('the inspection table\'s capability column: each environment\'s rows checked in it, the other\'s pending by count, a row pending a ruling left out', async () => {
  // docx4j CR-050 phase 4: the table folds the reader-present rows in under capability, with parsed and pending
  const dir = scratch('inspected-capability');
  writeFileSync(join(dir, 'expected-tokens.tsv'), EMPTY_TOKENS);
  writeFileSync(join(dir, 'expected-findings.tsv'), EMPTY_FINDINGS);
  writeFileSync(join(dir, 'goldens.tsv'), EMPTY_GOLDENS);
  const header = 'fixture\tcase\tkind\tchain\tpart\tpath\tstart\tend_path\tend\taddress\tvisible\treveal\tplain\tmarkdown'
    + '\tblocks\thidden\tembedded\tcomments\texcerpt_length\texcerpt_cut\tselector\tsummary\tcapability\tparsed\tevidence\tpending\n';
  const any = 'h.docx\t0\ttext.hidden\t\t/word/document.xml\t/w:document[1]/w:body[1]/w:p[1]/w:r[1]\t0\t\t4\tbody/0\tno'
    + '\toptions: hidden: true\tomitted\tomitted\tomitted\tunseen\tomitted\tomitted\t4\tfalse\tA_B\t\tany\t\t\t\n';
  const present = 'h.docx\t0\ttext.hidden\t\t/word/chunk.htm\t/html[1]/body[1]/p[1]\t\t\t\t\tno\toptions: hidden: true; html reader present'
    + `\tomitted\tomitted\tomitted\tunseen\tomitted\tomitted\t6\tfalse\tH_SEEN\t\t${HTML_READER_PRESENT}\thtml\tr10-1\t\n`;
  const waiting = present.replace('p[1]', 'p[2]').replace('H_SEEN', 'H_WAITS').replace('\tr10-1\t\n', '\tr11-2\tWD 0.29: a rule not yet ruled on\n');
  writeFileSync(join(dir, INSPECTION_TABLE), header + any + present + waiting);
  writeFileSync(join(dir, INSPECTION_STATUS), `fixture\tcapability\tstatus\tskipped\tundecided\nh.docx\t${HTML_READER_ABSENT}\tPARTIAL\tnot_decoded@|/word/chunk.htm|\t\n`
    + `h.docx\t${HTML_READER_PRESENT}\tCOMPLETE\t\t\n`);
  const [anyRow, seen, waits] = table(join(dir, INSPECTION_TABLE));
  const STATEMENTS = ['REQ-901', 'REQ-902', 'REQ-904', 'REQ-905', 'REQ-906', 'REQ-907', 'REQ-1204', 'REQ-513'];
  let reported;
  const engine = (environment, status, skipped) => ({
    implementedStatements: () => [...STATEMENTS, environment],
    extract: () => { throw new Error('not an extraction'); },
    inspect: async () => ({ findings: reported, status, skipped, undecided: [], limitations: INSPECTION_LIMITATIONS }),
  });
  // with a reader: the any row and the reader's, the pending row left out on both sides whatever the inspector reports there
  reported = [anyRow, seen, { ...waits, plain: 'unseen' }];
  const withReader = await run(dir, engine(HTML_READER_PRESENT, 'COMPLETE', []));
  assert.ok(withReader.report.includes(`h.docx\t0\tinspection\t-\t${HTML_READER_PRESENT}\tPASS\t`));
  assert.ok(withReader.report.includes(`h.docx\t0\tinspect:text.hidden:H_WAITS\t-\t${HTML_READER_PRESENT}\tPENDING\tWD 0.29: a rule not yet ruled on`));
  reported = [anyRow, { ...seen, parsed: 'xml' }];
  await assert.rejects(run(dir, engine(HTML_READER_PRESENT, 'COMPLETE', [])), /inspection differs[\s\S]*parsed/);
  // without one: the any row alone, with that environment's status, the reader's two rows pending by count
  reported = [anyRow];
  const without = await run(dir, engine(HTML_READER_ABSENT, 'PARTIAL', ['not_decoded@|/word/chunk.htm|']));
  assert.ok(without.report.includes(`h.docx\t0\tinspection\t-\t${HTML_READER_ABSENT}\tPASS\t`));
  assert.ok(without.report.includes(`h.docx\t0\tinspection\t-\t${HTML_READER_PRESENT}\tPENDING\t2 rows of ${HTML_READER_PRESENT}, not this run's environment`));
  reported = [anyRow, seen];
  await assert.rejects(run(dir, engine(HTML_READER_ABSENT, 'PARTIAL', ['not_decoded@|/word/chunk.htm|'])), /inspection differs/);
});

test('Word\'s text save is read by its encoding and compared by line (WD REQ-1002\'s NOTE)', () => {
  // docx4j ExtractionConformanceTest.wordSaveIsReadByItsEncodingAndComparedByLine
  const dir = scratch('word-save');
  const cp1252 = join(dir, 'cp1252.txt');
  // Windows-1252 has é at 0xE9; Word wrote ? for U+2082, which the code page lacks
  writeFileSync(cp1252, Buffer.from('L1_ H?O caf\xe9\r\nC04_\r1.3161.335\rL3_ end.\r\n', 'latin1'));
  const text = 'L1_ H\u2082O caf\u00e9\nC04_\t1.3161.335\nL3_ end.\n';
  verifyWordSave(cp1252, 'windows-1252', text);
  // a character Word did not write; a break between cells lost
  for (const wrong of [text.replace('H\u2082O', 'H2O'), text.replace('C04_\t', 'C04_ ')]) {
    assert.throws(() => verifyWordSave(cp1252, 'windows-1252', wrong), /: line /, wrong);
  }
  assert.throws(() => verifyWordSave(cp1252, 'UTF-8', text), /no byte order mark/);
  const utf8 = join(dir, 'utf8.txt');
  writeFileSync(utf8, '\ufeff\u0130STANBUL F\u0130LM\r\n');
  verifyWordSave(utf8, 'UTF-8', '\u0130STANBUL F\u0130LM\n');
  assert.throws(() => verifyWordSave(utf8, 'UTF-8', 'ISTANBUL FILM\n'), /: line 1/);
  assert.throws(() => verifyWordSave(utf8, 'windows-1252', '\u0130STANBUL F\u0130LM\n'), /a byte order mark/);
});

// ---------------------------------------------------------------- the suite

test('the suite with no engine: every row pending, with its phase', async () => {
  const result = await run(phase0, null);
  const text = result.report.join('\n');
  assert.ok(text.includes('VBA51_MODULE_MARK'));
  assert.ok(text.includes('ALT47_NESTED_CHUNK'));
  assert.ok(text.includes('the inspector (CR-050)'));
  // docx4j 17.3.7's suite: 1,812 rows, the same rows in the same order as docx4j's own run (CR-012 sections 13.3 and 24.2;
  // CR-036 phase 0: 17.3.5's 1,772 and cases 83 to 85's 28, with the HTML reader's second set of goldens, 12);
  // an inspection's rows of the other environment pend by count, whatever the engine
  assert.equal(result.passed, 0);
  assert.equal(result.pending, 1812, 'the suite changed: recount, and compare with docx4j\'s run');
  for (const line of result.report.slice(1)) {
    assert.match(line, /\tPENDING\t((phase [123]|the inspector \(CR-050\)); .*; Texts adapter not installed|\d+ rows? of html reader present, not this run's environment)$/);
  }
  const caps = await run(dpp, null);
  assert.equal(caps.pending, 192);
  for (const line of caps.report.slice(1)) assert.match(line, /\tPENDING\t(phase [123]|CR-069 phase [1-4]|the inspector \(CR-050\)); .*; Texts adapter not installed$/);
});

test('the suite with the text model (CR-012 phases 2 and 3): every row it claims passes, the others pend for a statement it does not claim', async () => {
  const result = await run(phase0, ENGINE);
  // run() throws at the first row that fails; these are the counts at docx4j 17.3.7's suite (CR-012 section 24.2: the
  // 12 altchunk.not_expanded rows re-keyed by part name, section 22.2 (a), and CR-029's nine REQ-303 rows; CR-036 phase 0:
  // case 85's six alt_text rows pass, cases 83 and 84 wait on REQ-512. CR-036 phase 3 claims the inspector: the findings
  // table's inspect rows and, REQ-513 being claimed (CR-012 section 36), all six fixtures' inspections; seven addresses, in
  // the chart and in embedded packages, pend on REQ-511 and REQ-512 (WD 0.106's REQ-1204), seven lines docx4j's run, which
  // reads them, doesn't have; and REQ-506's 153 rows and REQ-604's pass since section 36)
  assert.equal(result.passed + result.pending, 1819);
  assert.equal(result.passed, 1406, 'a row moved: recount (CR-012 sections 15, 16, 24 and 36; CR-029; CR-036 phases 0 and 3)');
  assert.equal(result.pending, 413);
  assert.deepEqual(result.report.filter((l) => l.includes('\tinspect-address:')).map((l) => l.split('\t').slice(2).join(' ')), [
    'inspect-address:chart.cached:CHT34_TITLE - html reader absent PENDING the address (WD 0.106\'s REQ-1204); REQ-511',
    'inspect-address:embedded.slide_hidden:EMB53_HIDDEN_SLIDE - html reader absent PENDING the address (WD 0.106\'s REQ-1204); REQ-512',
    'inspect-address:embedded.sheet_hidden:SHT57_HIDDEN - html reader absent PENDING the address (WD 0.106\'s REQ-1204); REQ-512',
    'inspect-address:embedded.sheet_very_hidden:SHT57_VERY_HIDDEN - html reader absent PENDING the address (WD 0.106\'s REQ-1204); REQ-512',
    'inspect-address:text.hidden:EMB63_HIDDEN - html reader absent PENDING the address (WD 0.106\'s REQ-1204); REQ-512',
    'inspect-address:embedded.row_hidden:ROW66_HIDDEN - html reader absent PENDING the address (WD 0.106\'s REQ-1204); REQ-512',
    'inspect-address:embedded.column_hidden:COL66_HIDDEN_CELL - html reader absent PENDING the address (WD 0.106\'s REQ-1204); REQ-512',
  ]);
  for (const fixture of ['extraction-probe.docx', 'extraction-probe-external.docm', 'extraction-probe-structure.docx', 'extraction-probe-inspect.docx',
    'extraction-probe-html.docx', 'extraction-probe-opaque.docx']) {
    assert.ok(result.report.includes(`${fixture}\t0\tinspection\t-\thtml reader absent\tPASS\t`), fixture);
  }
  const claimed = new Set(IMPLEMENTED);
  // an inspection's rows of the other environment pend by count, with no statement missing
  const byStatement = result.report.slice(1).filter((l) => l.includes('\tPENDING\t') && !/\tPENDING\t\d+ rows? of /.test(l));
  for (const line of byStatement) {
    const missing = line.split('\t')[6].split('; ')[1].split(', ');
    assert.ok(missing.length > 0 && missing.every((r) => !claimed.has(r)), line);
  }
  assert.equal(result.report.length - 1 - result.passed - byStatement.length, 3, 'three fixtures\' reader-present rows, by count');
  // what pends, by what it waits for: the charts, the embedded objects, the counts in an extraction, and REQ-1203
  const waits = (statement) => byStatement.filter((l) => l.split('; ')[1].split(', ').includes(statement)).length;
  assert.equal(waits('REQ-303'), 0, 'case 6: the URI decides (CR-029)');
  assert.equal(waits('REQ-1203'), 24, 'the whole-document goldens hold a chart; their second set needs an HTML reader');
  for (const statement of ['REQ-511', 'REQ-512', 'REQ-903']) assert.ok(waits(statement) > 0, statement);
  assert.equal(waits('REQ-901'), 0, 'the inspector (CR-036 phase 3)');
  assert.equal(waits('REQ-703'), 0, 'Markdown (phase 3)');
  for (const statement of ['REQ-506', 'REQ-513', 'REQ-604', 'REQ-1002', 'REQ-607', 'REQ-521', 'REQ-710']) assert.equal(waits(statement), 0, statement);
});

test('the dpp suite (docx4j CR-069, CR-012 section 24): every row checked but the inspector\'s and the whole-document goldens', async () => {
  // docx4j ExtractionConformanceTest.dppSuiteIsCheckedOrPendingOnItsPhase, its rows; Word's 22 saves under profile: word-text
  const result = await run(dpp, ENGINE);
  const text = result.report.join('\n');
  assert.equal(result.passed + result.pending, 192, 'the same rows as docx4j\'s own run (target/text-extraction/dpp.tsv)');
  const word = '\taccepted\tprofile: word-text\t';
  for (const save of ['bisect/control.docx\t0\tword save:bisect/control.txt', 'bisect/C03.docx\t3\tword save:bisect/C03.txt',
    'bisect/C08.docx\t8\tword save:bisect/C08.txt', 'bisect/C05.docx\t5\tword save:bisect/C05.txt',
    'caps/caps-lang7d.docx\t5\tword save:caps/caps-lang7d-utf8.txt', 'caps/caps-lang6a.docx\t5\tword save:caps/caps-lang6a.txt',
    'bisect/C02.docx\t2\tword save:bisect/C02.txt', 'bisect/C06.docx\t6\tword save:bisect/C06.txt', 'bisect/C07.docx\t7\tword save:bisect/C07.txt']) {
    assert.ok(text.includes(`${save}${word}PASS`), save);
  }
  assert.equal(result.report.filter((l) => l.includes('\tword save:') && l.endsWith('\tPASS\t')).length, 22, 'Word\'s 22 saves');
  // phase 1: the case mapping, against the tables
  assert.ok(text.includes('caps/caps-lang5.docx\t5\tH\u2082O\toriginal\tdefault\tPASS'));
  assert.ok(text.includes('caps/caps-lang6a.docx\t5\t\u0130STANBUL F\u0130LM\taccepted\tsmall_caps: upper\tPASS'));
  assert.ok(text.includes('dpp-forks-word365.docx\t5\tROBERTS\taccepted\tmarkdown\tPASS'));
  assert.ok(text.includes('dpp-forks-word365.docx\t5\tJackson\tmarkup\tdefault\tPASS'));
  // phase 2: the drop-cap join and its warning, in every view
  for (const view of ['accepted', 'original', 'markup']) {
    assert.ok(text.includes(`dpp-forks-word365.docx\t2\twarning:paragraph.drop_cap_joined:/word/document.xml\t${view}\tdefault\tPASS`));
    assert.ok(text.includes(`bisect/C02.docx\t2\twarning:paragraph.drop_cap_joined:/word/document.xml\t${view}\tdefault\tPASS`));
  }
  // phase 3: the tags in Markdown, the baseline in plain text
  for (const token of ['H<sub>2</sub>O', 'x<sup>2</sup>', '1<sup>st</sup>', '48,210<sup>3</sup>']) {
    assert.ok(text.includes(`dpp-forks-word365.docx\t${token.startsWith('48') ? 7 : 6}\t${token}\taccepted\tmarkdown\tPASS`), token);
  }
  assert.ok(text.includes('dpp-forks-word365.docx\t7\t48,2103\taccepted\tdefault\tPASS'));
  // the inspector's two near_background rows pass (CR-036 phase 3); what pends: text.formatting_join's four, which phase 4
  // claims (they pass if claimed, measured with phase 3), and the two whole-document goldens
  assert.equal(result.report.filter((l) => l.includes('\tinspect:text.near_background:') && l.endsWith('\tPASS\t')).length, 2);
  const pending = result.report.filter((l) => l.includes('\tPENDING\t'));
  assert.equal(pending.length, 6);
  assert.equal(pending.filter((l) => l.includes('\tinspect:text.formatting_join:') && l.endsWith('; text.formatting_join')).length, 4);
  assert.equal(pending.filter((l) => l.includes('\tgolden:') && l.endsWith('; REQ-1203')).length, 2);
});

test('the broken-part and compact suites (docx4j 17.3.6): every row the text model claims passes, as they stand', async () => {
  // docx4j's BrokenPartTest and CompactProbeTest run these two directories through ExtractionConformance; their rows here
  // are docx4j's in its order (target/text-extraction/broken-part.tsv and compact.tsv). All but one of broken-part/'s labels
  // are claimed (CR-012 sections 31 and 36): what pends there is WD 0.72 (3)'s 18 rows, a styles part cut late, which this
  // package reads as docx4j does, the part as absent, where Word keeps the styles before the break (section 30). In
  // compact/ it is six rows of WordArt text, which the table puts under REQ-511 too, an embedded PDF's six (REQ-512), and an
  // HTML chunk's three
  const claimed = new Set(IMPLEMENTED);
  for (const [name, passed, pending] of [['broken-part', 1299, 18], ['compact', 201, 15]]) {
    const result = await run(join(base, 'suite', name), ENGINE);
    assert.equal(result.passed, passed, `${name}: a row moved, recount (CR-012 section 30)`);
    assert.equal(result.pending, pending, name);
    for (const line of result.report.slice(1).filter((l) => l.includes('\tPENDING\t'))) {
      const missing = line.split('\t')[6].split('; ')[1].split(', ');
      assert.ok(missing.every((r) => !claimed.has(r)), line);
    }
  }
});

test('the dpp suite\'s two goldens (REQ-1203, not claimed until phase 5): exact', async () => {
  // docx4j's ExtractionGoldens writes the text with its trailing line ends trimmed to one
  const asWritten = (text) => `${text.replace(/\n+$/, '')}\n`;
  for (const row of table(join(dpp, 'goldens.tsv'))) {
    const ours = asWritten(imageDestinations((await ENGINE.extract(join(dpp, row.fixture), row.view, row.scenario, row.format)).text));
    assert.equal(ours, readFileSync(join(dpp, row.golden), 'utf8'), row.golden);
  }
});

test('the whole-document goldens (REQ-1203, not claimed until phase 5): exact but for the charts', async () => {
  // docx4j's ExtractionGoldens writes the text with its trailing line ends trimmed to one
  const asWritten = (text) => `${text.replace(/\n+$/, '')}\n`;
  // the charts' lines, which wait on CR-009 (phase 5c); SmartArt and the chunks are read (section 36)
  const PENDING = /CHT34_|^\[chart: /;
  const without = (text) => text.split('\n').filter((line) => !PENDING.test(line)).join('\n');
  // in Markdown, each block a paragraph apart, its underscores escaped
  const PENDING_MD = /CHT34\\_/;
  const withoutMd = (text) => text.split('\n\n').filter((block) => !PENDING_MD.test(block)).join('\n\n');
  let exact = 0;
  // the second set (docx4j 17.3.6, scenario html reader present) is cut with an HTML reader, which this package lacks
  const rows = table(join(phase0, 'goldens.tsv'));
  assert.deepEqual(rows.filter((row) => row.scenario !== 'default').map((row) => row.scenario),
    Array(12).fill(HTML_READER_PRESENT));
  for (const row of rows.filter((r) => r.scenario === 'default')) {
    const ours = asWritten(imageDestinations((await ENGINE.extract(join(phase0, row.fixture), row.view, row.scenario, row.format)).text));
    const golden = readFileSync(join(phase0, row.golden), 'utf8');
    if (ours === golden) { exact++; continue; }
    assert.equal(row.fixture, 'extraction-probe.docx', `${row.golden} differs`);
    if (row.format === 'md') assert.equal(withoutMd(ours), withoutMd(golden), row.golden);
    else assert.equal(without(ours), without(golden), row.golden);
  }
  assert.equal(exact, 8, 'the external and structure probes\' goldens, in every view and in Markdown');
});

// ---------------------------------------------------------------- the agreement test

const fixtures = agreementFixtures();

test('the agreement test\'s fixtures: docx4j\'s 174 revisions fixtures and 82 text-extraction documents', () => {
  // at docx4j 17.3.5: CR-068's revisions/cr068/, check 54's and 57's Word saves under revisions/core-ts/, CR-043 section
  // 17's probes; the dpp suite's fixtures and bind-props.docx. At 17.3.7 (CR-036 phase 0): broken-part/'s 38 less the
  // five docx4j refuses by design, part-not-read/'s 8, compact/'s 2 and phase0's opaque probe
  assert.equal(fixtures.filter((f) => f.name.startsWith('revisions/')).length, 174);
  assert.equal(fixtures.filter((f) => f.name.startsWith('text-extraction/')).length, 82);
  assert.equal(REFUSED.size, 5);
  assert.ok(!fixtures.some((f) => REFUSED.has(f.name.slice(f.name.lastIndexOf('/') + 1))));
});

test('the agreement test (REQ-406, REQ-1202): the views\' walk is the text, the Markdown and the blocks of the copy acceptAllRevisions or rejectAllRevisions leaves, on every fixture', async () => {
  const result = await agreement(fixtures, agreementEngine(), (bytes) => WordprocessingMLPackage.load(bytes));
  assert.equal(result.pending, 0);
  // the eight files whose styles or numbering part cannot be read (docx4j 17.3.6's broken-part/ and part-not-read/) are
  // compared too: the content API refuses them (CR-001 section 26), but resolve-all reads them, as docx4j's does, and
  // the walk reads the part as absent (CR-012 sections 28 and 31)
  assert.equal(result.compared, fixtures.length * 4, 'two views, default scope and all stories');
  // the one known difference, docx4j-python's too (its CR-052): Reject All merges the grid columns no cell of table C23
  // needs, as Word does, so its Markdown has two columns where the walk's has the grid's four; the text is the same
  assert.deepEqual(result.differences.map((d) => d.replace(/: line \d+/, '')), ['', ' (all stories)'].map((all) => `revisions/cr043/cr043-tracked.docx original${all}\n  walk: |C23 r1c1||C23 r1c2||\n  copy: |C23 r1c1|C23 r1c2|`));
});

test('the agreement runner reports where the walk and the resolved copy part', async () => {
  const sample = fixtures.filter((f) => f.name.endsWith('cr043-tracked.docx'));
  assert.equal(sample.length, 1);
  const engine = {
    walk: async (pkg, view, all) => `same\n${view}${all ? ' all' : ''}\nwalk`,
    resolved: async (copy, view, all) => `same\n${view}${all ? ' all' : ''}\ncopy`,
  };
  const result = await agreement(sample, engine, (bytes) => WordprocessingMLPackage.load(bytes));
  assert.equal(result.compared, 4);
  assert.deepEqual(result.differences, [
    'revisions/cr043/cr043-tracked.docx accepted: line 3\n  walk: walk\n  copy: copy',
    'revisions/cr043/cr043-tracked.docx accepted (all stories): line 3\n  walk: walk\n  copy: copy',
    'revisions/cr043/cr043-tracked.docx original: line 3\n  walk: walk\n  copy: copy',
    'revisions/cr043/cr043-tracked.docx original (all stories): line 3\n  walk: walk\n  copy: copy',
  ]);
});

// ---------------------------------------------------------------- REQ-306, the two sets

// Since docx4j 824565363 (17.3.6) `understood-namespaces.txt` is the 114 Word was measured to understand, and the 118 it
// held before is `traversal-namespaces.txt`; the copy at 17.3.7 brings both (CR-036 phase 0). Word's measurements are the
// understood set's oracle, and docx4j's published list now agrees with them, in order.
test('REQ-306: the traversal set is docx4j\'s published 118, and the understood set its published 114, the URIs Word was measured to understand', () => {
  const lines = (name) => readFileSync(join(base, name), 'utf8').split('\n').filter((l) => l !== '');
  const published = lines('traversal-namespaces.txt');
  assert.equal(published.length, 118);
  assert.deepEqual([...TRAVERSAL_NAMESPACES], published);
  assert.equal(UNDERSTOOD_NAMESPACES.size, 114);
  assert.deepEqual([...UNDERSTOOD_NAMESPACES], lines('understood-namespaces.txt'));
  // the 13 of the 118 Word was measured not to understand, by round ul-*
  assert.deepEqual(published.filter((uri) => !UNDERSTOOD_NAMESPACES.has(uri)), [
    'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties',
    'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes',
    'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
    'http://purl.org/dc/elements/1.1/',
    'http://purl.org/dc/terms/',
    'http://schemas.microsoft.com/office/2006/coverPageProps',
    'urn:schemas-microsoft-com:office:excel',
    'urn:schemas-microsoft-com:office:powerpoint',
    'http://schemas.microsoft.com/office/excel/2008/2/main',
    'http://schemas.microsoft.com/office/2006/encryption',
    'http://schemas.microsoft.com/office/2006/keyEncryptor/certificate',
    'http://schemas.microsoft.com/office/2006/keyEncryptor/password',
    'http://schemas.openxmlformats.org/officeDocument/2006/custom-properties',
  ]);
  // what the understood set adds, by round uc-*: nine URIs, six of them the round's
  assert.equal([...UNDERSTOOD_NAMESPACES].filter((uri) => !published.includes(uri)).length, 9);
});
