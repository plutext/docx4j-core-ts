// CR-040: Word's emoji (WD REQ-601's w16se:symEx), read and written as Word 365 does. Word writes an emoji as an
// mc:AlternateContent in the run, a w16se:symEx in an mc:Choice Requires="w16se" and the character as w:t in the
// mc:Fallback, and reads the Choice. Held to:
// - Word's text saves of docx4j's round symex1 (test/mc-rpr/symex/), read by the text model, and its load pass;
// - docx4j's TrackedChangesEmojiTest (2238db2f2, d9ed3e000), mirrored;
// - phase 0's Office JS round core-ts-emoji (test/emoji/results/) and D7's core-ts-emoji-search (results-search/): each
//   job's own script run here through the Word shim on the job's own input, byte for byte what Word ran, held to Word's
//   report, and the save after each write held to Word's save. What differs is pinned, each with its reason.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createHash } from 'node:crypto';
import { unzipSync, strFromU8, strToU8 } from 'fflate';
import {
  WordprocessingMLPackage, Range, Texts, PlainText, parseXml, serializeXml, symExCharacter, symExText, isSymEx, SYMEX_OFFICE_TEXT,
} from '../dist/index.mjs';
import { Word } from '../dist/office-js/index.mjs';
import * as phase0 from './emoji/build.mjs';
import * as searchRound from './emoji/build-search.mjs';

const dir = new URL('./emoji/', import.meta.url);
const read = (name) => new Uint8Array(readFileSync(new URL(name, dir)));
const json = (name) => JSON.parse(readFileSync(new URL(name, dir), 'utf8'));
const sha1 = (bytes) => createHash('sha1').update(bytes).digest('hex');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const SE = 'http://schemas.microsoft.com/office/word/2015/wordml/symex';
const GRIN = '\u{1F600}';
const ROUTES = [['the default load', {}], ['a resolving load', { mcePreprocess: true }]];

// ------------------------------------------------------------------ section 3.1: the character

test('CR-040 section 3.1: a w16se:char names its character as REQ-601 and WD 0.105 have it', () => {
  // hex in either case, leading zeros (symex1's measure)
  for (const code of ['1F600', '1f600', '0001F600', '01f600']) assert.equal(symExCharacter(code), GRIN, code);
  assert.equal(symExCharacter('2764'), '❤');
  assert.equal(symExCharacter('0'), '\0');
  // a private-use value as it is, whatever the font (s03's F, Wingdings F04A, reads U+F04A in Word's text)
  assert.equal(symExCharacter('F04A'), '');
  assert.equal(symExCharacter('10FFFF'), '\u{10FFFF}');
  // nothing where the value names no character
  for (const code of [undefined, null, '', ' 1F600', '1F600 ', 'x1F600', '1F60G', 'D800', 'dfff', '110000', '1000000', '-41'])
    assert.equal(symExCharacter(code), '', String(code));
  assert.equal(symExText({ _char: '1f44d' }), '\u{1F44D}');
  assert.equal(symExText(undefined), '');
  assert.equal(Texts.symExText({ _char: '1F600' }), GRIN, "docx4j's Texts.symExText");
  assert.equal(SYMEX_OFFICE_TEXT, '12');
});

// ------------------------------------------------------------------ sections 3.2 and 3.3: the text model and the load pass

const symex = (name) => new Uint8Array(readFileSync(new URL(`./mc-rpr/symex/${name}`, import.meta.url)));
const wordText = (job) => strFromU8(symex(`${job}.utf8.txt`)).replace(/^﻿/, '').replace(/\r\n/g, '\n');

test("CR-040 sections 3.2 and 3.3: symex1's sources and Word's saves read as Word's text by both load routes; Word's own form raises nothing", async () => {
  for (const job of ['s01-resave-plain', 's02-resave-emojifont', 's03-read-choice']) {
    for (const file of [`${job}.docx`, `${job}.word.docx`]) {
      for (const [route, options] of ROUTES) {
        const pkg = await WordprocessingMLPackage.load(symex(file), options);
        const result = await Texts.of(pkg);
        assert.equal(PlainText.of(result), wordText(job), `${file} by ${route}`);
        const loadPass = pkg.warnings.filter((w) => w.code === 'mce.branches_differ').length;
        const textModel = result.warnings.filter((w) => w.kind === 'mce.branches_differ').length;
        // s03's source holds Fallbacks other than its Choice's character (lower case, leading zeros, a font's own text):
        // six warnings, as docx4j's; Word rewrote each Fallback from its Choice, so its save raises none (REQ-307)
        const expected = file === 's03-read-choice.docx' ? 6 : 0;
        assert.equal(loadPass, expected, `${file} by ${route}: the load pass`);
        // a resolving load takes the Choice before the text model reads, which then compares nothing
        assert.equal(textModel, options.mcePreprocess ? 0 : expected, `${file} by ${route}: the text model`);
      }
    }
  }
  // HEAD before CR-040 read s03's save as "A[]" and warned seven times on it by both routes
  const pkg = await WordprocessingMLPackage.load(symex('s03-read-choice.word.docx'));
  assert.ok(PlainText.of(await Texts.of(pkg)).includes(`A[${GRIN}]\nB[${GRIN}]\nC[${GRIN}]\nD[❤]\nE[\u{1F44D}\u{1F3FD}]\nF[]\n`));
});

test('CR-040 section 3.3, D4 (a): a Fallback holding other text than its Choice still warns, once by each reader', async () => {
  const pkg = await WordprocessingMLPackage.load(await phase0.templateOf('em-read.docx'));
  await pkg.getBody();
  assert.deepEqual(pkg.warnings.map((w) => w.code), ['mce.branches_differ'], "paragraph 3's Fallback '#'");
  const result = await Texts.of(pkg);
  assert.deepEqual(result.warnings.filter((w) => w.kind === 'mce.branches_differ').map((w) => w.address), [result.blocks[3].address]);
  assert.equal(PlainText.of(result), `core-ts emoji em-read.docx\n[${GRIN}]\n[\u{1F44D}\u{1F3FD}]\n[${GRIN}]\na${GRIN}b${GRIN}c\n[${GRIN}]\n[]\n`);
});

// ------------------------------------------------------------------ section 3.4: the Office JS readers

test("CR-040 section 3.4, D1 (a): Paragraph.text and Body.text read each w16se:symEx as Office JS's '12', by both load routes", async () => {
  for (const [route, options] of ROUTES) {
    const read1 = await (await WordprocessingMLPackage.load(await phase0.templateOf('em-read.docx'), options)).getBody();
    assert.deepEqual(read1.paragraphs.map((p) => p.text), ['core-ts emoji em-read.docx', '[12]', '[1212]', '[12]', 'a12b12c', `[${GRIN}]`, '[]'], route);
    assert.equal(read1.text, `core-ts emoji em-read.docx\r[12]\r[1212]\r[12]\ra12b12c\r[${GRIN}]\r[]`, route);
    const bare = await (await WordprocessingMLPackage.load(await phase0.templateOf('em-bare.docx'), options)).getBody();
    assert.equal(bare.paragraphs[1].text, '[12]', `${route}: the bare form`);
    // the text model gives the character there
    const tm = await Texts.of(await WordprocessingMLPackage.load(await phase0.templateOf('em-bare.docx'), options));
    assert.equal(tm.blocks[1].runs.map((r) => r.text).join(''), `[${GRIN}]`);
  }
});

test("CR-040 section 3.4: a run's officeOffset is set where the emoji's character is as long as its '12', and only there", async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.getMainDocumentPart().setXml(`<w:document xmlns:w="${W}" xmlns:mc="${MC}" xmlns:w16se="${SE}" mc:Ignorable="w16se"><w:body>`
    + `<w:p><w:r><w:t>[</w:t></w:r>${emojiRun()}<w:r><w:t>]</w:t></w:r></w:p>`
    + `<w:p><w:r><w:t>[</w:t></w:r>${emojiRun('2764', '❤')}<w:r><w:t>]</w:t></w:r></w:p>`
    + '<w:sectPr/></w:body></w:document>');
  const body = await pkg.getBody();
  assert.deepEqual(body.paragraphs.map((p) => p.text), ['[12]', '[12]']);
  const result = await Texts.of(pkg);
  // outside the BMP: two units and two, so the runs are contiguous and one, at offset 0
  assert.deepEqual(result.blocks[0].runs.map((r) => [r.text, r.officeOffset]), [[`[${GRIN}]`, 0]]);
  // a BMP emoji: one unit against two, so its run has no offset and stands alone (CR-012 section 4.4's contiguity)
  assert.deepEqual(result.blocks[1].runs.map((r) => [r.text, r.officeOffset]), [['[', 0], ['❤', undefined], [']', 3]]);
});

// ------------------------------------------------------------------ D7: search

test('CR-040 D7: to search an emoji is atomic; a hit takes its "12" whole or leaves it, by every kind of query', async () => {
  for (const [route, options] of ROUTES) {
    const body = await (await WordprocessingMLPackage.load(await phase0.templateOf('em-read.docx'), options)).getBody();
    const hits = (q, o) => body.search(q, o).map((r) => `${r.text}@${r.paragraph.text}`);
    // the round's answers (core-ts-emoji-search); a resolving load makes a two-code Choice's codes two elements of the
    // run, each "12" a whole emoji, as Word's own save writes them (symex1), where the kept element is one "1212"
    const split = options.mcePreprocess ? ['12@[1212]', '12@[1212]'] : [];
    assert.deepEqual(hits('12'), ['12@[12]', ...split, '12@[12]', '12@a12b12c', '12@a12b12c'], route);
    for (const q of ['1', '2', '21']) assert.deepEqual(hits(q), [], `${route}: ${q}`);
    // phase 0's: the emoji's own character finds only the plain-text one, and a wildcard ? never an emoji's half
    assert.deepEqual(hits(GRIN), [`${GRIN}@[${GRIN}]`], route);
    assert.deepEqual(hits('\\[?\\]', { matchWildcards: true }), [`[${GRIN}]@[${GRIN}]`], route);
    // what the rule predicts, unmeasured: a query holding the emoji's text whole matches it
    assert.deepEqual(hits('[12]'), ['[12]@[12]', '[12]@[12]'], route);
    assert.deepEqual(hits('a12b'), ['a12b@a12b12c'], route);
    // a two-code Choice's "1212" whole: one element kept, its two codes two elements of the run once resolved
    assert.deepEqual(hits('1212'), ['1212@[1212]'], route);
    assert.deepEqual(hits('[0-9]', { matchWildcards: true }), [], `${route}: a class matches no half`);
    assert.deepEqual(hits('1', { matchRegExp: true }), [], `${route}: nor a regular expression`);
    assert.deepEqual(body.paragraphs[4].getRange('Whole').search('b12').map((r) => r.text), ['b12'], `${route}: Range.search`);
    assert.deepEqual(body.paragraphs[4].getRange('Whole').search('b1').map((r) => r.text), [], `${route}: Range.search`);
  }
  // replaceText over the digits: "1" cuts every emoji and replaces nothing; "12" takes each single-code emoji whole
  const pkg = await WordprocessingMLPackage.load(await phase0.templateOf('em-read.docx'));
  const body = await pkg.getBody();
  assert.equal(body.replaceText('1', 'x'), 0);
  assert.equal(body.replaceText('12', 'x'), 4);
  assert.deepEqual(body.paragraphs.map((p) => p.text), ['core-ts emoji em-read.docx', '[x]', '[1212]', '[x]', 'axbxc', `[${GRIN}]`, '[]']);
  assert.deepEqual(bodyParagraphs(await pkg.save()).map(tokensOf).filter((t) => /symEx/.test(t)).length, 1, "only paragraph 2's emoji is left");
});

// ------------------------------------------------------------------ section 3.5: tracked changes (docx4j's TrackedChangesEmojiTest)

const FONTS = '<w:rFonts w:ascii="Segoe UI Emoji" w:eastAsia="Segoe UI Emoji" w:hAnsi="Segoe UI Emoji" w:cs="Segoe UI Emoji"/>';
const RPR = `<w:rPr><mc:AlternateContent><mc:Choice Requires="w16se">${FONTS}</mc:Choice><mc:Fallback>${FONTS}</mc:Fallback></mc:AlternateContent></w:rPr>`;
const D = ' w:date="2026-12-22T00:00:00Z"';
/** Word's emoji run (symex1, s03's save): a w16se:symEx for each code, and a Fallback `tag` holding `fallback`. */
function emojiRun(codes = '1F600', fallback = GRIN, tag = 't', rPr = RPR) {
  const choice = codes.split(' ').map((c) => `<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="${c}"/>`).join('');
  return `<w:r>${rPr}<mc:AlternateContent><mc:Choice Requires="w16se">${choice}</mc:Choice><mc:Fallback><w:${tag}>${fallback}</w:${tag}></mc:Fallback></mc:AlternateContent></w:r>`;
}
const wrap = (kind, id, author, body) => `<w:${kind} w:id="${id}" w:author="${author}"${D}>${body}</w:${kind}>`;
const run = (t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
/** A package of one paragraph "[" body "]" for each body, as docx4j's test builds it. */
async function pkgOf(...bodies) {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.getMainDocumentPart().setXml(`<w:document xmlns:w="${W}" xmlns:mc="${MC}" xmlns:w16se="${SE}" mc:Ignorable="w16se"><w:body>`
    + bodies.map((b) => `<w:p>${run('[')}${b}${run(']')}</w:p>`).join('') + '<w:sectPr/></w:body></w:document>');
  return WordprocessingMLPackage.load(await pkg.save());
}
const texts = async (pkg) => (await pkg.getAllTrackedChanges()).map((c) => `${c.type} ${c.text}`);
const documentXml = async (pkg) => strFromU8(unzipSync(await pkg.save())['word/document.xml']);
const fallbackIs = (xml, tag) => new RegExp(`<mc:Fallback><w:${tag}( [^>]*)?>${GRIN}</w:${tag}></mc:Fallback>`).test(xml);

test("docx4j's TrackedChangesEmojiTest: an inserted emoji is its text, two codes in order", async () => {
  assert.deepEqual(await texts(await pkgOf(wrap('ins', 1, 'Probe B', emojiRun()))), [`Added ${GRIN}`]);
  assert.deepEqual(await texts(await pkgOf(wrap('ins', 1, 'Probe B', emojiRun('1F44D 1F3FD', '\u{1F44D}\u{1F3FD}')))), ['Added \u{1F44D}\u{1F3FD}']);
});

test("docx4j's TrackedChangesEmojiTest: a deleted emoji is its text, its Fallback w:t or w:delText", async () => {
  const pkg = await pkgOf(wrap('del', 1, 'Probe A', emojiRun('1F600', GRIN, 't')), wrap('del', 2, 'Probe A', emojiRun('1F600', GRIN, 'delText')));
  assert.deepEqual(await texts(pkg), [`Deleted ${GRIN}`, `Deleted ${GRIN}`]);
});

test("docx4j's TrackedChangesEmojiTest: the Choice is read, not a Fallback holding other text", async () => {
  assert.deepEqual(await texts(await pkgOf(wrap('del', 1, 'Probe A', emojiRun('1F600', '#')))), [`Deleted ${GRIN}`]);
});

test("docx4j's TrackedChangesEmojiTest: a w16se:symEx as the run's own child", async () => {
  const bare = '<w:r><w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1f600"/></w:r>';
  assert.deepEqual(await texts(await pkgOf(wrap('ins', 1, 'Probe B', bare))), [`Added ${GRIN}`]);
});

test("docx4j's TrackedChangesEmojiTest: a moved emoji is its text, both halves", async () => {
  const from = `<w:moveFromRangeStart w:id="1" w:author="Probe A"${D} w:name="move1"/>${wrap('moveFrom', 2, 'Probe A', emojiRun())}<w:moveFromRangeEnd w:id="1"/>`;
  const to = `<w:moveToRangeStart w:id="3" w:author="Probe A"${D} w:name="move1"/>${wrap('moveTo', 4, 'Probe A', emojiRun())}<w:moveToRangeEnd w:id="3"/>`;
  const changes = await (await pkgOf(from, to)).getAllTrackedChanges();
  assert.equal(changes.length, 2);
  for (const c of changes) assert.equal(c.text, GRIN);
});

test("docx4j's TrackedChangesEmojiTest: an untracked emoji keeps two changes apart", async () => {
  const pkg = await pkgOf(wrap('ins', 1, 'Probe B', run('a')) + emojiRun() + wrap('ins', 2, 'Probe B', run('b')));
  assert.deepEqual(await texts(pkg), ['Added a', 'Added b']);
});

test("docx4j's TrackedChangesEmojiTest: Word's deleted emoji rejected has its Fallback w:t (D3 (a), Word's e08)", async () => {
  for (const [route, options] of ROUTES) {
    const source = await pkgOf(wrap('del', 1, 'Probe A', emojiRun('1F600', GRIN, 'delText')));
    const pkg = await WordprocessingMLPackage.load(await source.save(), options);
    await pkg.rejectAllRevisions();
    const xml = await documentXml(pkg);
    if (!options.mcePreprocess) assert.ok(fallbackIs(xml, 't'), route);
    assert.doesNotMatch(xml, /delText/, route);
    assert.deepEqual(await texts(pkg), [], route);
    assert.equal((await pkg.getBody()).paragraphs[0].text, '[12]', route);
  }
});

// docx4j's aStruckEmojiBecomesDeletedText is ManualRedline's, which this package doesn't have (CR-019, proposed); a tracked
// delete through the content API is its counterpart here, held to Word's e05 below.
test('CR-040 D3 (a): a tracked delete of an emoji writes its Fallback as w:delText, and Reject brings w:t back', async () => {
  const pkg = await pkgOf(emojiRun());
  pkg.changeTrackingMode = 'TrackAll';
  const p = (await pkg.getBody()).paragraphs[0];
  p.search('12')[0].delete();
  assert.equal(p.text, '[]');
  let xml = await documentXml(pkg);
  assert.match(xml, /<w:del [^>]*><w:r>.*<mc:Choice Requires="w16se"><w16se:symEx [^>]*\/><\/mc:Choice><mc:Fallback><w:delText>😀<\/w:delText><\/mc:Fallback>.*<\/w:r><\/w:del>/s);
  assert.deepEqual(await texts(pkg), [`Deleted ${GRIN}`]);
  await pkg.rejectAllRevisions();
  xml = await documentXml(pkg);
  assert.ok(fallbackIs(xml, 't'));
  assert.equal((await pkg.getBody()).paragraphs[0].text, '[12]');
});

// ------------------------------------------------------------------ the rounds' files

const ROUNDS = [
  { name: 'phase 0', results: 'results', build: phase0, inputOf: (input) => phase0.inputOf(input), inputName: (job) => job[2] },
  { name: 'D7', results: 'results-search', build: searchRound, inputOf: () => searchRound.inputOf(), inputName: () => 'em-read.docx' },
];

test("CR-040: the rounds' files are the bridge's, and each job's input and script are what Word ran, byte for byte", async () => {
  for (const round of ROUNDS) {
    const manifest = json(`${round.results}/manifest.json`);
    for (const { name, sha1: hash } of manifest.files) assert.equal(sha1(read(`${round.results}/${name}`)), hash, `${round.results}/${name}`);
    assert.equal(manifest.jobs.length, round.build.JOBS.length, round.name);
    for (const job of round.build.JOBS) {
      const recorded = manifest.jobs.find((j) => j.job === job[0]);
      assert.equal(sha1(strToU8(round.build.scriptOf(job))), recorded.scriptSha1, `${job[0]}'s script`);
      assert.equal(sha1(await round.inputOf(round.inputName(job))), recorded.inputSha1, `${job[0]}'s input`);
      assert.equal(json(`${round.results}/${job[0]}.result.json`).opened, 'silent', job[0]);
    }
  }
});

// ------------------------------------------------------------------ each job through the shim, held to Word's report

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

/**
 * Where two reports differ: each path whose values differ, an error compared by its code. Left out: the host, the XML
 * (held to Word's save instead), an error's message, and a text's code points and length, which follow from its value.
 */
function differences(word, ours) {
  const out = [];
  const skip = new Set(['host', 'xml', 'debugInfo', 'message', 'name', 'codes', 'length']);
  const visit = (a, b, path) => {
    if (typeof a === 'object' && a !== null && typeof b === 'object' && b !== null) {
      for (const k of new Set([...Object.keys(a), ...Object.keys(b)])) if (!skip.has(k)) visit(a[k], b[k], `${path}.${k}`);
    } else if (a !== b) out.push(path.slice(1));
  };
  visit(word, ours, '');
  return out;
}

// Each job's differences from Word's report, every one pinned:
// - MARKUP: the bridge's Word shows all markup, so Office JS reads a deleted emoji and deleted brackets as text and finds
//   them, where this package reads Word's default view (CR-012 phase 4; the memory note on the bridge's view);
// - LISTING: Office JS fails listing em-tracked's changes (GeneralException at TrackedChange.type, cause not isolated;
//   CR-040 section 4.1), where this package lists the seven;
// - D1: a tracked change's text is the character here (section 3.5), Office JS's "[12]";
// - AUTHOR: the shim writes its own author, docx4j, where Word wrote its user's;
// - FONT: Font.name reads "" on createPackage()'s runs, where Word reads the theme's Aptos: as at HEAD before CR-040,
//   not the emoji's (CR-039's ground, a package stating no font as Word reads it);
// - EMPTY: getFirst() on an empty collection throws in the shim's script call, where Office JS's fails at the sync,
//   so the script records the same ItemNotFound one level up.
const paragraphs = (when, ns) => ns.flatMap((n) => [`${when}.paragraphs.${n}.text.value`, `${when}.paragraphs.${n}.whole.value`]);
const listing = (when) => [...[0, 1, 2, 3, 4, 5, 6].map((i) => `${when}.trackedChanges.${i}`), `${when}.trackedChangesError`];
const PINS = {
  'e01-read': [],
  'e02-bare': ['before.bracketRange.font.value'],                                            // FONT
  'e03-tracked': ['before.bodyText.value', ...paragraphs('before', [2, 3, 4]), ...listing('before')], // MARKUP, LISTING
  'e04-delete': ['after.bracketRange', 'after.bracketRangeError'],                           // EMPTY
  'e05-delete-tracked': ['after.bodyText.value', ...paragraphs('after', [1]),                // MARKUP
    'after.trackedChanges.0.text.value', 'after.trackedChanges.0.author.value',             // D1, AUTHOR
    'after.bracketRange', 'after.bracketRangeError'],                                       // MARKUP: Word finds the deleted brackets
  'e06-delete-emoji-tracked': [],
  'e07-replace-emoji': [],
  'e08-reject-all': ['before.bodyText.value', ...paragraphs('before', [2, 3, 4]), ...listing('before'), 'after.bracketRange.font.value'],
  'e09-accept-all': ['before.bodyText.value', ...paragraphs('before', [2, 3, 4]), ...listing('before')],
  'e10-insert': ['after.search.grin.ranges.1.font.value', 'after.search.wildcard.ranges.1.font.value'],     // FONT
  'e11-insert-tracked': ['after.trackedChanges.0.author.value',                                             // AUTHOR
    'after.search.grin.ranges.1.font.value', 'after.search.wildcard.ranges.1.font.value'],                 // FONT
  'e12-bold-span': [],
  's01-search-12': [],
  's02-search-1': [],
  's03-search-2': [],
};

for (const round of ROUNDS) {
  for (const job of round.build.JOBS) {
    test(`CR-040 ${round.name}: ${job[0]}'s script through the shim reads what Office JS read, every difference pinned`, async () => {
      const word = json(`${round.results}/${job[0]}.check-result.json`);
      const pkg = await WordprocessingMLPackage.load(await round.inputOf(round.inputName(job)));
      const ours = await runScript(round.build.scriptOf(job), pkg);
      assert.deepEqual(differences(word, ours).sort(), [...PINS[job[0]]].sort());
      if (job[0] === 'e05-delete-tracked') {
        assert.equal(word.after.trackedChanges[0].text.value, '[12]');
        assert.equal(ours.after.trackedChanges[0].text.value, `[${GRIN}]`);
      }
      if (job[0] === 'e03-tracked') assert.equal(word.before.trackedChangesError.code, 'GeneralException');
      if (job[0] === 'e04-delete') assert.deepEqual([word.after.bracketRange.text.error.code, ours.after.bracketRangeError.code], ['ItemNotFound', 'ItemNotFound']);
    });
  }
}

// ------------------------------------------------------------------ the writes, held to Word's saves

const elements = (n) => Array.from(n.childNodes).filter((c) => c.nodeType === 1);

/** A paragraph as tokens, each character of its text with its revisions and element, bold marked, an emoji's element one token. */
function tokensOf(p) {
  const out = [];
  const items = (nodes) => {
    const one = [];
    for (const c of nodes) {
      if (c.namespaceURI === W && (c.localName === 't' || c.localName === 'delText')) for (const ch of c.textContent) one.push(`${c.localName}:${ch}`);
      else if (c.namespaceURI === SE && c.localName === 'symEx') one.push(`symEx:${c.getAttributeNS(SE, 'char')}`);
      else if (c.namespaceURI === MC && c.localName === 'AlternateContent') one.push(`ac{${elements(c).map((b) => `${b.localName}(${items(elements(b)).join(' ')})`).join(' ')}}`);
    }
    return one;
  };
  const visit = (nodes, revision) => {
    for (const c of nodes) {
      if (c.namespaceURI !== W) continue;
      if (c.localName === 'r') {
        const rPr = elements(c).find((k) => k.localName === 'rPr');
        const bold = rPr !== undefined && elements(rPr).some((k) => k.localName === 'b');
        for (const t of items(elements(c))) out.push(`${revision}${t}${bold ? ' +b' : ''}`);
      } else if (['ins', 'del', 'moveFrom', 'moveTo'].includes(c.localName)) visit(elements(c), `${revision}${c.localName}/`);
      else if (['hyperlink', 'smartTag', 'customXml'].includes(c.localName)) visit(elements(c), revision);
    }
  };
  visit(elements(p), '');
  return out.join(' | ');
}

const bodyParagraphs = (bytes) => {
  const doc = parseXml(strFromU8(unzipSync(bytes)['word/document.xml']));
  return elements(doc.getElementsByTagNameNS(W, 'body')[0]).filter((c) => c.localName === 'p');
};

// Word's normalising of what it opened, in paragraphs no write touched (each save, every job): it writes each code of a
// two-code Choice as an element of its own (symex1's measure), rewrites a Fallback from its Choice ("#" in paragraph 3),
// writes the bare form in its own (e02), and a deleted emoji's Fallback w:t as w:delText (e03's paragraph 3). This
// package writes each as it read it, as CR-010 keeps a kept element.
const NORMALISED = {
  'em-read.docx': [2, 3],
  'em-bare.docx': [1],
  'em-tracked.docx': [3],
};

for (const round of ROUNDS) {
  for (const job of round.build.JOBS) {
    const input = round.inputName(job);
    test(`CR-040 ${round.name}: ${job[0]}'s save here is Word's save, paragraph for paragraph, but Word's normalising`, async () => {
      const pkg = await WordprocessingMLPackage.load(await round.inputOf(input));
      await runScript(round.build.scriptOf(job), pkg);
      const ours = bodyParagraphs(await pkg.save()).map(tokensOf);
      const word = bodyParagraphs(read(`${round.results}/${job[0]}.${input.replace('.docx', '.word.docx')}`)).map(tokensOf);
      assert.equal(ours.length, word.length);
      const differ = ours.flatMap((o, i) => (o === word[i] ? [] : [i]));
      // e08 and e09 resolve paragraph 3 too, so Word's normalising of it is gone with the resolution
      const normalised = ['e08-reject-all', 'e09-accept-all'].includes(job[0]) ? [] : NORMALISED[input];
      assert.deepEqual(differ, normalised, `${job[0]}: ${differ.map((i) => `\n  p${i} Word ${word[i]}\n  p${i} ours ${ours[i]}`).join('')}`);
    });
  }
}

test("CR-040 D5 (a): an inserted emoji is plain text; Word's run boundaries and e11's w:rPrChange pinned", async () => {
  for (const tracked of [false, true]) {
    const job = phase0.JOBS.find((j) => j[0] === (tracked ? 'e11-insert-tracked' : 'e10-insert'));
    const pkg = await WordprocessingMLPackage.load(await phase0.inputOf('em-read.docx'));
    await runScript(phase0.scriptOf(job), pkg);
    const ours = serializeXml(bodyParagraphs(await pkg.save())[6]);
    const word = serializeXml(bodyParagraphs(read(`results/${job[0]}.em-read.word.docx`))[6]);
    // Word puts the emoji in a run of its own, with no properties; this package extends the w:t it is typed after, and
    // tracked writes a plain w:ins of its own
    assert.match(word, new RegExp(`<w:t>\\[</w:t></w:r>${tracked ? '<w:ins [^>]*>' : ''}<w:r [^>]*>(<w:rPr>.*</w:rPr>)?<w:t>${GRIN}</w:t></w:r>`));
    assert.match(ours, tracked ? new RegExp(`<w:ins [^>]*><w:r><w:t>${GRIN}</w:t></w:r></w:ins>`) : new RegExp(`<w:t[^>]*>\\[${GRIN}</w:t>`));
    // tracked, Word records a change from Segoe UI Emoji to no font the inserted text never had; this package doesn't
    assert.equal(/<w:rPrChange/.test(word), tracked);
    assert.doesNotMatch(ours, /<w:rPrChange/);
    assert.doesNotMatch(ours, /symEx/);
  }
});

test('CR-040 D2 (a): a delete, a replace and bold over a span holding an emoji take its run element whole, by both load routes', async () => {
  for (const [route, options] of ROUTES) {
    const pkg = await WordprocessingMLPackage.load(await phase0.inputOf('em-read.docx'), options);
    const body = await pkg.getBody();
    const [, p1, p2, , p4] = body.paragraphs;
    p1.search('[12]')[0].delete();
    assert.equal(p1.text, '', route);
    p2.getRange('Whole').font.bold = true;
    p4.search('b12c')[0].insertText('Z', 'Replace');
    assert.equal(p4.text, 'a12Z', route);
    const paragraphs = bodyParagraphs(await pkg.save()).map(tokensOf);
    assert.equal(paragraphs[1], '', route);
    assert.ok(paragraphs[2].split(' | ').every((t) => t.endsWith(' +b')), `${route}: ${paragraphs[2]}`);
    assert.equal(paragraphs[4].split(' | ').filter((t) => /symEx/.test(t)).length, 1, route);
  }
  // a hidden run in the emoji's place was the only kind deleted before; the emoji now goes as it does
  const pkg = await pkgOf(emojiRun());
  const p = (await pkg.getBody()).paragraphs[0];
  p.getRange('Content').delete();
  assert.doesNotMatch(await documentXml(pkg), /symEx|AlternateContent/);
  assert.ok(isSymEx({ name: { localPart: 'symEx', namespaceURI: SE } }));
});

// ------------------------------------------------------------------ section 6.2: a range's edges and an insertion point

test("CR-040 section 6.2: a range's edge inside an emoji widens to take it whole, by both load routes and in the bare form", async () => {
  for (const [route, options] of ROUTES) {
    const body = await (await WordprocessingMLPackage.load(await phase0.templateOf('em-read.docx'), options)).getBody();
    const [p0, p1, p2, p3] = body.paragraphs;
    const span = (r) => `[${r.start},${r.end}) ${JSON.stringify(r.text)}`;
    assert.equal(p1.text, '[12]', route);
    assert.equal(span(new Range(p1, 2, 3)), '[1,3) "12"', route);
    assert.equal(span(new Range(p1, 1, 2)), '[1,3) "12"', route);
    assert.equal(span(new Range(p1, 2, 4)), '[1,4) "12]"', route);
    assert.equal(span(new Range(p1, 0, 2)), '[0,3) "[12"', route);
    assert.equal(span(new Range(p1, 1, 3)), '[1,3) "12"', `${route}: edges at the emoji's own are left`);
    // a two-code Choice is one "1212" kept; a resolving load makes its codes two elements of the run, two emoji
    assert.equal(span(new Range(p2, 2, 3)), options.mcePreprocess ? '[1,3) "12"' : '[1,5) "1212"', route);
    assert.equal(span(new Range(p2, 2, 4)), '[1,5) "1212"', route);
    // a collapsed range inside one is left as it is, an insertion point (refused below)
    assert.equal(span(new Range(p1, 2, 2)), '[2,2) ""', route);
    // across paragraphs each edge in its own paragraph
    const across = new Range(p1, 2, 2, false, false, p3);
    assert.deepEqual([across.start, across.end, across.text], [1, 3, '12]\r[1212]\r[12'], route);
    // a paragraph holding no emoji is untouched
    assert.equal(span(new Range(p0, 2, 3)), '[2,3) "r"', route);
  }
  const bare = (await (await WordprocessingMLPackage.load(await phase0.templateOf('em-bare.docx'))).getBody()).paragraphs[1];
  assert.equal(bare.text, '[12]');
  assert.deepEqual([new Range(bare, 2, 3).start, new Range(bare, 2, 3).end], [1, 3], "a w16se:symEx as the run's own child");
});

test('CR-040 section 6.2: a write over a widened range takes the emoji whole and lands where it stood', async () => {
  for (const [route, options] of ROUTES) {
    const load = async () => (await (await WordprocessingMLPackage.load(await phase0.templateOf('em-read.docx'), options)).getBody()).paragraphs[1];
    let p = await load();
    const r = new Range(p, 2, 3).insertText('X', 'Replace');
    assert.deepEqual([p.text, r.start, r.end, r.text], ['[X]', 1, 2, 'X'], `${route}: 5458739 wrote "[]X"`);
    p = await load();
    new Range(p, 2, 3).delete();
    assert.equal(p.text, '[]', route);
    p = await load();
    new Range(p, 2, 4).delete();
    assert.equal(p.text, '[', route);
  }
});

test('CR-002 section 68: text put between the two emoji a resolving load makes of a two-code Choice lands between them', async () => {
  for (const track of [false, true]) {
    const pkg = await WordprocessingMLPackage.load(await phase0.templateOf('em-read.docx'), { mcePreprocess: true });
    if (track) pkg.changeTrackingMode = 'TrackAll';
    const p = (await pkg.getBody()).paragraphs[2];
    assert.equal(p.text, '[1212]');
    const r = new Range(p, 3, 3).insertText('x', 'Before');
    assert.deepEqual([p.text, r.start, r.end, r.text], ['[12x12]', 3, 4, 'x'], `${track ? 'tracked' : 'untracked'}: 1c298b4 wrote "[x1212]"`);
  }
});

test("CR-040 section 6.2: Paragraph's span primitives widen a span cutting an emoji as a Range does, tracked or not", async () => {
  for (const [route, options] of ROUTES) {
    const load = async (track) => {
      const pkg = await WordprocessingMLPackage.load(await phase0.templateOf('em-read.docx'), options);
      if (track) pkg.changeTrackingMode = 'TrackAll';
      return (await pkg.getBody()).paragraphs[1];
    };
    const span = (r) => `[${r.start},${r.end}) ${JSON.stringify(r.text)}`;
    let p = await load();
    assert.equal(span(p.splice(2, 3, 'X')), '[1,2) "X"', `${route}: 5458739 wrote "[]X"`);
    assert.equal(p.text, '[X]', route);
    p = await load();
    assert.equal(span(p.splice(2, 4, 'X')), '[1,2) "X"', `${route}: 5458739 returned [2,3) ""`);
    assert.equal(p.text, '[X', route);
    p = await load();
    p.splice(2, 3, '');
    assert.equal(p.text, '[]', route);
    // tracked, the deletion's isolate used to meet splitAt's refusal
    p = await load(true);
    p.splice(2, 3, 'X');
    assert.equal(p.text, '[X]', `${route}: tracked`);
    p = await load();
    p.splitRunsAround(2, 3);
    assert.equal(p.text, '[12]', route);
    assert.equal(span(new Range(p, 1, 3)), '[1,3) "12"', route);
  }
});

test('CR-040 section 6.2: an insertion point inside an emoji is refused, InvalidArgument, before anything changes', async () => {
  for (const [route, options] of ROUTES) {
    const pkg = await WordprocessingMLPackage.load(await phase0.templateOf('em-read.docx'), options);
    const p = (await pkg.getBody()).paragraphs[1];
    const before = tokensOf(bodyParagraphs(await pkg.save())[1]);
    const refused = { name: 'InvalidArgument', code: 'InvalidArgument', message: /inside the emoji at \[1, 3\)/ };
    const at = () => new Range(p, 2, 2);
    for (const location of ['Before', 'After', 'Start', 'End', 'Replace']) assert.throws(() => at().insertText('X', location), refused, `${route}: ${location}`);
    assert.throws(() => { at().text = 'X'; }, refused, route);
    assert.throws(() => at().insertParagraph('X', 'Before'), refused, route);
    assert.throws(() => at().insertContentControl(), refused, route);
    await assert.rejects(() => at().insertComment('c'), refused, route);
    await assert.rejects(() => at().insertOoxml(`<w:p xmlns:w="${W}"><w:r><w:t>X</w:t></w:r></w:p>`, 'Before'), refused, route);
    assert.throws(() => p.splitAt(2), { ...refused, message: /^Paragraph\.splitAt: offset 2 is inside the emoji/ }, route);
    pkg.changeTrackingMode = 'TrackAll';
    assert.throws(() => at().insertText('X', 'Start'), refused, `${route}: tracked`);
    pkg.changeTrackingMode = 'Off';
    // nothing changed; an empty write and the places either side of the emoji are taken
    assert.equal(tokensOf(bodyParagraphs(await pkg.save())[1]), before, route);
    at().insertText('', 'Start');
    assert.equal(new Range(p, 3, 3).insertText('X', 'Start').text, 'X', route);
    assert.equal(new Range(p, 1, 1).insertText('Y', 'Start').text, 'Y', route);
    assert.equal(p.text, '[Y12X]', route);
  }
});
