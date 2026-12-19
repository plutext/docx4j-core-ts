// CR-034: an mc:AlternateContent in run properties, read on every read as Word 365 reads it (the port of docx4j CR-091). Word's
// rounds in test/mc-rpr/, each copied unedited with a SHA-1 manifest: docx4j CR-091's symex1 to symex4 and the portfolio's
// mcvanish1 (Word 16.0.20326.20318, 28 November 2026), check 86 (CR-034 D6, the probes built by build.mjs) and docx4j's
// reparts-w1 (docx4j CR-091 section 10.2; both Word 16.0.20326.20440, 20 December 2026). Each source, by both load routes, is
// held to Word's save read by the same route, fact for fact: every run's own properties by character, every mark's, every
// tracked original, and the styles, defaults and levels a probe writes an element or a repeat in. What Word's save normalises,
// and the plain repeats the objects package reads (not this CR's), are pinned. Then mcvanish1 through the readers (docx4j's
// McRunPropertiesTest.wordsMcvanishRound), Word's emoji file saved after an edit, the untouched and the edited save,
// isUnchangedSinceRead, insertOoxml, nothing selected, a nested element's Requires decided where it was written (by the
// resolving load too), and the positions no round has.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { WordprocessingMLPackage, Texts, PlainText, parseXml, preprocessAlternateContent } from '../dist/index.mjs';
import { resolveRunPropertiesAlternateContent } from '../dist/opc/index.mjs';
import { check86Probes, PROBES } from './mc-rpr/build.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const dir = join(here, 'mc-rpr');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const ROUNDS = ['symex', 'mcvanish1', 'reparts-w1'];
const manifests = Object.fromEntries(await Promise.all([...ROUNDS, 'check86'].map(async (r) => [r, JSON.parse(await readFile(join(dir, r, 'manifest.json'), 'utf8'))])));
const bytesOf = async (round, name) => new Uint8Array(await readFile(join(dir, round, name)));
const probes = check86Probes();

/** Every source with Word's save of it: [round, job, source bytes, Word's save]. */
const SOURCES = [
  ...(await Promise.all(ROUNDS.flatMap((round) => manifests[round].files.filter((f) => /^[^.]+\.docx$/.test(f.name)).map(async ({ name }) => {
    const job = name.slice(0, -'.docx'.length);
    return [round, job, await bytesOf(round, name), await bytesOf(round, `${job}.word.docx`)];
  })))),
  ...(await Promise.all(Object.keys(PROBES).map(async (job) => ['check86', job, probes[`${job}.docx`], await bytesOf('check86', `${job}.word.docx`)]))),
];
const ROUTES = [['the default load', {}], ['a resolving load', { mcePreprocess: true }]];

const kids = (e, local) => {
  const out = [];
  for (let c = e.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && (local === undefined || (c.namespaceURI === W && c.localName === local))) out.push(c);
  return out;
};
const isW = (e, local) => e.nodeType === 1 && e.namespaceURI === W && e.localName === local;

/** A w:rPr's properties, its tracked original aside: each child with its attributes, sorted. */
function props(rPr) {
  if (!rPr) return '';
  return kids(rPr).filter((c) => !isW(c, 'rPrChange')).map((c) => {
    const attrs = [];
    for (let i = 0; i < c.attributes.length; i++) {
      const a = c.attributes.item(i);
      if (a.prefix !== 'xmlns' && a.name !== 'xmlns') attrs.push(`${a.localName}=${a.value}`);
    }
    return `${c.prefix ? `${c.prefix}:` : ''}${c.localName}${attrs.length ? `(${attrs.sort().join(' ')})` : ''}`;
  }).sort().join(' ');
}
const withOriginal = (rPr) => {
  const change = rPr && kids(rPr, 'rPrChange')[0];
  return props(rPr) + (change ? ` || original: ${props(kids(change, 'rPr')[0])}` : '');
};
const W16SE = 'http://schemas.microsoft.com/office/word/2015/wordml/symex';
/**
 * A run's text: its w:t, and a w16se:symEx's character, read once from a kept pair: the Choice's symEx where it holds one (Word
 * rewrites its Fallback's text on a save), else the Fallback's.
 */
function runText(r) {
  let text = '';
  const walk = (e) => {
    for (const c of kids(e)) {
      if (c.namespaceURI === MC && c.localName === 'AlternateContent') {
        const symEx = [...c.getElementsByTagNameNS(W16SE, 'symEx')].filter((s) => s.parentNode.localName === 'Choice');
        if (symEx.length > 0) for (const s of symEx) text += String.fromCodePoint(parseInt(s.getAttributeNS(W16SE, 'char'), 16));
        else for (const f of kids(c).filter((b) => b.namespaceURI === MC && b.localName === 'Fallback')) walk(f);
      } else if (c.namespaceURI === W16SE && c.localName === 'symEx') text += String.fromCodePoint(parseInt(c.getAttributeNS(W16SE, 'char'), 16));
      else if (isW(c, 't')) text += c.textContent;
      else if (!isW(c, 'rPr')) walk(c);
    }
  };
  walk(r);
  return text;
}
/** Each paragraph's runs by character (adjacent runs alike joined) and its mark, in a story part. */
function storyFacts(root, story, out) {
  const ps = root.getElementsByTagNameNS(W, 'p');
  for (let i = 0; i < ps.length; i++) {
    const p = ps.item(i);
    const segments = [];
    const runs = p.getElementsByTagNameNS(W, 'r');
    for (let j = 0; j < runs.length; j++) {
      const r = runs.item(j);
      const text = runText(r);
      if (!text) continue;
      const key = withOriginal(kids(r, 'rPr')[0]);
      if (segments.length && segments.at(-1).key === key) segments.at(-1).text += text;
      else segments.push({ key, text });
    }
    const label = segments.map((s) => s.text).join('').match(/^\S*/)[0];
    for (const s of segments) out.push(`${story} p${i} [${label}] "${s.text.slice(0, 30)}": ${s.key}`);
    const mark = kids(p, 'pPr').flatMap((pPr) => kids(pPr, 'rPr'))[0];
    if (mark) out.push(`${story} p${i} [${label}] mark: ${withOriginal(mark)}`);
  }
}
/** Whether a source's w:rPr holds an mc:AlternateContent or a child given twice, its original's too. */
function probed(rPr) {
  if (!rPr) return false;
  if (rPr.getElementsByTagNameNS(MC, 'AlternateContent').length > 0) return true;
  const seen = new Set();
  for (const c of kids(rPr)) {
    const key = `${c.namespaceURI} ${c.localName}`;
    if (seen.has(key)) return true;
    seen.add(key);
  }
  const change = kids(rPr, 'rPrChange')[0];
  return change !== undefined && probed(kids(change, 'rPr')[0]);
}
/** The styles, the defaults and the levels whose run properties a part's source probes, each by its fact's key. */
function probedIn(zip) {
  const keys = new Set();
  const xml = (name) => zip[name] && parseXml(strFromU8(zip[name]));
  const styles = xml('word/styles.xml');
  if (styles) {
    const defaults = styles.getElementsByTagNameNS(W, 'rPrDefault').item(0);
    if (defaults && probed(kids(defaults, 'rPr')[0])) keys.add('docDefaults');
    for (const s of styles.getElementsByTagNameNS(W, 'style')) if (probed(kids(s, 'rPr')[0])) keys.add(`style ${s.getAttributeNS(W, 'styleId')}`);
  }
  const numbering = xml('word/numbering.xml');
  if (numbering) [...numbering.getElementsByTagNameNS(W, 'lvl')].forEach((l, i) => { if (probed(kids(l, 'rPr')[0])) keys.add(`lvl ${i}`); });
  return keys;
}
/** What a saved package says: every story's runs and marks, and the probed styles', defaults' and levels' run properties. */
function factsOf(zip, keys) {
  const out = [];
  const xml = (name) => zip[name] && parseXml(strFromU8(zip[name]));
  storyFacts(xml('word/document.xml').documentElement, 'document', out);
  for (const name of Object.keys(zip).filter((n) => /^word\/(header|footer|footnotes|endnotes)\d*\.xml$/.test(n)).sort()) storyFacts(xml(name).documentElement, name.slice(5, -4), out);
  const styles = xml('word/styles.xml');
  if (styles) {
    const defaults = styles.getElementsByTagNameNS(W, 'rPrDefault').item(0);
    if (defaults && keys.has('docDefaults')) out.push(`docDefaults: ${props(kids(defaults, 'rPr')[0])}`);
    for (const s of styles.getElementsByTagNameNS(W, 'style')) {
      const key = `style ${s.getAttributeNS(W, 'styleId')}`;
      if (keys.has(key)) out.push(`${key}: ${withOriginal(kids(s, 'rPr')[0])}`);
    }
  }
  const numbering = xml('word/numbering.xml');
  if (numbering) [...numbering.getElementsByTagNameNS(W, 'lvl')].forEach((l, i) => { if (keys.has(`lvl ${i}`)) out.push(`lvl ${i}: ${props(kids(l, 'rPr')[0])}`); });
  return out;
}
/** A package read by a route, every part unmarshalled, and saved. */
async function readAndSave(bytes, options) {
  const pkg = await WordprocessingMLPackage.load(bytes, options);
  await pkg.unmarshalAll();
  return { pkg, zip: unzipSync(await pkg.save()) };
}
/** Every w:rPr in a saved package that still holds an mc:AlternateContent, as `part: count`. */
function elementsLeft(zip) {
  const left = [];
  for (const [name, bytes] of Object.entries(zip)) {
    if (!name.endsWith('.xml')) continue;
    const n = [...parseXml(strFromU8(bytes)).getElementsByTagNameNS(MC, 'AlternateContent')].filter((ac) => isW(ac.parentNode, 'rPr')).length;
    if (n > 0) left.push(`${name}: ${n}`);
  }
  return left;
}

/**
 * Where a source's facts and Word's save's differ, by either route, as [Word's save's, this package's]: what Word's save
 * normalises, and the plain repeats outside any element, which the objects package reads (CR-022) and this CR leaves.
 */
const KNOWN = {
  // Word's save normalises a style's tracked original: a w:lang added, ProbeChangeZZ's w:sz dropped (section 1)
  'q03-style-rprchange': [[
    'style ProbeChangeW14: w:b || original: w:color(val=FF0000) w:lang(bidi=ar-SA) w:sz(val=40)',
    'style ProbeChangeZZ: w:b || original: w:color(val=0000FF) w:lang(bidi=ar-SA)',
  ], [
    'style ProbeChangeW14: w:b || original: w:color(val=FF0000) w:sz(val=40)',
    'style ProbeChangeZZ: w:b || original: w:color(val=0000FF) w:sz(val=20)',
  ]],
  // V5's plain w:vanish then the branch's w:val="0": the run reads shown either way; Word's save leaves out an off toggle nothing beneath turns on
  'mv01-runs': [[
    'document p6 [V5[vfiveplainthenunhide]] "V5[vfiveplainthenunhide]": ',
  ], [
    'document p6 [V5[vfiveplainthenunhide]] "V5[": ',
    'document p6 [V5[vfiveplainthenunhide]] "vfiveplainthenunhide": w:vanish(val=false)',
    'document p6 [V5[vfiveplainthenunhide]] "]": ',
  ]],
  // R4, bold then bold 0 in a branch: not bold either way, the same normalisation (Word's one run, its fact the label's)
  '86d-repeated': [[], [
    'document p4 [R4] "Sample text R4": w:b(val=false)',
    'document p4 [R4] "]": ',
  ]],
  // Word's save writes a w:cs of Times New Roman into the defaults' w:rFonts where the source gave none (docx4j CR-091 section 10.2's aside)
  'rp2-defaults-plain': [[
    'docDefaults: w:color(val=00B050) w:lang(bidi=ar-SA eastAsia=en-US val=en-AU) w:rFonts(ascii=Courier New cs=Times New Roman eastAsia=MS Mincho hAnsi=Courier New) w:sz(val=22) w:szCs(val=22)',
  ], [
    'docDefaults: w:color(val=00B050) w:lang(bidi=ar-SA eastAsia=en-US val=en-AU) w:rFonts(ascii=Courier New eastAsia=MS Mincho hAnsi=Courier New) w:sz(val=22) w:szCs(val=22)',
  ]],
  'rp3-defaults-branch': [[
    'docDefaults: w:color(val=00B050) w:lang(bidi=ar-SA eastAsia=en-US val=en-AU) w:rFonts(ascii=Courier New cs=Times New Roman eastAsia=MS Mincho hAnsi=Courier New) w:sz(val=22) w:szCs(val=22)',
  ], [
    'docDefaults: w:color(val=00B050) w:lang(bidi=ar-SA eastAsia=en-US val=en-AU) w:rFonts(ascii=Courier New eastAsia=MS Mincho hAnsi=Courier New) w:sz(val=22) w:szCs(val=22)',
  ]],
  // plain repeats, no element: a tracked original's list keeps both copies (T1, T3), and a mark's second w:rFonts replaces the
  // first (T6), where Word merges every one (the objects package's CR-022 reading, which docx4j's CR-079 leaves too; section 9)
  'rp7-tracked': [[
    'document p1 [T1] "Sample text T1": w:i || original: w:color(val=00B050) w:rFonts(ascii=Courier New eastAsia=MS Mincho hAnsi=Courier New)',
    'document p3 [T3] mark: w:i || original: w:color(val=00B050) w:rFonts(ascii=Courier New eastAsia=MS Mincho hAnsi=Courier New)',
    'document p6 [T6] mark: w:color(val=00B050) w:rFonts(ascii=Courier New eastAsia=MS Mincho hAnsi=Courier New)',
  ], [
    'document p1 [T1] "Sample text T1": w:i || original: w:color(val=00B050) w:color(val=FF0000) w:rFonts(ascii=Courier New hAnsi=Courier New) w:rFonts(eastAsia=MS Mincho)',
    'document p3 [T3] mark: w:i || original: w:color(val=00B050) w:color(val=FF0000) w:rFonts(ascii=Courier New hAnsi=Courier New) w:rFonts(eastAsia=MS Mincho)',
    'document p6 [T6] mark: w:color(val=00B050) w:rFonts(eastAsia=MS Mincho)',
  ]],
};

test("Word's rounds are as their manifests have them, and check 86's probes build byte for byte", async () => {
  for (const round of [...ROUNDS, 'check86']) {
    for (const { name, sha1 } of manifests[round].files) assert.equal(createHash('sha1').update(await bytesOf(round, name)).digest('hex'), sha1, `${round}/${name}`);
  }
  for (const { input, sha1 } of manifests.check86.inputFiles) assert.equal(createHash('sha1').update(probes[input]).digest('hex'), sha1, input);
  assert.equal(SOURCES.length, 11 + 2 + 7 + 6);
});

test("each source, by both load routes, reads as Word's save read the same way, fact for fact, but what is pinned", async () => {
  let facts = 0;
  for (const [round, job, source, word] of SOURCES) {
    const keys = probedIn(unzipSync(source));
    for (const [route, options] of ROUTES) {
      const theirs = factsOf((await readAndSave(word, options)).zip, keys);
      const ours = factsOf((await readAndSave(source, options)).zip, keys);
      const onlyTheirs = theirs.filter((f) => !ours.includes(f));
      const onlyOurs = ours.filter((f) => !theirs.includes(f));
      assert.deepEqual([onlyTheirs, onlyOurs], KNOWN[job] ?? [[], []], `${round}/${job} by ${route}`);
      facts += theirs.length;
    }
  }
  // every run of every probe and the positions besides: a count that moves says a probe's facts changed
  assert.equal(facts, 2 * 367);
});

test('no source holds an element in a w:rPr once read, by either route, and none reports part.skipped; check 86\'s N5 selects nothing', async () => {
  for (const [round, job, source, word] of SOURCES) {
    for (const [route, options] of ROUTES) {
      for (const [which, bytes] of [['source', source], ["Word's save", word]]) {
        const { pkg, zip } = await readAndSave(bytes, options);
        assert.deepEqual(elementsLeft(zip), [], `${round}/${job} ${which} by ${route}`);
        const codes = pkg.warnings.map((w) => w.code).filter((c) => c !== 'mce.branches_differ');
        assert.deepEqual(codes, which === 'source' && job === '86a-nested-select' ? ['mce.nothing_selected'] : [], `${round}/${job} ${which} by ${route}`);
      }
    }
  }
});

test("mcvanish1 through the text model, Paragraph.text and Body.text: Word's hiding and capitals from the branch it reads (docx4j's wordsMcvanishRound)", async () => {
  for (const [, options] of ROUTES) {
    const runs = await WordprocessingMLPackage.load(await bytesOf('mcvanish1', 'mv01-runs.docx'), options);
    assert.equal(PlainText.of(await Texts.of(runs)), 'mcvanish1 mv01-runs\nV0[]\nV1[]\nV2[vtwofallbackhides]\nV3[vthreezzchoicehides]\nV4[]\nV5[vfiveplainthenunhide]\nV6[]\n'
      + 'C0[CZEROPLAINCAPS]\nC1[CONECHOICECAPS]\nC2[ctwofallbackcaps]\nC3[cthreezzchoicecaps]\nC4[CFOURZZFALLBACKCAPS]\n'
      + 'K0[kzeroplainsmallcaps]\nK1[konechoicesmallcaps]\nK2[ktwofallbacksmallcaps]\nN1[nonechoicewhitetiny]\nEND\n');
    assert.ok(PlainText.of(await Texts.of(runs, { small_caps: 'upper' })).includes('K0[KZEROPLAINSMALLCAPS]\nK1[KONECHOICESMALLCAPS]\nK2[ktwofallbacksmallcaps]\n'));
    // Office JS's Paragraph.text leaves hidden runs out and keeps the stored case
    const body = await runs.getBody();
    assert.deepEqual(body.paragraphs.slice(1, 8).map((p) => p.text), ['V0[]', 'V1[]', 'V2[vtwofallbackhides]', 'V3[vthreezzchoicehides]', 'V4[]', 'V5[vfiveplainthenunhide]', 'V6[]']);
    assert.ok(body.text.includes('\rV0[]\rV1[]\rV2[vtwofallbackhides]\rV3[vthreezzchoicehides]\rV4[]\rV5[vfiveplainthenunhide]\rV6[]\rC0[czeroplaincaps]\r'));
    const marks = await WordprocessingMLPackage.load(await bytesOf('mcvanish1', 'mv02-marks-styles.docx'), options);
    assert.equal(PlainText.of(await Texts.of(marks)), 'mcvanish1 mv02-marks-styles\nM0-before\nM0-after\nM1-before\nM1-after\nM2-before\n\nM2-after\nM3-before\n\nM3-after\n'
      + 'S1[]\nS2[stwocharstylezz]\nS3-before\nS3-after\nS4[SFOURCHARSTYLECAPS]\nEND\n');
    assert.deepEqual((await marks.getBody()).paragraphs.filter((p) => /^S\d\[/.test(p.text)).map((p) => p.text), ['S1[]', 'S2[stwocharstylezz]', 'S4[sfourcharstylecaps]']);
  }
});

test("Word's emoji file: every emoji run's w:rFonts is the Choice's, nothing skipped, and a save after an edit is written with the run-level pairs kept", async () => {
  const pkg = await WordprocessingMLPackage.load(await bytesOf('symex', 's03-read-choice.word.docx'));
  const body = await pkg.getBody();
  const document = await pkg.getMainDocumentPart().getContents();
  const fonts = [];
  const visit = (o) => {
    if (o === null || typeof o !== 'object') return;
    if (Array.isArray(o)) { o.forEach(visit); return; }
    if (o.TYPE_NAME === 'org_docx4j_wml.R' && o.rPr?.rFonts) fonts.push([o.rPr.rFonts.ascii, o.rPr.rFonts.hAnsi, o.rPr.rFonts.eastAsia, o.rPr.rFonts.cs].join(' / '));
    for (const [k, v] of Object.entries(o)) if (k !== 'PARENT') visit(v);
  };
  visit(document.body);
  assert.deepEqual(fonts, Array(7).fill('Segoe UI Emoji / Segoe UI Emoji / Segoe UI Emoji / Segoe UI Emoji'));
  assert.deepEqual(pkg.getMainDocumentPart().warnings.filter((w) => w.code === 'part.skipped'), []);
  body.paragraphs[0].insertParagraph('added', 'After');
  const saved = unzipSync(await pkg.save());
  assert.deepEqual([pkg.lastSave.lost, pkg.lastSave.dropped], [[], []]);
  assert.deepEqual(elementsLeft(saved), []);
  const xml = strFromU8(saved['word/document.xml']);
  // the run-level w16se:symEx pairs, which CR-010 keeps, are written as read
  assert.equal(xml.match(/<mc:AlternateContent>/g)?.length, 7);
  assert.equal(xml.match(/<w:rFonts w:ascii="Segoe UI Emoji"/g)?.length, 7);
  assert.equal(xml.match(/Wingdings/g)?.length, 1, "F's symEx keeps its font; its run's Fallback, Wingdings, isn't read");
});

test('an untouched save copies every part as written, the element kept, after reads by the text model and the readers', async () => {
  const source = await bytesOf('mcvanish1', 'mv02-marks-styles.docx');
  const pkg = await WordprocessingMLPackage.load(source);
  await Texts.of(pkg);
  await pkg.getPropertyResolver();
  const before = unzipSync(source);
  const after = unzipSync(await pkg.save());
  for (const name of ['word/document.xml', 'word/styles.xml']) {
    assert.deepEqual(after[name], before[name], name);
    assert.ok(strFromU8(after[name]).includes('<mc:AlternateContent'), name);
  }
});

test('an edited save writes each selected branch plainly, no element left in any w:rPr, nothing lost, and reads as before the edit', async () => {
  for (const name of ['mv01-runs.docx', 'mv02-marks-styles.docx']) {
    const source = await bytesOf('mcvanish1', name);
    const pkg = await WordprocessingMLPackage.load(source);
    const text = PlainText.of(await Texts.of(pkg));
    (await pkg.getBody()).paragraphs.at(-1).insertParagraph('ADDED', 'After');
    await pkg.unmarshalAll();
    const saved = await pkg.save();
    assert.deepEqual(elementsLeft(unzipSync(saved)), [], name);
    assert.deepEqual([pkg.lastSave.lost, pkg.lastSave.dropped], [[], []], name);
    assert.equal(PlainText.of(await Texts.of(await WordprocessingMLPackage.load(saved))), `${text}ADDED\n`, name);
  }
});

test('isUnchangedSinceRead agrees: a part read and not changed is unchanged, one edited is not', async () => {
  const pkg = await WordprocessingMLPackage.load(await bytesOf('mcvanish1', 'mv02-marks-styles.docx'));
  await pkg.unmarshalAll();
  const main = pkg.getMainDocumentPart();
  assert.equal(await main.isUnchangedSinceRead(), true);
  assert.equal(await main.styleDefinitionsPart.isUnchangedSinceRead(), true);
  (await pkg.getBody()).paragraphs[0].insertParagraph('ADDED', 'After');
  assert.equal(await main.isUnchangedSinceRead(), false);
});

/** A run whose w:rPr holds `rPr`, in a paragraph of its own. */
const runWith = (rPr, text = 'x') => `<w:p><w:r><w:rPr>${rPr}</w:rPr><w:t>${text}</w:t></w:r></w:p>`;
/** An element; `ns` declares its prefixes on it. */
const ac = (choices, fallback, ns = '') => `<mc:AlternateContent${ns}>${choices.map(([req, body]) => `<mc:Choice Requires="${req}">${body}</mc:Choice>`).join('')}`
  + `${fallback === undefined ? '' : `<mc:Fallback>${fallback}</mc:Fallback>`}</mc:AlternateContent>`;
/** `x14`, a prefix no part declares, for WordprocessingML 2010: declared only on the outer element. */
const X14 = ` xmlns:mc="${MC}" xmlns:x14="${W14}"`;
const color = (v) => `<w:color w:val="${v}"/>`;
const GREEN = '00B050', BLUE = '0070C0', PURPLE = '7030A0', RED = 'FF0000';
const NESTED = ac([['x14', ac([['x14', color(GREEN)]], color(BLUE))]], color(PURPLE), X14);

/** A package of a main part holding `body`, and a styles and a numbering part where given. */
function docxOf(body, { styles, numbering } = {}) {
  const ct = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const parts = [['styles', styles], ['numbering', numbering]].filter(([, xml]) => xml !== undefined);
  return zipSync({
    '[Content_Types].xml': strToU8('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + `<Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${ct}.document.main+xml"/>`
      + parts.map(([n]) => `<Override PartName="/word/${n}.xml" ContentType="${ct}.${n}+xml"/>`).join('') + '</Types>'),
    '_rels/.rels': strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`),
    'word/_rels/document.xml.rels': strToU8(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${parts.map(([n], i) => `<Relationship Id="rId${i + 1}" Type="${R}/${n}" Target="${n}.xml"/>`).join('')}</Relationships>`),
    'word/document.xml': strToU8(`<w:document xmlns:w="${W}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>${body}</w:body></w:document>`),
    ...Object.fromEntries(parts.map(([n, xml]) => [`word/${n}.xml`, strToU8(`<w:${n} xmlns:w="${W}">${xml}</w:${n}>`)])),
  });
}
/** The saved main part's w:rPr elements, each as its properties with its original. */
async function savedRunProperties(bytes, options = {}) {
  const { zip } = await readAndSave(bytes, options);
  const doc = parseXml(strFromU8(zip['word/document.xml']));
  return [...doc.getElementsByTagNameNS(W, 'rPr')].filter((r) => !isW(r.parentNode, 'rPrChange')).map(withOriginal);
}

test("insertOoxml: a fragment's element is read as on load, a nested one's Requires where it was written, and a pkg:package's too", async () => {
  const pkg = await WordprocessingMLPackage.createPackage();
  await pkg.body.insertOoxml(runWith(NESTED, 'nested') + runWith(ac([['w14', color(RED)]], color(BLUE))), 'End');
  const saved = unzipSync(await pkg.save());
  assert.deepEqual(elementsLeft(saved), []);
  const xml = strFromU8(saved['word/document.xml']);
  assert.ok(xml.includes(`<w:color w:val="${GREEN}"/></w:rPr><w:t>nested</w:t>`), xml);
  assert.ok(xml.includes(`<w:color w:val="${RED}"/></w:rPr><w:t>x</w:t>`), xml);
  // the flat OPC route reads a package, whose parts are read as any
  const source = await WordprocessingMLPackage.createPackage();
  source.body.insertParagraph('MARKER', 'End');
  const flatOpc = (await source.saveFlatOpc()).replace(/<w:r>(<w:t>MARKER<\/w:t>)/, `<w:r><w:rPr>${NESTED}</w:rPr>$1`);
  assert.ok(flatOpc.includes('x14'));
  await pkg.body.insertOoxml(flatOpc, 'End');
  assert.deepEqual(elementsLeft(unzipSync(await pkg.save())), []);
  assert.ok(strFromU8(unzipSync(await pkg.save())['word/document.xml']).includes(`<w:color w:val="${GREEN}"/></w:rPr><w:t>MARKER</w:t>`));
});

test('an element that selects nothing is removed, with mce.nothing_selected on the part, by both routes, and in the text model', async () => {
  for (const [route, options] of ROUTES) {
    const pkg = await WordprocessingMLPackage.load(docxOf(runWith(`<w:b/>${ac([['zz', color(GREEN)]], undefined, ` xmlns:mc="${MC}" xmlns:zz="urn:zz"`)}`, 'gone')), options);
    await pkg.unmarshalAll();
    assert.deepEqual(pkg.warnings.map(({ code, namespaces, removed, root }) => ({ code, namespaces, removed, root })),
      [{ code: 'mce.nothing_selected', namespaces: ['urn:zz'], removed: true, root: false }], route);
    assert.deepEqual(await savedRunProperties(await pkg.save()), ['w:b'], route);
    assert.deepEqual((await Texts.of(pkg)).warnings.filter((w) => w.kind === 'mce.nothing_selected').map((w) => [w.address, w.detail]),
      [[undefined, 'urn:zz']], route);
  }
});

test('a nested element\'s Requires is decided where it was written, by the run-properties pass and by the resolving load (CR-034 section 2.2)', async () => {
  // check 86's N1 with a prefix no part declares: the inner Choice's x14 is declared only on the outer element
  for (const [route, options] of ROUTES) assert.deepEqual(await savedRunProperties(docxOf(runWith(NESTED)), options), [`w:color(val=${GREEN})`], route);
  // a w:rPrChange in the branch, its own w:rPr's element requiring the prefix the outer element declares: read after the outer
  // one's content moved, by the reading recorded before the move
  const original = `<w:rPrChange w:id="1" w:author="A" w:date="2026-12-20T00:00:00Z"><w:rPr>${ac([['x14', color(GREEN)]], color(BLUE))}</w:rPr></w:rPrChange>`;
  for (const [route, options] of ROUTES) {
    assert.deepEqual(await savedRunProperties(docxOf(runWith(ac([['x14', `<w:i/>${original}`]], '<w:u w:val="single"/>', X14))), options),
      [`w:i || original: w:color(val=${GREEN})`], route);
  }
  // the resolving load's own pass, where the elements are content: the inner Choice taken, not its Fallback
  const run = (t) => `<w:r><w:t>${t}</w:t></w:r>`;
  const nestedRuns = ac([['x14', ac([['x14', run('green')]], run('blue'))]], run('purple'), X14);
  const doc = parseXml(`<w:document xmlns:w="${W}"><w:body><w:p>${nestedRuns}</w:p></w:body></w:document>`);
  assert.equal(preprocessAlternateContent(doc).resolved, 2);
  assert.equal(doc.documentElement.textContent, 'green');
  for (const [route, options] of ROUTES) {
    const pkg = await WordprocessingMLPackage.load(docxOf(`<w:p>${nestedRuns}</w:p>`), options);
    assert.equal((await pkg.getBody()).paragraphs[0].text, 'green', route);
    assert.equal(PlainText.of(await Texts.of(pkg)), 'green\n', route);
  }
});

test("a property the branch gives twice is put once, a w:rFonts merged, and a tracked original's own items are left as written (docx4j CR-091 section 10.2)", async () => {
  const fonts = '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:rFonts w:eastAsia="MS Mincho"/>';
  const merged = 'w:rFonts(ascii=Courier New eastAsia=MS Mincho hAnsi=Courier New)';
  const change = (rPr) => `<w:i/><w:rPrChange w:id="1" w:author="A" w:date="2026-12-20T00:00:00Z"><w:rPr>${rPr}</w:rPr></w:rPrChange>`;
  const W14NS = ` xmlns:mc="${MC}" xmlns:w14="${W14}"`;
  const cases = [
    // a mark: a branch's w:rFonts merged over a plain one before it, which the objects package alone would replace
    [`<w:p><w:pPr><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>${ac([['w14', '<w:rFonts w:eastAsia="MS Mincho"/>']], '', W14NS)}</w:rPr></w:pPr></w:p>`, [merged]],
    // a run: the same, and twice in the branch, by both
    [runWith(`<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/>${ac([['w14', '<w:rFonts w:eastAsia="MS Mincho"/>']], '', W14NS)}`), [merged]],
    [runWith(ac([['w14', fonts + color(RED) + color(GREEN)]], color(BLUE), W14NS)), [`w:color(val=${GREEN}) ${merged}`]],
    // a tracked original: the branch's repeats put once, in the later's place
    [runWith(change(ac([['w14', fonts + color(RED) + color(GREEN)]], color(BLUE), W14NS))), [`w:i || original: w:color(val=${GREEN}) ${merged}`]],
    // and its own items, outside the element, left as written
    [runWith(change(color(RED) + ac([['w14', color(GREEN)]], color(BLUE), W14NS))), [`w:i || original: w:color(val=${GREEN}) w:color(val=${RED})`]],
  ];
  for (const [route, options] of ROUTES) {
    for (const [body, expected] of cases) assert.deepEqual(await savedRunProperties(docxOf(body), options), expected, `${route}: ${body}`);
  }
});

test('every run properties container: a math run\'s, a control\'s, a level\'s, a style\'s and the defaults\'', async () => {
  const W14NS = ` xmlns:mc="${MC}" xmlns:w14="${W14}"`;
  const branch = ac([['w14', color(GREEN)]], color(BLUE), W14NS);
  const body = `<w:p><m:oMath><m:r><w:rPr>${branch}</w:rPr><m:t>x</m:t></m:r></m:oMath></w:p>`
    + `<w:sdt><w:sdtPr><w:rPr>${branch}</w:rPr></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>`;
  const styles = `<w:docDefaults><w:rPrDefault><w:rPr>${branch}</w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="character" w:styleId="C"><w:rPr>${branch}</w:rPr></w:style>`;
  const numbering = `<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:rPr>${branch}</w:rPr></w:lvl></w:abstractNum>`;
  for (const [route, options] of ROUTES) {
    const { pkg, zip } = await readAndSave(docxOf(body, { styles, numbering }), options);
    assert.deepEqual(elementsLeft(zip), [], route);
    assert.deepEqual(pkg.warnings.filter((w) => w.code === 'part.skipped'), [], route);
    for (const name of ['word/document.xml', 'word/styles.xml', 'word/numbering.xml']) {
      const rPrs = [...parseXml(strFromU8(zip[name])).getElementsByTagNameNS(W, 'rPr')].map(props);
      assert.deepEqual(rPrs, rPrs.map(() => `w:color(val=${GREEN})`), `${route}: ${name}`);
      assert.ok(rPrs.length >= 1, name);
    }
  }
});

test('the pass on its own: a part whose root is not WordprocessingML\'s is left alone, and an element elsewhere than a w:rPr is the hook\'s', () => {
  const foreign = parseXml(`<a:root xmlns:a="urn:a" xmlns:w="${W}"><w:rPr>${NESTED}</w:rPr></a:root>`);
  assert.deepEqual(resolveRunPropertiesAlternateContent(foreign), []);
  assert.equal(foreign.getElementsByTagNameNS(MC, 'AlternateContent').length, 2);
  const doc = parseXml(`<w:document xmlns:w="${W}"><w:body><w:p>${ac([['x14', '<w:r><w:t>a</w:t></w:r>']], '', X14)}<w:r><w:rPr>${NESTED}</w:rPr></w:r></w:p></w:body></w:document>`);
  assert.deepEqual(resolveRunPropertiesAlternateContent(doc, '/word/document.xml'), []);
  const left = [...doc.getElementsByTagNameNS(MC, 'AlternateContent')];
  assert.equal(left.length, 1);
  assert.equal(left[0].parentNode.localName, 'p');
  assert.equal(props(doc.getElementsByTagNameNS(W, 'rPr').item(0)), `w:color(val=${GREEN})`);
});
