// CR-025 section 10: what a read skipped is classed by the Word file that measured its shape. `dropped`, Word's own save drops it
// too, so a save of the changed part writes it without and lists it on lastSave.dropped, never refused; `lost`, Word's save keeps
// it or Word won't open the file or nobody measured it, so the save is refused unless checkLossOnSave is off (D14, D15). Held to
// Word check 76's own verdicts: every file Word opened with no message holds no lost item but 76t71, where Word keeps words this
// package drops (CR-026's known difference), and every file Word refused that holds an item holds a lost one.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { OpcPackage, WordprocessingMLPackage, SaveLossException } from '../dist/index.mjs';
import { check76Files } from './fixtures/check76/build.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const EXT = 'urn:docx4j:cr025:ext';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';

// Word 365's refusals in check 76 (test/check76/results.txt): round 1 76e; round 2 "p q r s v x y" and 76o; round 6 76t28; round 8
// 76t46 to 76t49; rounds 9 and 10 76t53, 76t54, 76t55, 76t57, 76t59. Every other file opened with no message.
const REFUSED = new Set(['76e', '76o', '76p', '76q', '76r', '76s', '76v', '76x', '76y', '76t28', '76t46', '76t47', '76t48', '76t49',
  '76t53', '76t54', '76t55', '76t57', '76t59']);
/** Word opened it with no message and kept words this package drops: lost is the class (CR-026 section 5.2). */
const WORD_KEEPS = new Set(['76t71']);
const stemOf = (name) => name.split('-')[0];
const skippedOf = (pkg) => pkg.warnings.filter((w) => w.code === 'part.skipped');

test('CR-025 section 10: the refusals listed are the bridge\'s where it ran (rounds 6 to 11)', () => {
  const dir = join(here, 'check76');
  const results = readdirSync(dir).filter((n) => n.endsWith('-bridge-result.json'));
  assert.ok(results.length >= 45);
  for (const name of results) {
    const { opened } = JSON.parse(readFileSync(join(dir, name), 'utf8'));
    assert.equal(opened === 'refused', REFUSED.has(stemOf(name)), name);
  }
});

test('CR-025 section 10: check 76\'s classes hold to Word\'s verdict on each file', async () => {
  let files = 0;
  for (const f of await check76Files()) {
    files++;
    const stem = stemOf(f.name);
    const pkg = await OpcPackage.load(f.bytes);
    await pkg.unmarshalAll();
    const items = skippedOf(pkg);
    for (const w of items) {
      assert.ok(w.onSave === 'dropped' || w.onSave === 'lost', `${f.name}: ${w.name}`);
      if (w.onSave === 'dropped') assert.ok(typeof w.measured === 'string' && w.measured.length > 0, `${f.name}: a dropped item names what decides it`);
    }
    const lost = items.filter((w) => w.onSave === 'lost');
    if (REFUSED.has(stem)) assert.ok(items.length === 0 || lost.length > 0, `${f.name}: Word refuses it, so what the read skipped is lost`);
    else if (WORD_KEEPS.has(stem)) assert.ok(lost.length > 0, `${f.name}: Word keeps what this package drops`);
    else assert.deepEqual(lost.map((w) => w.name), [], `${f.name}: Word opens it with no message and its save drops the same`);
  }
  assert.equal(files, 98);
});

/** A package whose main part is `body`, with `ext` declared on the root and listed in mc:Ignorable when `ignorable`. */
async function packageOf(body, { ignorable = false, more = '' } = {}) {
  const base = unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  const root = `<w:document xmlns:w="${W}" xmlns:mc="${MC}" xmlns:ext="${EXT}" xmlns:w14="${W14}"${ignorable ? ' mc:Ignorable="ext"' : ''}${more}>`;
  base['word/document.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${root}<w:body>${body}<w:p><w:r><w:t>END</w:t></w:r></w:p></w:body></w:document>`);
  const pkg = await WordprocessingMLPackage.load(zipSync(base));
  await pkg.unmarshalAll();
  return pkg;
}
const classes = (pkg) => skippedOf(pkg).map((w) => [w.name, w.namespace, w.onSave, w.measured ?? null]);

test('CR-025 section 10.3: each row of the table, its class and what decides it', async () => {
  const rows = [
    // an element in a namespace Word doesn't understand: ignorable, Word's save drops it, wherever it stands; not, Word refuses
    ['<w:p><ext:opaque/><w:r><w:t>a</w:t></w:r></w:p>', { ignorable: true }, [['ext:opaque', EXT, 'dropped', '76b']]],
    ['<w:tbl><ext:opaque/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>', { ignorable: true }, [['ext:opaque', EXT, 'dropped', 'mc:Ignorable']]],
    ['<w:p><ext:opaque/><w:r><w:t>a</w:t></w:r></w:p>', {}, [['ext:opaque', EXT, 'lost', '76e']]],
    ['<w:tbl><ext:opaque/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>', {}, [['ext:opaque', EXT, 'lost', null]]],
    // attributes: one in such a namespace, ignorable or not, and an unknown w: one, Word's save drops (76h, 76i, 76j)
    ['<w:p ext:note="1"><w:r><w:t>a</w:t></w:r></w:p>', { ignorable: true }, [['ext:note', EXT, 'dropped', '76h']]],
    ['<w:p ext:note="1"><w:r><w:t>a</w:t></w:r></w:p>', {}, [['ext:note', EXT, 'dropped', '76i']]],
    ['<w:p w:madeUp="1"><w:r><w:t>a</w:t></w:r></w:p>', {}, [['w:madeUp', W, 'dropped', '76j']]],
    // an unknown w: element: read through, its tags Word's reading; a property in w:pPr or w:rPr Word's save drops; a run in a
    // w:rPr or a w:tcPr Word refuses
    ['<w:p><w:madeUp><w:r><w:t>a</w:t></w:r></w:madeUp></w:p>', {}, [['w:madeUp', W, 'dropped', 'REQ-308']]],
    ['<w:p><w:pPr><w:madeUp><w:jc w:val="center"/></w:madeUp></w:pPr><w:r><w:t>a</w:t></w:r></w:p>', {}, [['w:madeUp', W, 'dropped', '76g']]],
    ['<w:p><w:r><w:rPr><w:madeUp><w:b/></w:madeUp></w:rPr><w:t>a</w:t></w:r></w:p>', {}, [['w:madeUp', W, 'dropped', '76t6']]],
    ['<w:p><w:r><w:rPr><w:madeUp><w:r><w:t>b</w:t></w:r></w:madeUp></w:rPr><w:t>a</w:t></w:r></w:p>', {}, [['w:madeUp', W, 'lost', '76t28']]],
    ['<w:tbl><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:madeUp><w:r><w:t>b</w:t></w:r></w:madeUp></w:tcPr><w:p/></w:tc></w:tr></w:tbl>', {}, [['w:madeUp', W, 'lost', '76t48']]],
    // a held w:p with a run after it, which the pass leaves whole: Word refuses it (76t53)
    ['<w:p><w:r><w:t>a</w:t></w:r><w:madeUp><w:p><w:r><w:t>b</w:t></w:r></w:p></w:madeUp><w:r><w:t>c</w:t></w:r></w:p>', {}, [['w:madeUp', W, 'lost', null]]],
    // in an understood namespace that the model lacks (python's 1b): Word's save keeps it
    ['<w:p><w14:madeUp/><w:r><w:t>a</w:t></w:r></w:p>', {}, [['w14:madeUp', W14, 'lost', null]]],
  ];
  for (const [body, options, expected] of rows) assert.deepEqual(classes(await packageOf(body, options)), expected, body);
});

test('CR-025 section 10.3: text an unknown w: element holds is absent in Word\'s reading (REQ-314), so dropped', async () => {
  const text = classes(await packageOf('<w:p><w:madeUp>words</w:madeUp><w:r><w:t>a</w:t></w:r></w:p>'));
  assert.deepEqual(text.find(([name]) => name === 'words'), ['words', null, 'dropped', 'REQ-314']);
  assert.ok(text.every(([, , onSave]) => onSave === 'dropped'));
});

test('CR-025 section 10.3: a changed part holding only what Word\'s save drops is written without it, listed, never refused', async () => {
  const pkg = await packageOf('<w:p><ext:opaque/><w:r><w:t>a</w:t></w:r></w:p>', { ignorable: true });
  (await pkg.getBody()).insertParagraph('ADDED', 'End');
  const saved = strFromU8(unzipSync(await pkg.save())['word/document.xml']);
  assert.match(saved, /ADDED/);
  assert.doesNotMatch(saved, /ext:opaque/);
  assert.deepEqual(pkg.lastSave.dropped.map((w) => w.name), ['ext:opaque']);
  assert.deepEqual(pkg.lastSave.lost, []);
  // and it reloads with nothing skipped
  const again = await OpcPackage.load(await pkg.save());
  await again.unmarshalAll();
  assert.deepEqual(skippedOf(again), []);
});

test('CR-025 section 10.3: a part holding both classes is refused for its lost items alone; with the check off each goes to its list', async () => {
  const body = '<w:p ext:note="1"><w:r><w:t>a</w:t></w:r></w:p><w:p><ext:opaque/><w:r><w:t>b</w:t></w:r></w:p>';
  const pkg = await packageOf(body);
  assert.deepEqual(classes(pkg).map(([name, , onSave]) => [name, onSave]), [['ext:note', 'dropped'], ['ext:opaque', 'lost']]);
  (await pkg.getBody()).insertParagraph('ADDED', 'End');
  await assert.rejects(pkg.save(), (e) => e instanceof SaveLossException && e.losses.length === 1 && e.losses[0].count === 1
    && /onSave lost/.test(e.message));
  pkg.checkLossOnSave = false;
  const saved = strFromU8(unzipSync(await pkg.save())['word/document.xml']);
  assert.doesNotMatch(saved, /ext:/);
  assert.deepEqual(pkg.lastSave.dropped.map((w) => w.name), ['ext:note']);
  assert.deepEqual(pkg.lastSave.lost.map((w) => w.name), ['ext:opaque']);
});

test('CR-025 section 10.3: a part read and not changed is copied byte for byte, whatever its items\' classes', async () => {
  const body = '<w:p ext:note="1"><w:r><w:t>a</w:t></w:r></w:p><w:p><ext:opaque/><w:r><w:t>b</w:t></w:r></w:p>';
  const pkg = await packageOf(body);
  const before = strFromU8(unzipSync(await pkg.save())['word/document.xml']);
  assert.match(before, /ext:note="1"/);
  assert.match(before, /<ext:opaque\/>/);
  assert.deepEqual(pkg.lastSave.dropped, []);
  assert.deepEqual(pkg.lastSave.lost, []);
});

test('CR-025 section 10.3: a w:document inside a w:document, which Word refuses (nd-10), is lost', async () => {
  const base = unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  base['word/document.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}"><w:document><w:body><w:p/></w:body></w:document><w:body><w:p><w:r><w:t>a</w:t></w:r></w:p></w:body></w:document>`);
  const pkg = await WordprocessingMLPackage.load(zipSync(base));
  await pkg.unmarshalAll();
  assert.deepEqual(classes(pkg), [['w:document', W, 'lost', 'nd-10']]);
});

// CR-025 section 11: ISO's password attributes, which the model lacks and Word reads (docx4j CR-088 D4). When the objects package binds
// them (docx4j CR-088 part 1 regenerated), nothing is skipped and these assertions fail: hold the attributes to the round trip instead.
const ISO_PASSWORD = 'w:algorithmName="SHA-512" w:hashValue="AAAA" w:saltValue="BBBB" w:spinCount="100000"';
const ISO_NAMES = ['w:algorithmName', 'w:hashValue', 'w:saltValue', 'w:spinCount'];

/** A created package whose settings part holds `protection` first, not yet read. */
async function protectedBy(protection) {
  const entries = unzipSync(await (await WordprocessingMLPackage.createPackage()).save());
  entries['word/settings.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W}">${protection}<w:zoom w:percent="100"/></w:settings>`);
  return { settings: entries['word/settings.xml'], pkg: await WordprocessingMLPackage.load(zipSync(entries)) };
}

test('CR-025 section 11: a protection element\'s ISO password is lost, not dropped: Word reads it', async () => {
  const lost = ISO_NAMES.map((name) => [name, W, 'lost', 'docx4j CR-088 D4']);
  const rows = [
    [`<w:documentProtection w:edit="readOnly" w:enforcement="1" ${ISO_PASSWORD}/>`, lost],
    [`<w:writeProtection ${ISO_PASSWORD}/>`, lost],
    // an attribute Word doesn't know there is still 76j's
    ['<w:documentProtection w:edit="readOnly" w:madeUp="1"/>', [['w:madeUp', W, 'dropped', '76j']]],
    // the older form, which the model holds
    ['<w:documentProtection w:edit="readOnly" w:enforcement="1" w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:hash="AAAA" w:salt="BBBB"/>', []],
  ];
  for (const [protection, expected] of rows) {
    const { pkg } = await protectedBy(protection);
    await pkg.unmarshalAll();
    assert.deepEqual(classes(pkg), expected, protection);
  }
  // the names mean a password on those two elements alone, and a w:cnfStyle's twelve repeat its w:val, which is kept
  assert.deepEqual(classes(await packageOf('<w:p w:hashValue="AAAA"><w:r><w:t>a</w:t></w:r></w:p>')), [['w:hashValue', W, 'dropped', '76j']]);
  assert.deepEqual(classes(await packageOf('<w:p><w:pPr><w:cnfStyle w:val="100000000000" w:firstRow="1"/></w:pPr></w:p>')), [['w:firstRow', W, 'dropped', '76j']]);
});

test('CR-025 section 11: a password survives an edit to the body, and an edit to the settings part is refused rather than losing it', async () => {
  for (const protection of [`<w:documentProtection w:edit="readOnly" w:enforcement="1" ${ISO_PASSWORD}/>`, `<w:writeProtection ${ISO_PASSWORD}/>`]) {
    const { pkg, settings } = await protectedBy(protection);
    await pkg.unmarshalAll();
    (await pkg.getBody()).insertParagraph('ADDED', 'End');
    const entries = unzipSync(await pkg.save());
    assert.match(strFromU8(entries['word/document.xml']), /ADDED/);
    assert.equal(strFromU8(entries['word/settings.xml']), strFromU8(settings));
    assert.deepEqual([pkg.lastSave.dropped, pkg.lastSave.lost], [[], []]);

    pkg.changeTrackingMode = 'TrackAll'; // w:trackRevisions, in the settings part
    await assert.rejects(pkg.save(), (e) => {
      assert.ok(e instanceof SaveLossException, e.stack);
      assert.deepEqual(e.losses, [{ partName: '/word/settings.xml', kind: 'skipped', count: 4 }]);
      return true;
    });
    pkg.checkLossOnSave = false;
    const written = strFromU8(unzipSync(await pkg.save())['word/settings.xml']);
    assert.match(written, /trackRevisions/);
    assert.doesNotMatch(written, /hashValue/);
    assert.deepEqual(pkg.lastSave.lost.map((w) => w.name), ISO_NAMES);
    assert.deepEqual(pkg.lastSave.dropped, []);
  }
});

// CR-025 section 12: a w:numFmt's w:format, a custom number format, which Word numbers by and keeps (docx4j CR-088 p05). When the objects
// package binds it (docx4j CR-088 part 3 regenerated), nothing is skipped and these fail: hold the format to the round trip instead.
const FORMAT = '<w:numFmt w:val="custom" w:format="001, 002, 003, ..."/>';
const WORD_FORM = `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="w14" xmlns:w14="${W14}">${FORMAT}</mc:Choice><mc:Fallback><w:numFmt w:val="decimal"/></mc:Fallback></mc:AlternateContent>`;

/** A package with a list, its first level's `w:numFmt` replaced by `numFmt`. */
async function numberedBy(numFmt, options) {
  const created = await WordprocessingMLPackage.createPackage();
  const body = await created.getBody();
  await body.insertParagraph('item', 'End').startNewList();
  const entries = unzipSync(await created.save());
  entries['word/numbering.xml'] = strToU8(strFromU8(entries['word/numbering.xml']).replace(/<w:numFmt [^>]*\/>/, numFmt));
  const pkg = await WordprocessingMLPackage.load(zipSync(entries), options);
  const part = [...pkg.parts].find((p) => p.partName.name === '/word/numbering.xml');
  return { pkg, part, source: strFromU8(entries['word/numbering.xml']) };
}
const levelOf = (contents) => (contents.value ?? contents).abstractNum[0].lvl[0];

test('CR-025 section 12: a custom number format is lost, so a changed numbering part is refused by either load', async () => {
  const format = ['w:format', W, 'lost', 'docx4j CR-088 p05'];
  for (const [name, numFmt, options, expected] of [
    ["Word's form, resolved", WORD_FORM, { mcePreprocess: true }, format],
    ["Word's form, kept: skipped whole", WORD_FORM, {}, ['mc:AlternateContent', MC, 'lost', null]],
    ['bare', FORMAT, {}, format],
    ['bare, resolved', FORMAT, { mcePreprocess: true }, format],
  ]) {
    const { pkg, part, source } = await numberedBy(numFmt, options);
    const contents = await part.getContents();
    assert.deepEqual(classes(pkg), [expected], name);

    // a body edit copies the numbering part
    (await pkg.getBody()).insertParagraph('ADDED', 'End');
    assert.equal(strFromU8(unzipSync(await pkg.save())['word/numbering.xml']), source, name);

    levelOf(contents).start.val = 7;
    await assert.rejects(pkg.save(), (e) => {
      assert.ok(e instanceof SaveLossException, e.stack);
      assert.deepEqual(e.losses, [{ partName: '/word/numbering.xml', kind: 'skipped', count: 1 }]);
      return true;
    }, name);
    pkg.checkLossOnSave = false;
    assert.doesNotMatch(strFromU8(unzipSync(await pkg.save())['word/numbering.xml']), /w:format/);
    assert.deepEqual(pkg.lastSave.lost.map((w) => w.name), [expected[0]], name);
  }
  // the name means a number format on a w:numFmt alone
  assert.deepEqual(classes(await packageOf('<w:p w:format="001"><w:r><w:t>a</w:t></w:r></w:p>')), [['w:format', W, 'dropped', '76j']]);
});

test('CR-025 section 12, a known gap: a w:numFmt value the model lacks, with no w:format, is still written as an empty w:numFmt', async () => {
  // Word reads each as decimal and writes w:val="decimal" (docx4j's phase 0 findings, section 3). The value goes as one the type refuses
  // (value.kept.invalid), which the gate doesn't weigh. This asserts the broken output: binding the values is the cure.
  for (const val of ['custom', 'bahtText', 'dollarText']) {
    const { pkg, part } = await numberedBy(`<w:numFmt w:val="${val}"/>`);
    const contents = await part.getContents();
    assert.deepEqual(classes(pkg), [], val);
    assert.deepEqual(part.warnings.map((w) => w.code), ['value.kept.invalid'], val);
    levelOf(contents).start.val = 7;
    assert.match(strFromU8(unzipSync(await pkg.save())['word/numbering.xml']), /<w:numFmt\/>/, val);
  }
});
