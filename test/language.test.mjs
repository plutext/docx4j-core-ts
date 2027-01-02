// CR-042: the language that stands in where a document names none, the names in a date, a styles part added to a
// document with none, the languages of a new document, and letters and numbers in words by a run's language; held to Word 365's round core-ts-language (test/language/).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { formatDate, Inspect, PlainText, Texts, TextOptions, WordprocessingMLPackage, setLogger } from '../dist/index.mjs';
import { formatClock } from '../dist/model/fields/dates.mjs';
import { COMPLEX_SCRIPTS, EAST_ASIAN_SCRIPTS, scriptSlotOf } from '../dist/model/language.mjs';

const here = dirname(fileURLToPath(import.meta.url));
const read = (name) => readFileSync(join(here, 'language', name));
const load = (name) => WordprocessingMLPackage.load(new Uint8Array(read(name)));
const rows = (name) => read(name).toString('utf8').trim().split('\n').map((l) => l.split('\t'));
const NS = 'http://schemas.openxmlformats.org/', W = `${NS}wordprocessingml/2006/main`, REL = `${NS}officeDocument/2006/relationships`;

test('the files are the round\'s, unedited', () => {
  const sums = read('SHA1SUMS').toString().trim().split('\n').map((l) => l.split(/\s+/));
  assert.equal(sums.length, 22);
  for (const [sum, name] of sums) assert.equal(createHash('sha1').update(read(name)).digest('hex'), sum, name);
});

/** `C001 [text]`, by its label; a list item's label in brackets comes before its `C001`. */
function cases(text) {
  const out = new Map();
  for (const m of text.replace(/^\uFEFF/, '').replace(/\r/g, '').matchAll(/^(C\d+) \[(.*?)\]$|^\[(.*?)\] (C\d+)$/gm)) out.set(m[1] ?? m[4], m[1] ? m[2] : m[3]);
  return out;
}
const word = (name) => cases(read(`${name}-word365.txt`).toString('utf8'));
const picturesOf = (file) => rows('cases.tsv').filter(([f]) => f === file).map(([, id, , language, content]) => ({ id, language, content }));

// ----------------------------------------------------------------- a date's names

/** What Word gets wrong here and isn't copied (CR-042 section 13.6): a Croatian month as it is after its day where it stands alone, and Thai in English. */
const THAI = { Monday: 'จันทร์', February: 'กุมภาพันธ์', Feb: 'ก.พ.' };
const CORRECTED = { 'hr-HR': (text) => text.replace(/^veljače/, 'veljača'), 'th-TH': (text) => text.replace(/[A-Z][a-z]+/g, (name) => THAI[name] ?? name) };

test('a date control: all 90 as Word shows them but for the Croatian and Thai it gets wrong, read as they are filled', async () => {
  const pkg = await load('w2-controls.docx');
  await pkg.customXmlParts.load();
  await pkg.customXmlParts.applyBindings();
  const filled = cases(PlainText.of(await Texts.of(pkg, { bindings: 'surface' })));
  const reading = cases(PlainText.of(await Texts.of(await load('w2-controls.docx'))));
  const words = word('w2-controls');
  for (const { id, language, content } of picturesOf('w2-controls')) {
    assert.equal(filled.get(id), CORRECTED[language]?.(words.get(id)) ?? words.get(id), `${language} ${content}`);
    assert.equal(reading.get(id), filled.get(id), `${id}: read as it is filled`);
  }
});

test('a date field: all 90, alike', async () => {
  const pkg = await load('w3-fields.docx');
  pkg.dateTimeZone = 'Australia/Melbourne';                            // a created time is shown in the zone of the Windows that made the text
  const ours = cases(PlainText.of(await Texts.of(pkg, { fields: 'update' })));
  const words = word('w3-fields');
  for (const { id, language, content } of picturesOf('w3-fields')) assert.equal(ours.get(id), CORRECTED[language]?.(words.get(id)) ?? words.get(id), `${language} ${content}`);
});

test('a month is in the form a date has it in only after its day, in a control and a field alike', () => {
  const date = new Date(Date.UTC(2027, 1, 1)), clock = { year: 2027, month: 2, day: 1, hour: 0, minute: 0, second: 0 };
  for (const [language, withDay, alone] of [['pl-PL', 'lutego', 'luty'], ['ru-RU', 'февраля', 'февраль'], ['cs-CZ', 'února', 'únor'], ['uk-UA', 'лютого', 'лютий'],
    ['lt-LT', 'vasario', 'vasaris'], ['el-GR', 'Φεβρουαρίου', 'Φεβρουάριος'], ['fi-FI', 'helmikuu', 'helmikuu'], ['hr-HR', 'veljače', 'veljača'], ['hr-BA', 'veljače', 'veljača'], ['de-DE', 'Februar', 'Februar']]) {
    for (const format of [(p) => formatDate(p, date, language), (p) => formatClock(p, clock, language)]) {
      assert.equal(format('d MMMM yyyy'), `1 ${withDay} 2027`);
      assert.equal(format('dd MMMM'), `01 ${withDay}`);
      assert.equal(format('MMMM d'), `${language === 'lt-LT' ? withDay : alone} 1`);      // Lithuanian on either side
      assert.equal(format('MMMM yyyy'), `${alone} 2027`);
      assert.equal(format('MMMM'), alone);
    }
  }
  // a weekday is no day of the month, and nor is a quoted d
  assert.match(formatDate("dddd 'd' MMMM", date, 'pl-PL'), / d luty$/);
  assert.match(formatClock("dddd 'd' MMMM", clock, 'pl-PL'), / d luty$/);
  // every Greek month alone
  assert.deepEqual(Array.from({ length: 12 }, (_, m) => formatDate('MMMM', new Date(Date.UTC(2027, m, 1)), 'el-GR')), ['Ιανουάριος', 'Φεβρουάριος', 'Μάρτιος', 'Απρίλιος',
    'Μάιος', 'Ιούνιος', 'Ιούλιος', 'Αύγουστος', 'Σεπτέμβριος', 'Οκτώβριος', 'Νοέμβριος', 'Δεκέμβριος']);
});

test('Thai is Thai, where Word has English, and Japanese is English in a control alone', () => {
  const date = new Date(Date.UTC(2027, 1, 1, 15, 5)), clock = { year: 2027, month: 2, day: 1, hour: 15, minute: 5, second: 0 };
  assert.equal(formatDate('dddd, d MMMM yyyy h:mm am/pm', date, 'th-TH'), 'จันทร์, 1 กุมภาพันธ์ 2027 3:05 PM');
  assert.equal(formatClock('dddd, d MMMM yyyy', clock, 'th-TH'), 'จันทร์, 1 กุมภาพันธ์ 2027');
  assert.equal(formatDate('dddd, d MMMM yyyy h:mm am/pm', date, 'ja-JP'), 'Monday, 1 February 2027 3:05 PM');
  assert.equal(formatClock('dddd, d MMMM yyyy', clock, 'ja-JP'), '月曜日, 1 2月 2027');
});

test('a language or a calendar of the machine\'s never shows: a language nobody has names of is English, and Persian\'s months the Gregorian ones', () => {
  const script = `import { formatDate } from ${JSON.stringify(pathToFileURL(join(here, '..', 'dist', 'index.mjs')).href)};
    const d = new Date(Date.UTC(2027, 1, 1)); console.log(JSON.stringify(['ibb-NG', 'xx-XX', 'fa-IR', 'not a tag'].map((l) => formatDate('dddd d MMMM yyyy', d, l))));`;
  const on = (locale) => JSON.parse(execFileSync(process.execPath, ['--input-type=module', '-e', script], { env: { ...process.env, LC_ALL: locale, LANG: locale }, encoding: 'utf8' }));
  const german = on('de_DE.UTF-8');
  assert.deepEqual(german, on('en_AU.UTF-8'));
  assert.deepEqual([german[0], german[1], german[3]], Array(3).fill('Monday 1 February 2027'));
  assert.equal(german[2], 'دوشنبه 1 فوريه 2027');                      // the month with the Arabic yeh, as Word spells it
});

// ----------------------------------------------------------------- pkg.defaultLanguage

const run = (text, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t>${text}</w:t></w:r>`;
const p = (content, pPr = '') => `<w:p>${pPr}${content}</w:p>`;

/** A package of a main document part, with a styles part where its XML is given, a store, and a created date. */
function docx(body, { styles, store, created } = {}) {
  const rels = [], types = [], parts = {};
  const part = (name, xml, type, rel) => {
    parts[name] = xml;
    types.push(`<Override PartName="/${name}" ContentType="${type}"/>`);
    if (rel) rels.push(`<Relationship Id="rId${rels.length + 1}" Type="${REL}/${rel}" Target="/${name}"/>`);
  };
  if (styles) part('word/styles.xml', `<w:styles xmlns:w="${W}">${styles}</w:styles>`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml', 'styles');
  if (store) {
    part('customXml/item1.xml', store, 'application/xml', 'customXml');
    part('customXml/itemProps1.xml', `<ds:datastoreItem ds:itemID="{C0420000-0000-4000-8000-000000000001}" xmlns:ds="${NS}officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>`, 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml');
    parts['customXml/_rels/item1.xml.rels'] = `<Relationships xmlns="${NS}package/2006/relationships"><Relationship Id="rId1" Type="${REL}/customXmlProps" Target="itemProps1.xml"/></Relationships>`;
  }
  if (created) part('docProps/core.xml', `<cp:coreProperties xmlns:cp="${NS}package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">${created}</dcterms:created></cp:coreProperties>`, 'application/vnd.openxmlformats-package.core-properties+xml');
  return zipSync(Object.fromEntries(Object.entries({
    '[Content_Types].xml': `<Types xmlns="${NS}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${types.join('')}</Types>`,
    '_rels/.rels': `<Relationships xmlns="${NS}package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/>${created ? `<Relationship Id="rId2" Type="${NS}package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` : ''}</Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="${NS}package/2006/relationships">${rels.join('')}</Relationships>`,
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, ...parts,
  }).map(([name, xml]) => [name, strToU8(xml)])));
}

const DATE_CONTROL = '<w:p><w:sdt><w:sdtPr><w:id w:val="7"/><w:dataBinding w:xpath="/r[1]/d[1]" w:storeItemID="{C0420000-0000-4000-8000-000000000001}"/><w:date><w:dateFormat w:val="d MMMM yyyy"/></w:date></w:sdtPr><w:sdtContent><w:r><w:t>stale</w:t></w:r></w:sdtContent></w:sdt></w:p>';
const CREATED = `<w:p><w:fldSimple w:instr=" CREATEDATE \\@ &quot;MMMM&quot; ">${run('stale')}</w:fldSimple></w:p><w:p><w:fldSimple w:instr=" CREATEDATE ">${run('stale')}</w:fldSimple></w:p>`;
const EVERY_READER = docx(DATE_CONTROL + CREATED + p(run('istanbul', '<w:caps/>')), { store: '<r><d>2027-05-02</d></r>', created: '2027-05-02T01:02:00Z' });
const SHOWN = {
  'en-US': ['2 May 2027', 'May', '5/2/2027 1:02:00 AM', 'ISTANBUL'],
  'tr-TR': ['2 Mayıs 2027', 'Mayıs', '2.05.2027 01:02:00', 'İSTANBUL'],
};

test('pkg.defaultLanguage: one stand-in for every reader of a document that names no language, and a reading\'s option over it', async () => {
  const open = async (language) => {
    const pkg = await WordprocessingMLPackage.load(EVERY_READER);
    pkg.dateTimeZone = 'UTC';
    if (language) pkg.defaultLanguage = language;
    return pkg;
  };
  const text = async (pkg, options = {}) => PlainText.of(await Texts.of(pkg, { fields: 'update', ...options })).split('\n').filter(Boolean);
  assert.deepEqual(await text(await open()), SHOWN['en-US']);
  assert.deepEqual(await text(await open('tr-TR')), SHOWN['tr-TR']);
  assert.deepEqual(await text(await open(), { default_language: 'tr-TR' }), SHOWN['tr-TR'], 'the option reaches the fields too (L2)');
  assert.deepEqual(await text(await open('tr-TR'), { default_language: 'en-US' }), SHOWN['en-US'], 'given, though it is the default (L3)');
  assert.deepEqual(await text(await open('tr-TR'), { view: 'original' }), SHOWN['tr-TR']);
  assert.equal(TextOptions.of().toMap().default_language, 'en-US');

  // the writers: the fill, setDate and the inspector's comparison
  const pkg = await open('tr-TR');
  await pkg.customXmlParts.load();
  await pkg.customXmlParts.applyBindings();
  const control = (await pkg.getBody()).getContentControls({ types: ['DatePicker'] })[0] ?? (await pkg.getBody()).contentControls[0];
  assert.equal(control.text, '2 Mayıs 2027');
  control.datePickerContentControl.setDate(new Date(Date.UTC(2027, 0, 3)));
  assert.equal(control.text, '3 Ocak 2027');
  const stale = async (language, stored) => {
    const inspected = await WordprocessingMLPackage.load(docx(DATE_CONTROL.replace('stale', stored), { store: '<r><d>2027-05-02</d></r>' }));
    inspected.defaultLanguage = language;
    return (await Inspect.of(inspected)).findings.filter((f) => f.kind === 'sdt.stored_surface').length;
  };
  assert.deepEqual([await stale('tr-TR', '2 Mayıs 2027'), await stale('en-US', '2 Mayıs 2027'), await stale('en-US', '2 May 2027')], [0, 1, 0]);
});

test('pkg.defaultLanguage: the document\'s own language comes first, no save writes the setting, clone() copies it, and a tag that is none is refused', async () => {
  const named = await WordprocessingMLPackage.load(docx(p(run('istanbul', '<w:caps/>')) + p(run('istanbul', '<w:caps/><w:lang w:val="en-AU"/>')), {
    styles: '<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="tr-TR"/></w:rPr></w:rPrDefault></w:docDefaults>' }));
  named.defaultLanguage = 'de-DE';
  assert.equal(PlainText.of(await Texts.of(named)).trim(), 'İSTANBUL\nISTANBUL');

  const pkg = await WordprocessingMLPackage.createPackage();
  assert.equal(pkg.defaultLanguage, 'en-US');
  const before = await pkg.saveFlatOpc();
  pkg.defaultLanguage = ' tr-TR ';
  assert.equal(pkg.defaultLanguage, 'tr-TR');
  assert.equal(await pkg.saveFlatOpc(), before);
  assert.equal((await pkg.clone()).defaultLanguage, 'tr-TR');
  assert.equal((await WordprocessingMLPackage.load(await pkg.save())).defaultLanguage, 'en-US', 'the setting is not the document\'s');
  for (const tag of ['english', 'en_US', '', 'en-', undefined, 7]) if (tag !== 'english') assert.throws(() => { pkg.defaultLanguage = tag; }, RangeError, String(tag));
  assert.equal(pkg.defaultLanguage, 'tr-TR', 'and the one before stands');
});

// ----------------------------------------------------------------- a styles part added to a document with none

const TABLE = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
const NO_STYLES = docx(p(run('one')) + p(run('two')) + TABLE + p(''));

/** What a reader sees of each paragraph, and the first table's cell margin. */
async function shown(pkg) {
  const body = await pkg.getBody();
  const resolver = await pkg.getPropertyResolver();
  await pkg.getMainDocumentPart().getRunFontSelector();
  const table = (await pkg.getMainDocumentPart().getContents()).body.content.map((x) => x.value ?? x).find((x) => x.TYPE_NAME === 'org_docx4j_wml.Tbl');
  return {
    paragraphs: body.paragraphs.map((q) => [q.text, q.font.name, q.font.size, q.font.bold, q.spaceBefore, q.spaceAfter, q.lineSpacing]),
    margin: resolver.getEffectiveTableStyle(table.tblPr).tblPr.tblCellMar.left.w,
  };
}

/** Each way to bring a style to the second paragraph, or to the end; none may change the rest. */
const ROUTES = {
  'styles.ensure': async (pkg, body) => { await pkg.styles.ensure('Heading1'); body.paragraphs[1].styleId = 'Heading1'; },
  'a list style': async (pkg) => { await pkg.styles.ensure('ListBullet'); },
  'a table style': async (pkg) => { await pkg.styles.ensure('TableGrid'); },
  'a hyperlink': async (pkg, body) => { body.paragraphs[1].getRange('Whole').hyperlink = 'https://example.com/'; },
  'a table': async (pkg, body) => { body.insertTable(1, 1, 'End', [['x']]); },
  insertOoxml: async (pkg, body) => {
    const from = await WordprocessingMLPackage.createPackage();
    const styles = (await from.getMainDocumentPart().styleDefinitionsPart.getContents()).style;
    Object.assign(styles.find((s) => s.styleId === 'Normal'), { rPr: { sz: { val: 40 } }, pPr: { spacing: { after: 600 } } });
    delete styles.find((s) => s.styleId === 'TableGrid').tblPr.tblCellMar;                 // as Word 365's own is, over Normal Table's
    (await from.getBody()).insertParagraph('In', 'End').styleId = 'Heading2';
    (await from.getBody()).insertTable(1, 1, 'End', [['y']]);
    await body.insertOoxml(await from.saveFlatOpc(), 'End');
  },
};

test('a style added to a document with no styles part changes nothing else in it, at once or once saved and read again', async () => {
  setLogger({ warn() {} });
  try {
    const before = await shown(await WordprocessingMLPackage.load(NO_STYLES));
    assert.deepEqual(before.paragraphs[0].slice(1, 3), ['Aptos', 12]);
    assert.equal(before.margin, 10);
    for (const [name, route] of Object.entries(ROUTES)) {
      const pkg = await WordprocessingMLPackage.load(NO_STYLES);
      await pkg.getPropertyResolver();
      await route(pkg, await pkg.getBody());
      const saved = await WordprocessingMLPackage.load(await pkg.save());
      for (const [when, now] of [['live', await shown(pkg)], ['saved', await shown(saved)]]) {
        for (const i of [0, 2]) assert.deepEqual(now.paragraphs[i], before.paragraphs[i], `${name}, ${when}: "${before.paragraphs[i][0]}"`);
        assert.equal(now.margin, before.margin, `${name}, ${when}: the table's cell margin`);
      }
      const part = await saved.getMainDocumentPart().styleDefinitionsPart.getContents();
      assert.equal(part.docDefaults, undefined, `${name}: no document defaults, and so no language`);
      assert.equal(part.latentStyles, undefined, name);
      const ids = new Set(part.style.map((s) => s.styleId));
      assert.ok(!ids.has('TableNormal'), `${name}: Normal Table would change the other tables`);
      const grid = part.style.find((s) => s.styleId === 'TableGrid');
      if (grid) assert.equal(grid.tblPr.tblCellMar.left.w, 108, `${name}: Table Grid has its cell margins without it`);
      for (const s of part.style) for (const ref of [s.basedOn, s.link]) if (ref) assert.ok(ids.has(ref.val), `${name}: ${s.styleId} names ${ref.val}`);
    }
  } finally {
    setLogger();
  }
});

test('the part holds what is added and what it is based on, and is empty where a caller makes it', async () => {
  const pkg = await WordprocessingMLPackage.load(NO_STYLES);
  assert.deepEqual((await pkg.styles.ensure('Heading1')).sort(), ['DefaultParagraphFont', 'Heading1', 'Heading1Char', 'Normal']);
  assert.equal((await pkg.getBody()).paragraphs[0].font.size, 12);
  assert.deepEqual(await pkg.styles.ensure('Heading1'), []);
  assert.deepEqual(await pkg.styles.ensure('TableNormal'), ['TableNormal'], 'Normal Table where it is asked for by name');
  const bare = await WordprocessingMLPackage.load(NO_STYLES);
  assert.equal((await bare.ensureStyleDefinitionsPart().getContents()).style?.length ?? 0, 0);
  // a document made here has the default styles, as before
  const made = await WordprocessingMLPackage.createPackage();
  assert.deepEqual(await made.styles.ensure(['Heading1', 'TableGrid']), []);
  assert.equal((await made.ensureStyleDefinitionsPart().getContents()).docDefaults.rPrDefault.rPr.lang.val, 'en-US');
});

// ----------------------------------------------------------------- a new document's languages

/** What a new document states: `w:lang`'s val, eastAsia and bidi in its document defaults, then `w:themeFontLang`'s, `-` for a slot it leaves out. */
async function stated(options) {
  const parts = unzipSync(await (await WordprocessingMLPackage.createPackage(options)).save());
  const slots = (part, element) => {
    const found = new RegExp(`<w:${element} [^>]*>`, 'g'), tags = strFromU8(parts[part]).match(found) ?? [];
    assert.ok(tags.length <= 1, `${element}: once`);
    return ['val', 'eastAsia', 'bidi'].map((slot) => new RegExp(` w:${slot}="([^"]*)"`).exec(tags[0] ?? '')?.[1] ?? '-').join(' ');
  };
  return `${slots('word/styles.xml', 'lang')} | ${slots('word/settings.xml', 'themeFontLang')}`;
}

test('createPackage\'s languages: w:lang and w:themeFontLang by the portfolio\'s table, an East Asian or complex-script language in its own slot', async () => {
  for (const [options, expected] of [
    [{}, 'en-US en-US ar-SA | en-US - -'],
    [{ language: undefined }, 'en-US en-US ar-SA | en-US - -'],
    [{ language: ' en-AU ' }, 'en-AU en-AU ar-SA | en-AU - -'],
    [{ language: 'ru-RU' }, 'ru-RU ru-RU ar-SA | ru-RU - -'],
    [{ language: 'zh-CN' }, 'zh-CN zh-CN ar-SA | en-US zh-CN -'],
    [{ language: 'he-IL' }, 'he-IL he-IL he-IL | en-US - he-IL'],
    [{ language: 'en-US', eastAsianLanguage: 'ja-JP' }, 'en-US ja-JP ar-SA | en-US ja-JP -'],
    [{ language: 'en-GB', complexScriptLanguage: 'th-TH' }, 'en-GB en-GB th-TH | en-GB - th-TH'],
    [{ language: 'zh-TW', eastAsianLanguage: 'ja-JP' }, 'zh-TW ja-JP ar-SA | en-US ja-JP -'],   // what the caller gives wins
    [{ language: 'uz-Arab-AF' }, 'uz-Arab-AF uz-Arab-AF uz-Arab-AF | en-US - uz-Arab-AF'],      // the tag's own script
    [{ language: 'uz' }, 'uz uz ar-SA | uz - -'],
    [{ language: null }, '- - - | - - -'],
    [{ language: null, eastAsianLanguage: 'ko-KR' }, '- ko-KR - | - ko-KR -'],
    [{ language: 'x-mine' }, 'x-mine x-mine ar-SA | x-mine - -'],
  ]) assert.equal(await stated(options), expected, JSON.stringify(options));
  for (const options of [{ language: 'en_US' }, { language: '' }, { eastAsianLanguage: 'ja_JP' }, { complexScriptLanguage: '"/>' }]) {
    await assert.rejects(WordprocessingMLPackage.createPackage(options), RangeError, JSON.stringify(options));
  }
});

test('which languages fill a slot of their own: the portfolio\'s list, by script', () => {
  const slot = (languages) => [...new Set(languages.split(' ').map(scriptSlotOf))].join(' ');
  assert.equal(slot('ja ja-JP zh zh-CN zh-TW zh-Hant-HK ko ko-KR yue'), 'eastAsia');
  // Arabic, Persian, Urdu, Pashto, Sindhi, Uyghur, Hebrew, Yiddish, Syriac, Divehi, N'Ko; Thai, Lao, Khmer, Burmese; the scripts of India and Sri Lanka
  assert.equal(slot('ar ar-SA fa fa-IR ur ps sd ug he yi syr dv nqo th lo km my hi mr ne sa bn as pa gu or ta te kn ml si pa-Arab az-Arab'), 'bidi');
  assert.equal(slot('en fr de tr vi ru uk el ka hy am ti bo dz mn mn-Mong iu chr az uz sr zh-Latn ja-Latn hi-Latn i-klingon'), 'latin');
  assert.equal(COMPLEX_SCRIPTS.size, 19);
  assert.ok(![...EAST_ASIAN_SCRIPTS].some((script) => COMPLEX_SCRIPTS.has(script)));
});

test('a new document is read in its languages: its dates, its capitals, and its theme\'s fonts, English words in the usual one', async () => {
  const made = async (options, text) => {
    const pkg = await WordprocessingMLPackage.createPackage(options);
    const body = await pkg.getBody();
    body.insertParagraph(text, 'End');
    const selector = await pkg.getMainDocumentPart().getRunFontSelector();
    // the theme's body font for East Asian text and for a complex script
    const [eastAsian, , , complex] = selector.resolvedSlots({ asciiTheme: 'minorHAnsi', hAnsiTheme: 'minorHAnsi', eastAsiaTheme: 'minorEastAsia', cstheme: 'minorBidi' });
    return { pkg, font: body.paragraphs.at(-1).font.name, eastAsian, complex };
  };
  for (const language of ['en-US', 'ja-JP', 'zh-CN', 'he-IL', 'th-TH', 'hi-IN', 'ru-RU']) assert.equal((await made({ language }, 'English 123')).font, 'Aptos', language);
  assert.equal((await made({ language: 'ja-JP' }, '日本語')).eastAsian, '游明朝');
  assert.equal((await made({ language: 'zh-CN' }, '中文')).eastAsian, '等线');
  assert.equal((await made({ language: 'en-US', eastAsianLanguage: 'zh-CN' }, '中文')).eastAsian, '等线');
  assert.equal((await made({ language: 'th-TH' }, 'ไทย')).complex, 'Cordia New');
  assert.equal((await made({ language: 'he-IL' }, 'שלום')).complex, 'Arial');

  const { pkg } = await made({ language: 'tr-TR' }, 'istanbul');
  for (const r of (await pkg.getBody()).paragraphs.at(-1).p.content) (r.value ?? r).rPr = { caps: {} };
  assert.equal(PlainText.of(await Texts.of(pkg)).trim(), 'İSTANBUL');
});

// ----------------------------------------------------------------- what else the round settles

test("the font of Latin text under each w:themeFontLang is the one Word draws", async () => {
  const drawn = { AptosDisplay: 'Aptos Display', 'YuGothic-Light': '游ゴシック Light', 'Yu Mincho': '游明朝', 'DengXian Light': '等线 Light', 'FZDX--GB1-4': '等线', TimesNewRomanPSMT: 'Times New Roman', ArialMT: 'Arial' };
  const [, ...files] = rows('w1-fonts-word365.tsv');
  assert.equal(files.length, 12);
  for (const [file, heading, body] of files) {
    const pkg = await load(`${file}.docx`);
    await pkg.getPropertyResolver();
    await pkg.getMainDocumentPart().getRunFontSelector();
    const [first, second] = (await pkg.getBody()).paragraphs;
    assert.deepEqual([first.font.name, second.font.name], [drawn[heading] ?? heading, drawn[body] ?? body], file);
  }
});

test('numbers in English words, 42 in each of three list formats and four field switches: a capital on the first word of a list\'s alone, a field\'s small', async () => {
  const words = word('w5-en-us');
  const ours = cases(PlainText.of(await Texts.of(await load('w5-en-us.docx'), { fields: 'update' })));
  const all = rows('cases.tsv').filter(([file]) => file === 'w5-en-us');
  assert.equal(all.length, 294);
  for (const [, id, kind, , value] of all) assert.equal(ours.get(id), words.get(id), `${kind} ${value}`);
  const of121 = Object.fromEntries(all.filter(([, , , , value]) => value === '121').map(([, id, kind]) => [kind, words.get(id)]));
  assert.deepEqual(of121, { 'list cardinalText': 'One hundred twenty-one', 'list ordinalText': 'One hundred twenty-first', 'list ordinal': '121st',
    'field CardText': 'one hundred twenty-one', 'field OrdText': 'one hundred twenty-first', 'field Ordinal': '121st', 'field DollarText': 'one hundred twenty-one and 00/100' });
});

test('a field\'s \\* Upper, Lower, Caps and FirstCap, and w:caps, by the language of their run: all 45 of Word\'s', async () => {
  const words = word('w4-case');
  const ours = cases(PlainText.of(await Texts.of(await load('w4-case.docx'), { fields: 'update' })));
  const all = picturesOf('w4-case');
  assert.equal(all.length, 45);
  for (const { id, language, content } of all) assert.equal(ours.get(id), words.get(id), `${language}: ${content}`);
});
