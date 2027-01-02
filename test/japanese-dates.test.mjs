// CR-042 section 14.6: the Japanese parts of a date picture, and a document property that is a date, held to Word 365's round core-ts-japanese (test/language/japanese/).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { formatDate, PlainText, Texts, WordprocessingMLPackage } from '../dist/index.mjs';
import { formatClock } from '../dist/model/fields/dates.mjs';

const dir = join(dirname(fileURLToPath(import.meta.url)), 'language', 'japanese');
const bytes = (name) => new Uint8Array(readFileSync(join(dir, name)));
const ANSWERS = readFileSync(join(dir, 'answers.tsv'), 'utf8').replace(/\n$/, '').split('\n').map((l) => l.split('\t')).map(([file, id, kind, language, content, word]) => ({ file, id, date: /\d{4}-\d\d-\d\d/.exec(kind)[0], language, content, word }));
const lines = (text) => new Map([...text.matchAll(/^(C\d+) \[(.*)\]$/gm)].map((m) => [m[1], m[2]]));
const at = (date, hour = 0) => { const [year, month, day] = date.split('-').map(Number); return { year, month, day, hour, minute: 4, second: 0 }; };
const field = (picture, date, language = 'ja-JP', hour = 0) => formatClock(picture, at(date, hour), language);
const control = (picture, date, language = 'ja-JP', hour = 0) => formatDate(picture, new Date(Date.parse(`${date}T${String(hour).padStart(2, '0')}:04:00Z`)), language);

test('the files are the round\'s', () => {
  for (const [sum, name] of readFileSync(join(dir, 'SHA1SUMS'), 'utf8').trim().split('\n').map((l) => l.split(/\s+/))) assert.equal(createHash('sha1').update(bytes(name)).digest('hex'), sum, name);
});

/** What isn't as Word has it, by why: a date before 1900, which Word loses, text in Japanese of no region, and a part Korean hasn't, where Word has its error. */
function whyNot({ date, language, content }) {
  if (date < '1900') return 'before 1900';
  if (language === 'ja' && /aaa|EEEE/.test(content)) return 'ja';
  if (language === 'ko-KR' && content.startsWith('DOCPROPERTY') && content.includes('EEEE')) return 'ko';
  return undefined;
}

for (const [file, n, why] of [['p1-fields', 251, { 'before 1900': 26, ja: 3, ko: 1 }], ['p2-controls', 259, { 'before 1900': 26, ja: 3 }]]) {
  test(`${file}: all ${n} as Word has them, but for dates before 1900 and text in Japanese of no region`, async () => {
    const pkg = await WordprocessingMLPackage.load(bytes(`${file}.docx`));
    const ours = lines(PlainText.of(await Texts.of(pkg, { fields: 'update' }))), all = ANSWERS.filter((a) => a.file === file), seen = {};
    assert.equal(all.length, n);
    for (const a of all) {
      const reason = whyNot(a);
      if (reason === undefined) assert.equal(ours.get(a.id), a.word, `${a.id} ${a.language} ${a.content}`);
      else {
        assert.notEqual(ours.get(a.id), a.word, `${a.id} ${a.content}`);
        seen[reason] = (seen[reason] ?? 0) + 1;
      }
    }
    assert.deepEqual(seen, why);
    if (file === 'p1-fields') return;
    // filled as they are read
    const filled = await WordprocessingMLPackage.load(bytes(`${file}.docx`));
    await filled.customXmlParts.load();
    await filled.customXmlParts.applyBindings();
    assert.deepEqual(lines(PlainText.of(await Texts.of(filled, { bindings: 'surface' }))), ours);
  });
}

test('a date before 1900 keeps its own day, and has its era from Meiji on', () => {
  for (const write of [field, control]) {
    assert.equal(write('ggge年M月d日', '1899-12-31'), '明治32年12月31日');
    assert.equal(write('ggge年M月d日', '1868-10-23'), '明治元年10月23日');
    assert.equal(write('ggge年M月d日', '1868-10-22'), '1868年10月22日');                    // no era yet
    assert.equal(write('ge', '1867-12-31'), '1867');
    assert.equal(write('d MMMM yyyy', '1867-12-31', 'en-US'), '31 December 1867');
  }
});

test('an era\'s first year is 元 before 年 alone, and a half-day goes by the picture or the language', () => {
  for (const write of [field, control]) {
    assert.equal(write("ggge'年'", '2019-05-01'), '令和元年');
    assert.deepEqual(['ge', 'gggee年', 'e'].map((p) => write(p, '2019-05-01')), ['R1', '令和01年', '1']);
    assert.equal(write('ggge年', '2020-05-01'), '令和2年');
    assert.deepEqual(['ja-JP', 'en-US', 'zh-CN', 'zh-TW', 'ko-KR'].map((l) => write('AMPMh', '2027-12-08', l, 15)), ['午後3', '午後3', '下午3', '下午3', '오후3']);
    assert.equal(write('yyyy年M月d日(aaa)', '2027-12-08', 'ja'), '2027年12月8日(水)');         // Word has (a)
  }
  assert.deepEqual([field('am/pmh', '2027-12-08', 'ja-JP', 15), control('am/pmh', '2027-12-08', 'ja-JP', 15)], ['午後3', 'PM3']);
});

test('a picture that writes nothing leaves a bound control its value as stored', () => {
  assert.equal(control('gg', '2027-12-08', 'zh-TW'), '');
  assert.equal(control('EEEE', '2027-12-08', 'ko-KR'), '');
  assert.equal(control('am/pm', '2027-12-08', 'de-DE'), '');
});

/** p1-fields with other custom and core properties, and one field. */
async function oneField(code, { custom = '', core } = {}) {
  const files = unzipSync(bytes('p1-fields.docx'));
  const NS = 'http://schemas.openxmlformats.org/';
  const property = (name, type, value) => `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${name.length + 1}" name="${name}"><vt:${type}>${value}</vt:${type}></property>`;
  files['docProps/custom.xml'] = strToU8(`<Properties xmlns="${NS}officeDocument/2006/custom-properties" xmlns:vt="${NS}officeDocument/2006/docPropsVTypes">${custom && custom.map((c) => property(...c)).join('')}</Properties>`);
  if (core) {
    files['docProps/core.xml'] = strToU8(`<cp:coreProperties xmlns:cp="${NS}package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">${core}</dcterms:created></cp:coreProperties>`);
    files['[Content_Types].xml'] = strToU8(strFromU8(files['[Content_Types].xml']).replace('</Types>', '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'));
    files['_rels/.rels'] = strToU8(strFromU8(files['_rels/.rels']).replace('</Relationships>', `<Relationship Id="rIdCore" Type="${NS}package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`));
  }
  files['word/document.xml'] = strToU8(`<w:document xmlns:w="${NS}wordprocessingml/2006/main"><w:body><w:p><w:fldSimple w:instr="${code.replace(/"/g, '&quot;')}"><w:r><w:t>stored</w:t></w:r></w:fldSimple></w:p></w:body></w:document>`);
  const pkg = await WordprocessingMLPackage.load(zipSync(files));
  pkg.dateTimeZone = 'Australia/Sydney';
  return PlainText.of(await Texts.of(pkg, { fields: 'update' })).trim();
}

test('a document property that is a date is written by its picture: a custom one its day, a built-in one its instant in the package\'s zone', async () => {
  const day = [['Due', 'filetime', '2027-12-08T20:05:06Z']];
  assert.equal(await oneField('DOCPROPERTY Due \\@ "d MMMM yyyy"', { custom: day }), '8 December 2027');
  assert.equal(await oneField('DOCPROPERTY due \\@ "HH:mm"', { custom: day }), '00:00');                       // its time isn't kept, in Word either
  assert.equal(await oneField('DOCPROPERTY Due \\@ "dddd" \\* Upper', { custom: day }), 'WEDNESDAY');
  assert.equal(await oneField('DOCPROPERTY Due', { custom: day }), '2027-12-08T20:05:06Z');                   // with no picture as before
  assert.equal(await oneField('DOCPROPERTY Due \\@ "d MMMM yyyy"', { custom: [['Due', 'lpwstr', 'next week']] }), 'next week');
  assert.equal(await oneField('DOCPROPERTY CreateTime \\@ "d MMMM yyyy HH:mm"', { core: '2027-12-08T20:05:06Z' }), '9 December 2027 07:05');
});
