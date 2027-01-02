// CR-042 section 14.6: the Japanese parts of a date picture, and a document property that is a date, held to Word 365's round core-ts-japanese, and section 14.7's
// answers to what it left open, core-ts-japanese-2 (test/language/japanese/).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { formatDate, PlainText, Texts, WordprocessingMLPackage } from '../dist/index.mjs';
import { formatClock, isDate } from '../dist/model/fields/dates.mjs';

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

/** What isn't as Word has it, by why: a date before 1900, which Word loses, and text in Japanese of no region. */
function whyNot({ date, language, content }) {
  if (date < '1900') return 'before 1900';
  return language === 'ja' && /aaa|EEEE/.test(content) ? 'ja' : undefined;
}

for (const [file, n, why] of [['p1-fields', 251, { 'before 1900': 26, ja: 3 }], ['p2-controls', 259, { 'before 1900': 26, ja: 3 }]]) {
  test(`${file}: all ${n} as Word has them, but for dates before 1900 and text in Japanese of no region`, async () => {
    const pkg = await WordprocessingMLPackage.load(bytes(`${file}.docx`));
    pkg.dateTimeZone = 'Australia/Sydney';                             // where Word ran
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

const answers = (name) => readFileSync(join(dir, name), 'utf8').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
/** A date Word wrote in its own computer's format, `8/12/2027 4:04 PM` on an Australian one, in another: en-US's or de-DE's. */
function inFormatOf(language, text) {
  const m = /^(\d+)\/(\d+)\/(\d{4})(?: (\d+):(\d\d) ([AP]M))?$/.exec(text);
  if (m === null) return undefined;
  const [, d, month, y, h, minute, half] = m, two = (n) => String(n).padStart(2, '0');
  if (language === 'en-US') return `${Number(month)}/${d}/${y}${h === undefined ? '' : ` ${h}:${minute} ${half}`}`;
  return `${two(d)}.${month}.${y}${h === undefined ? '' : ` ${two((Number(h) % 12) + (half === 'PM' ? 12 : 0))}:${minute}`}`;
}

for (const [file, n, why] of [
  ['q1-fields', 468, { 'a date is no sum': 32, 'the computer\'s format': 25, 'printed': 2, 'from run to run': 7, 'ko': 3, 'before 1900': 15 }],
  ['q2-fields-de', 22, { 'the computer\'s format': 12, 'printed': 2 }],
  ['q3-controls', 292, { 'seconds': 1, 'a nominal date': 1, 'before 1900': 9, 'spaces': 8, 'ko': 3 }],
  ['q4-fields-odd', 6, { 'the computer\'s format': 2, 'vt:date': 2 }],
]) {
  test(`${file}: the day and time of a property, afternoons, first years, other languages and sums, all ${n} as Word has them but for what is listed`, async () => {
    const pkg = await WordprocessingMLPackage.load(bytes(`${file}.docx`));
    pkg.dateTimeZone = 'Australia/Sydney';
    const result = await Texts.of(pkg, { fields: 'update' });
    const ours = lines(PlainText.of(result)), all = answers('answers-2.tsv').filter((a) => a[0] === file), seen = {};
    assert.equal(all.length, n);
    for (const [, id, kind, language, content, word] of all) {
      const mine = ours.get(id);
      if (mine === word) continue;
      const day = /\d{4}-\d\d-\d\d/.exec(kind)?.[0];
      const picture = content.replace(/^.*\\@ "(.*)"$/, '$1');
      const reason = word === '\u2400' ? 'from run to run'                // a character from Word's memory: never copied
        : mine === inFormatOf(file === 'q2-fields-de' ? 'de-DE' : 'en-US', word) ? 'the computer\'s format'
          : /\\[*#]/.test(content) && /^(zero|two thousand \w+|[\d.]+)$/.test(word) && isDate(mine) ? 'a date is no sum'   // section 14.8
          : /^PRINTDATE/.test(content) ? 'printed'                       // kept as stored (WD REQ-506)
            : day < '1900-01-03' ? 'before 1900'
              : language === 'ko' ? 'ko'                                 // no region: as ko-KR, where Word has Japan's eras
                : word.trim() === '' && /^[gG]+$/.test(picture) ? 'spaces'
                  : word === 'Error! Unknown document property name.' ? 'vt:date'
                    : kind === 'stored 2027-12-08T16:04:06' && mine === word.replace(/00$/, '06') ? 'seconds'
                      : kind === 'stored 2027-12-08T20:05:06Z' ? 'a nominal date' : assert.fail(`${id} ${language} ${content}: Word ${word}, here ${mine}`);
      seen[reason] = (seen[reason] ?? 0) + 1;
    }
    assert.deepEqual(seen, why);
    const differs = result.warnings.filter((w) => w.kind === 'field.differs_from_word').map((w) => w.detail);
    assert.deepEqual(differs, file === 'q4-fields-odd' ? Array(2).fill('Error! Unknown document property name.') : []);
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

test('an era\'s first year is 元 before 年, with a space between or not, and a half-day goes by the picture or the language', () => {
  for (const write of [field, control]) {
    assert.equal(write("ggge'年'", '2019-05-01'), '令和元年');
    assert.deepEqual(['ge', 'gggee年', 'e'].map((p) => write(p, '2019-05-01')), ['R1', '令和元年', '1']);
    assert.deepEqual(['ggge 年', 'e 年', 'EE年', 'ee'].map((p) => write(p, '2019-05-01')), ['令和元 年', '元 年', '二○一九年', '01']);
    assert.equal(write('ggge年', '2020-05-01'), '令和2年');
    assert.deepEqual(['ja-JP', 'en-US', 'zh-CN', 'zh-TW', 'ko-KR'].map((l) => write('AMPMh', '2027-12-08', l, 15)), ['午後3', '午後3', '下午3', '下午3', '오후3']);
    assert.equal(write('yyyy年M月d日(aaa)', '2027-12-08', 'ja'), '2027年12月8日(水)');         // Word has (a)
  }
  assert.deepEqual(['ampm', 'AMPM', 'a/p'].map((p) => field(p, '2027-12-08', 'ja-JP', 15)), ['午後', '午後', '午後']);
  assert.deepEqual(['ampm', 'AMPM', 'a/p'].map((p) => control(p, '2027-12-08', 'ja-JP', 15)), ['午後', '午後', 'PM']);
  assert.deepEqual([field('am/pmh', '2027-12-08', 'ja-JP', 15), control('am/pmh', '2027-12-08', 'ja-JP', 15)], ['午後3', 'PM3']);
});

test('a picture that writes nothing leaves a bound control its value as stored', () => {
  assert.equal(control('gg', '2027-12-08', 'zh-TW'), '');
  assert.equal(control('EEEE', '2027-12-08', 'ko-KR'), '');
  assert.equal(control('am/pm', '2027-12-08', 'de-DE'), '');
});

/** p1-fields with other custom and core properties, and one field. */
async function oneField(code, { custom = '', core, language = 'en-US', decimal, zone = 'Australia/Sydney' } = {}) {
  const files = unzipSync(bytes('p1-fields.docx'));
  const NS = 'http://schemas.openxmlformats.org/';
  const property = (name, type, value) => `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="${name.length + 1}" name="${name}"><vt:${type}>${value}</vt:${type}></property>`;
  files['docProps/custom.xml'] = strToU8(`<Properties xmlns="${NS}officeDocument/2006/custom-properties" xmlns:vt="${NS}officeDocument/2006/docPropsVTypes">${custom && custom.map((c) => property(...c)).join('')}</Properties>`);
  if (core) {
    files['docProps/core.xml'] = strToU8(`<cp:coreProperties xmlns:cp="${NS}package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">${core}</dcterms:created></cp:coreProperties>`);
    files['[Content_Types].xml'] = strToU8(strFromU8(files['[Content_Types].xml']).replace('</Types>', '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>'));
    files['_rels/.rels'] = strToU8(strFromU8(files['_rels/.rels']).replace('</Relationships>', `<Relationship Id="rIdCore" Type="${NS}package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`));
  }
  files['word/styles.xml'] = strToU8(strFromU8(files['word/styles.xml']).replace('w:lang w:val="en-US"', `w:lang w:val="${language}"`));
  if (decimal) files['word/settings.xml'] = strToU8(strFromU8(files['word/settings.xml']).replace('w:decimalSymbol w:val="."', `w:decimalSymbol w:val="${decimal}"`));
  files['word/document.xml'] = strToU8(`<w:document xmlns:w="${NS}wordprocessingml/2006/main"><w:body><w:p><w:fldSimple w:instr="${code.replace(/"/g, '&quot;')}"><w:r><w:t>stored</w:t></w:r></w:fldSimple></w:p></w:body></w:document>`);
  const pkg = await WordprocessingMLPackage.load(zipSync(files));
  pkg.dateTimeZone = zone;
  return PlainText.of(await Texts.of(pkg, { fields: 'update' })).trim();
}

test('a letter that is no part of a date is itself, and one its language hasn\'t is Word\'s error in a field', () => {
  assert.equal(field('dddd the d of MMMM', '2027-12-08', 'en-US'), 'Wednesday t129 8 of December');
  assert.equal(field("dddd 'the' d 'of' MMMM", '2027-12-08', 'en-US'), 'Wednesday the 8 of December');
  for (const write of [field, control]) assert.equal(write('h:mm tt', '2027-12-08', 'en-US', 15), '3:04 tt');
  // real documents' (the portfolio's count, 2 January 2027): a Chinese weekday after 星期, and Thai Word's own letters, whose stored date is kept
  for (const write of [field, control]) {
    assert.deepEqual(['2027-12-08', '2027-12-05'].map((d) => write('yyyy年M月d日星期W', d, 'zh-CN')), ['2027年12月8日星期三', '2027年12月5日星期日']);
    assert.equal(write('W', '2027-12-08', 'en-US'), '水');
  }
  assert.throws(() => field('ว ดดดด ปปปป', '2027-12-08', 'th-TH'));
  assert.equal(field("'วันที่' d", '2027-12-08', 'th-TH'), 'วันที่ 8');
  assert.equal(field('EEEE年', '2027-12-08', 'ko-KR'), 'Error! Unknown character in picture string.');
  assert.throws(() => field("d 'of", '2027-12-08', 'en-US'));
});

test('a document property that is a date: its day in the package\'s zone, or for a built-in one its time there, by its picture or as the document\'s language writes a date', async () => {
  const day = [['Due', 'filetime', '2027-12-08T20:05:06Z']];
  assert.equal(await oneField('DOCPROPERTY Due \\@ "d MMMM yyyy"', { custom: day }), '9 December 2027');  // where the package is
  assert.equal(await oneField('DOCPROPERTY Due \\@ "d MMMM yyyy"', { custom: day, zone: 'UTC' }), '8 December 2027');
  assert.equal(await oneField('DOCPROPERTY due \\@ "HH:mm"', { custom: day }), '00:00');                       // its time isn't kept, in Word either
  assert.equal(await oneField('DOCPROPERTY Due \\@ "dddd" \\* Upper', { custom: day }), 'THURSDAY');
  assert.equal(await oneField('DOCPROPERTY Due', { custom: day }), '12/9/2027');
  assert.equal(await oneField('DOCPROPERTY Due', { custom: day, language: 'de-DE' }), '09.12.2027');
  assert.equal(await oneField('DOCPROPERTY Due \\* CardText', { custom: day }), '12/9/2027');                  // and no sum (section 14.8)
  assert.equal(await oneField('DOCPROPERTY CreateTime', { core: '2027-12-08T20:05:06Z' }), '12/9/2027 7:05 AM');
  // a picture nobody can read keeps the stored result, as it does for a CREATEDATE, and as docx4j has it
  for (const picture of ['ว ดดดด ปปปป', "d 'of"]) {
    assert.equal(await oneField(`DOCPROPERTY Due \\@ "${picture}"`, { custom: day }), 'stored');
    for (const name of ['DOCPROPERTY CreateTime', 'CREATEDATE']) assert.equal(await oneField(`${name} \\@ "${picture}"`, { core: '2027-12-08T20:05:06Z' }), 'stored');
  }
  assert.equal(await oneField('DOCPROPERTY CreateTime', { core: '2027-12-08T04:05:06Z', language: 'fi-FI' }), '8.12.2027 15.05');
  assert.equal(await oneField('DOCPROPERTY Due \\@ "d MMMM yyyy"', { custom: [['Due', 'lpwstr', 'next week']] }), 'next week');
  assert.equal(await oneField('DOCPROPERTY CreateTime \\@ "d MMMM yyyy HH:mm"', { core: '2027-12-08T20:05:06Z' }), '9 December 2027 07:05');
});

test('a document property that is a number or a yes or no has its value, as in Word', async () => {
  const custom = [['N', 'i4', '7'], ['Rate', 'r8', '14.5'], ['Yes', 'bool', 'true'], ['No', 'bool', 'false'], ['Other', 'lpstr', 'x']];
  for (const [code, text] of [['N', '7'], ['N \\* CardText', 'seven'], ['Rate', '14.5'], ['Rate \\# "0.00"', '14.50'], ['Yes', 'Y'], ['Yes \\# "0"', 'Y'], ['No', 'N'], ['Other', 'stored']]) {
    assert.equal(await oneField(`DOCPROPERTY ${code}`, { custom }), text, code);
  }
  assert.equal(await oneField('DOCPROPERTY Rate', { custom, decimal: ',' }), '14,5');                            // in the document's symbols
  assert.equal(await oneField('DOCPROPERTY Rate \\# "0,00"', { custom, decimal: ',' }), '14,50');
});
