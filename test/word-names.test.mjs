// CR-042 sections 13 and 14: month and day names, capitals, numbers in a format and the order of a field's switches, held to Word 365's rounds
// core-ts-names and core-ts-names-2 (test/language/names/), but for what Word gets wrong, each place listed here (section 13.6).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { CaseMapping, formatDate, PlainText, Texts, WordprocessingMLPackage } from '../dist/index.mjs';
import { formatClock, isDate } from '../dist/model/fields/dates.mjs';
import { lowerCase, titleCase, upperCase } from '../dist/model/letterCase.mjs';
import { applyGeneralSwitches } from '../dist/model/fields/formattingSwitches.mjs';
import { FieldInstruction } from '../dist/model/fields/FieldInstruction.mjs';
import { NumberSymbols } from '../dist/model/fields/NumberSymbols.mjs';

const here = dirname(fileURLToPath(import.meta.url)), dir = join(here, 'language', 'names');
const rows = (name) => readFileSync(join(dir, name), 'utf8').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
const answersOf = (name) => rows(name).map(([file, id, kind, language, content, word]) => ({ file, id, kind, language, content, word }));
const ANSWERS = answersOf('answers.tsv'), ANSWERS_2 = answersOf('answers-2.tsv');
const DAYS = [4, 2, 3, 1, 7, 5, 4, 2, 7, 6, 4, 3];
const clockOf = (month, day) => ({ year: 2027, month, day, hour: 12, minute: 0, second: 0 });
const field = (picture, language, month, day) => formatClock(picture, clockOf(month, day), language);
const control = (picture, language, month, day) => formatDate(picture, new Date(Date.UTC(2027, month - 1, day)), language);

/** One of the documents as this package reads it, its fields computed: `C001 [text]`, by its label. */
async function read(name, options = {}) {
  const pkg = await WordprocessingMLPackage.load(new Uint8Array(readFileSync(join(dir, `${name}.docx`))));
  pkg.dateTimeZone = 'Australia/Sydney';                                // where the Windows that made the text is
  return new Map([...PlainText.of(await Texts.of(pkg, { fields: 'update', ...options })).matchAll(/^(C\d+) \[(.*)\]$/gm)].map((m) => [m[1], m[2]]));
}

test('the files are the round\'s, and the package\'s table is made from them', () => {
  const sums = readFileSync(join(dir, 'SHA1SUMS'), 'utf8').trim().split('\n').map((l) => l.split(/\s+/));
  assert.equal(sums.length, 20);
  for (const [sum, name] of sums) assert.equal(createHash('sha1').update(readFileSync(join(dir, name))).digest('hex'), sum, name);
  execFileSync(process.execPath, [join(here, '..', 'scripts', 'generate-word-date-names.mjs'), '--check'], { stdio: 'pipe' });
});

/** Every month and day of one of the two name files that is written here otherwise than Word wrote it, by language: `Word's > ours`. */
function namesThatDiffer(file) {
  const differ = new Map();
  let n = 0;
  for (const [languages, kind, picture, ...word] of rows(file)) for (const language of languages.split(' ')) {
    word.forEach((text, m) => {
      for (const write of kind === 'both' ? [field, control] : [kind === 'field' ? field : control]) {
        const ours = write(picture, language, m + 1, DAYS[m]);
        if (ours !== text) differ.set(language, (differ.get(language) ?? []).concat({ picture, month: m + 1, text, ours }));
        n++;
      }
    });
  }
  return { n, differ };
}
const pairs = (list) => [...new Set(list.map(({ text, ours }) => `${text} > ${ours}`))];
const isEnglish = ({ picture, month, text }) => text === field(picture, 'en-US', month, DAYS[month - 1]);

test('every month and day of the week in 118 languages, in a field and in a control: all 16,992 as Word has them, but for those it gets wrong in five', () => {
  const { n, differ } = namesThatDiffer('names.tsv');
  assert.equal(n, 16992);
  assert.deepEqual([...differ].map(([language, list]) => [language, list.length]).sort(), [['be-BY', 8], ['hr-HR', 24], ['ps-AF', 96], ['th-TH', 144], ['tk-TM', 16]]);
  // misspelt (WD-017 in the portfolio's list)
  assert.deepEqual(pairs(differ.get('be-BY')), ['2 лютыа 2027 > 2 лютага 2027', '2 жнівеня 2027 > 2 жніўня 2027', '7 верасеня 2027 > 7 верасня 2027', '3 снежаня 2027 > 3 снежня 2027']);
  assert.deepEqual(pairs(differ.get('tk-TM')), ['5 lýun 2027 > 5 iýun 2027', '4 lýul 2027 > 4 iýul 2027', 'lýun 2027 > iýun 2027', 'lýul 2027 > iýul 2027']);
  // the form a month has after its day, where there is no day
  assert.ok(differ.get('hr-HR').every(({ picture }) => picture === 'MMMM yyyy'));
  assert.deepEqual(pairs(differ.get('hr-HR')).slice(0, 2), ['siječnja 2027 > siječanj 2027', 'veljače 2027 > veljača 2027']);
  // another calendar's months for the Gregorian ones, and no Thai in Thailand
  assert.deepEqual(pairs(differ.get('ps-AF')).slice(0, 2), ['4 سلواغه 2027 > 4 جنوري 2027', '2 كب 2027 > 2 فېبروري 2027']);
  assert.ok(differ.get('th-TH').every(isEnglish));
  for (const write of [field, control]) assert.equal(write('dddd d MMMM yyyy', 'th-TH', 2, 1), 'จันทร์ 1 กุมภาพันธ์ 2027');
});

test('and in the 531 tags Word was asked about since: as Word has them, but for the 236 regions it has no names for, each in its own language here', () => {
  const { n, differ } = namesThatDiffer('names-2.tsv');
  assert.equal(n, 76464);
  const english = [...differ].filter(([, list]) => list.every(isEnglish)).map(([language]) => language);
  assert.equal(english.length, 236);
  assert.ok(!english.some((language) => /^en\b/.test(language)));
  assert.deepEqual([...differ].filter(([language]) => !english.includes(language)).map(([language, list]) => [language, list.length]), [['az-Cyrl-AZ', 4], ['hr-BA', 24], ['hr', 24]]);
  assert.deepEqual(pairs(differ.get('az-Cyrl-AZ')), ['4 jанвар 2027 > 4 јанвар 2027', 'jанвар 2027 > јанвар 2027']);          // a Latin j
  for (const language of ['hr-BA', 'hr']) assert.ok(differ.get(language).every(({ picture }) => picture === 'd MMMM yyyy'));  // no form after a day
  assert.ok(pairs(differ.get('hr')).includes('2 veljača 2027 > 2 veljače 2027'));
  // the region's own names, the language's where there are none of the region's, and English where nobody has any
  for (const [language, text] of [['fr-TN', '1er février'], ['fr-DZ', '1er février'], ['de-BE', '1 Februar'], ['de-XX', '1 Februar'], ['no-NO', '1 februar'], ['el-CY', '1 Φεβρουαρίου'],
    ['ru-KZ', '1 февраля'], ['sw-KE', '1 Februari'], ['sr-Cyrl-XK', '1 фебруар'], ['sr-Latn-XK', '1 februar'], ['es-ES_trad', '1 febrero'], ['ibb-NG', '1 February'], ['xx-XX', '1 February']])
    for (const write of [field, control]) assert.equal(write('d MMMM', language, 2, 1), text, language);
});

/** A Latin letter with no mark, as Word's capital in France's French or Greece's Greek has it. */
const bare = (ch) => ({ Đ: 'D', Ħ: 'H', Ł: 'L', Ŀ: 'L', Ŋ: 'N', Ŧ: 'T' })[ch] ?? ch.normalize('NFD')[0];
/** Whether ours is Word's text but for the marks Word drops from capitals, and a Greek accent it drops outside Greek. */
const marksKept = (ours, word) => ours.length === word.length && [...ours].every((ch, i) => ch === word[i] || bare(ch) === word[i]);

for (const [file, n, marks] of [['c1-letters', 663, 19], ['c2-letters-shown', 219, 12], ['f1-french', 264, 42]]) {
  test(`${file}: all ${n} as Word has them, but for the marks it drops from ${marks} texts in capitals in France's French and Greece's Greek`, async () => {
    const ours = await read(file), all = ANSWERS_2.filter((a) => a.file === file), straight = (s) => s.replace(/\u2019/g, "'");
    assert.equal(all.length, n);
    const differ = all.filter((a) => (a.kind === 'w:caps' ? straight(ours.get(a.id)) : ours.get(a.id)) !== a.word);
    for (const { id, kind, language, content, word } of differ)
      assert.ok(['fr-FR', 'el-GR'].includes(language) && marksKept(kind === 'w:caps' ? straight(ours.get(id)) : ours.get(id), word), `${id} ${language} ${content}: ${ours.get(id)}`);
    assert.equal(differ.length, marks);
  });
}

test('d1-digits: all 154 as Word has them', async () => {
  const ours = await read('d1-digits'), all = ANSWERS_2.filter((a) => a.file === 'd1-digits');
  assert.equal(all.length, 154);
  assert.deepEqual(all.filter((a) => ours.get(a.id) !== a.word).map((a) => [a.content, a.word, ours.get(a.id)]), []);
});

for (const file of ['e1-first-fields', 'e1-first-controls']) {
  test(`${file}: when French has 1er, all 468 pictures as Word has them`, async () => {
    const ours = await read(file), all = ANSWERS_2.filter((a) => a.file === file);
    assert.equal(all.length, 468);
    for (const { id, language, content, word } of all) assert.equal(ours.get(id), word, `${id} ${language} ${content}`);
  });
}

test('k1-punctuation: the commas and hyphens of a date, and a text of several numbers in a format: all 391 as Word has them but for 37', async () => {
  const ours = await read('k1-punctuation'), all = ANSWERS_2.filter((a) => a.file === 'k1-punctuation'), why = { names: 0, words: 0, half: 0, dates: 0 };
  assert.equal(all.length, 391);
  for (const { id, language, content, word } of all) {
    const mine = ours.get(id);
    if (mine === word) continue;
    // the same picture with names of the language's own, where Word has English, or in Pashto another calendar's month
    if (['ps-AF', 'ks-Arab-IN', 'uz-Arab-AF', 'nqo-GN', 'th-TH'].includes(language) && mine.replace(/[\p{L}\p{M}]+/gu, 'x') === word.replace(/[\p{L}\p{M}]+/gu, 'x')) why.names++;
    // a number in words in another language than English, which the field keeps as Word stored it (section 12)
    else if (/CardText$/.test(content) && !language.startsWith('en') && mine === 'stale') why.words++;
    // a half rounds to one, where Word has an error (section 13.6)
    else if (content.startsWith('QUOTE "1/2"') && word === NO_FORM && ['1', 'one'].includes(mine)) why.half++;
    // a date is no sum (section 14.8)
    else if (/\\\*/.test(content) && isDate(mine) && /^(-?\d+|zero|two thousand twenty-four)$/.test(word)) why.dates++;
    else assert.fail(`${id} ${language} ${content}: Word ${word}, here ${mine}`);
  }
  assert.deepEqual(why, { names: 25, words: 3, half: 2, dates: 7 });
});

test('the letters by a language\'s tag: a region Word doesn\'t know has its language\'s own here', () => {
  const differ = [];
  for (const { kind, language: languages, content, word } of ANSWERS_2.filter((a) => /^l[12]-/.test(a.file))) for (const language of languages.split(' ')) {
    const [, text, how] = /^QUOTE "(.*)" \\\* (\w+)$/.exec(content) ?? [undefined, content, kind];
    const ours = how === 'Upper' ? upperCase(text, language, true) : how === 'Lower' ? lowerCase(text, language) : CaseMapping.upper(text, language);
    if (ours !== word) differ.push(`${language} ${how}: ${ours}`);
  }
  assert.deepEqual(differ.sort(), [
    'el Lower: i i ẞ é ή ας', 'el Upper: I I ß É Ê Ü Ñ Η Ϋ Ϊ', 'el w:caps: I I ß É Ê Ü Ñ Η Ϋ Ϊ',
    'el-CY Lower: i i ẞ é ή ας', 'el-CY Upper: I I ß É Ê Ü Ñ Η Ϋ Ϊ', 'el-CY w:caps: I I ß É Ê Ü Ñ Η Ϋ Ϊ',
    'el-GR Lower: i i ẞ é ή ας', 'el-GR Upper: I I ß É Ê Ü Ñ Η Ϋ Ϊ', 'el-GR w:caps: I I ß É Ê Ü Ñ Η Ϋ Ϊ',
    'fr-FR Upper: I I ß É Ê Ü Ñ Ή Ϋ Ϊ', 'fr-FR w:caps: I I ß É Ê Ü Ñ Ή Ϋ Ϊ',
    'tr-CY Lower: ı i ẞ é ή ασ', 'tr-CY Upper: İ I ß É Ê Ü Ñ Ή Ϋ Ϊ', 'tr-CY w:caps: İ I ß É Ê Ü Ñ Ή Ϋ Ϊ']);
});

const NO_FORM = 'Error! Number cannot be represented in specified format.';
/** What Word gets wrong, and isn't copied (section 13.6): a Belarusian or a Croatian month, an error from 0.5 up to 1, dollars cut apart from their cents, and a date added up (section 14.8). */
const ONE = { CardText: 'one', OrdText: 'first', Ordinal: '1st', Arabic: '1', ArabicDash: '- 1 -', roman: 'i', Roman: 'I', alphabetic: 'a', Alphabetic: 'A', Hex: '1' };
const DOLLARS = { '=-0.5': ['zero and 50/100', NO_FORM], '=0.995': ['zero and 00/100', 'one and 00/100'], '=0.999': ['zero and 00/100', 'one and 00/100'],
  '=14.999': ['fourteen and 00/100', 'fifteen and 00/100'], '=999999.999': ['nine hundred ninety-nine thousand nine hundred ninety-nine and 00/100', NO_FORM] };
function corrected(content, word) {
  if (word.includes('лютыа')) return word.replace(/лютыа/g, 'лютага');
  const picture = /\\@ "(.*)"/.exec(content)?.[1] ?? content;             // the form after a day, where no day comes before
  if (word.includes('veljače') && !/(?<!d)dd?(?!d).*MMMM/.test(picture.replace(/'[^']*'/g, ''))) return word.replace('veljače', 'veljača');
  if (content === 'CREATEDATE \\@ "d MMMM yyyy" \\* CardText' && word === 'two thousand twenty-eight') return '1 February 2027';
  const [, value, format] = /^(\S+) \\\* (\w+)$/.exec(content) ?? [];
  const [wrong, right] = format === 'DollarText' ? DOLLARS[value] ?? [] : /^=0\.(5|55|99|995|999)$/.test(value) ? [NO_FORM, ONE[format]] : [];
  if (right !== undefined) assert.equal(word, wrong, content);
  return right;
}

for (const [file, n, mistakes] of [['o1-pictures-fields', 280, 16], ['o1-pictures-controls', 280, 16], ['n1-words', 328, 20], ['n2-numerals', 511, 35], ['s1-switches', 123, 1]]) {
  test(`${file}: all ${n} as Word has them${mistakes ? `, but for ${mistakes} it gets wrong` : ''}`, async () => {
    const ours = await read(file), all = ANSWERS.filter((a) => a.file === file);
    assert.equal(all.length, n);
    for (const { id, language, content, word } of all) assert.equal(ours.get(id), corrected(content, word) ?? word, `${id} ${language} ${content}`);
    assert.equal(all.filter(({ content, word }) => corrected(content, word) !== undefined).length, mistakes);
  });
}

test('g1-capitals: all 294 as Word has them, but for the marks it drops from a capital, the last sigma and the accents of Greek outside Greece', async () => {
  const ours = await read('g1-capitals', { small_caps: 'upper' });
  const straight = (s) => s.replace(/\u2019/g, "'");                   // what w:caps draws is in Word's text save, which has a curly apostrophe straight
  const all = ANSWERS.filter((a) => a.file === 'g1-capitals'), why = { marks: [], sigma: [], greek: [], other: [] };
  assert.equal(all.length, 294);
  for (const { id, kind, language, word } of all) {
    const mine = kind === 'case switch' ? ours.get(id) : straight(ours.get(id));
    if (mine === word) continue;
    if (['el', 'el-CY'].includes(language) && marksKept(word, mine)) why.greek.push(id);
    else if (['fr-FR', 'el-GR'].includes(language) && marksKept(mine, word)) why.marks.push(id);
    else if (mine.replace(/ς/g, 'σ') === word.replace(/ς/g, 'σ')) why.sigma.push(id);
    else why.other.push(id);
  }
  assert.deepEqual(why, {
    marks: ['C049', 'C053', 'C054', 'C127', 'C129', 'C130', 'C131', 'C132', 'C133', 'C135', 'C136', 'C137', 'C138'],
    sigma: ['C026', 'C027', 'C110', 'C122'],
    greek: ['C109', 'C113', 'C114', 'C115', 'C119', 'C120', 'C121', 'C125', 'C126'],
    other: ['C282'],
  });
  assert.equal(ours.get('C282'), 'µM ſO IS ⅷ Ⓐ ꭓ');                       // small capitals leave ⓐ, which w:caps draws as Ⓐ: small_caps: upper writes them as w:caps
  // small capitals are written as the text has them, unless a reading asks
  const stored = await read('g1-capitals');
  for (const { id, content } of all.filter(({ kind }) => kind === 'w:smallCaps')) assert.equal(stored.get(id), content);
});

test('a language Word wasn\'t asked about has the names of the one nearest it, in its script, and the runtime\'s where there is none', () => {
  assert.equal(field('d MMM yyyy', 'en-SG', 9, 4), '4 Sep 2027');
  assert.equal(field('d MMM yyyy', 'de', 3, 4), '4 Mrz 2027');
  assert.equal(field('MMMM', 'sr-Cyrl-BA', 2, 4), 'фебруар');
  assert.equal(field('MMMM', 'sr-Latn-BA', 2, 4), 'februar');
  assert.equal(field('MMMM', 'PL_pl', 2, 4), 'luty');
  assert.equal(field('dddd d MMMM', 'dv-MV', 2, 1), 'ހޯމަ 1 ފެބްރުއަރީ');                     // an English name before round 2
  assert.equal(field('MMMM', 'pa-Arab', 2, 4), field('MMMM', 'pa-Arab-PK', 2, 4));           // never Gurmukhi's
  assert.notEqual(field('MMMM', 'pa-Arab', 2, 4), field('MMMM', 'pa-IN', 2, 4));
});

test('French has 1er before a long month alone, and a Japanese, Korean or Chinese control is in English', () => {
  for (const write of [field, control]) {
    assert.equal(write('dddd d MMMM yyyy', 'fr-CA', 4, 1), 'jeudi 1er avril 2027');
    for (const [picture, text] of [['d MMM', '1 avr.'], ['d/MM/yyyy', '1/04/2027'], ['dd MMMM', '01 avril'], ['MMMM d', 'avril 1'], ['d', '1'],
      ['d  MMMM', '1  avril'], ["d 'de' MMMM", '1 de avril'], ['d, MMMM', '1, avril'], ['d MMMM', '1er avril']]) assert.equal(write(picture, 'fr-FR', 4, 1), text);
    assert.equal(write('d MMMM', 'fr-FR', 4, 21), '21 avril');
    assert.equal(write('d MMMM', 'it-IT', 4, 1), '1 aprile');
  }
  for (const [language, month] of [['ja-JP', '2月'], ['ko-KR', '2월'], ['zh-TW', '二月']]) {
    assert.equal(field('MMMM', language, 2, 1), month);
    assert.equal(control('MMMM', language, 2, 1), 'February');
  }
});

test('\\* Caps: the words in capitals Word leaves alone, and the last of a text, which it goes by another rule for', () => {
  const caps = (text, language = 'en-US') => applyGeneralSwitches(FieldInstruction.parse('QUOTE "" \\* Caps'), text, { numberSymbols: NumberSymbols.DEFAULT, language });
  for (const [text, word] of [["the DON'T", "The DON'T"], ['the DON’T', 'The DON’T'], ["the ROCK'N'ROLL", "The ROCK'N'ROLL"], ["the NASA's", "The NASA's"], ["the O'NEIL end", "The O'NEIL End"],
    ['in the USA.', 'In The USA.'], ['the 1990S', 'The 1990S'], ["the 1990'S", "The 1990'S"], ['the USAʼ', 'The USAʼ'], ['the 12Abc end', 'The 12Abc End'], ['the 12aBC', 'The 12abc'], ['12Abc', '12abc'],
    ["the O'NEIL", "The O'neil"], ['in the USA', 'In The Usa'], ['def 12ABC', 'Def 12abc'], ['the 1A2', 'The 1a2'], ['the 1A2 end', 'The 1A2 End'], ['the A12B', 'The A12B'], ["the A'B", "The A'B"],
    ["DON'T", "Don't"], ['USA', 'Usa'], ['IN THE USA', 'In The Usa']]) assert.equal(caps(text), word, text);
});

test('\\* FirstCap: what stops it, and what it passes over', () => {
  const first = (text) => applyGeneralSwitches(FieldInstruction.parse('QUOTE "" \\* FirstCap'), text, { numberSymbols: NumberSymbols.DEFAULT, language: 'en-US' });
  for (const [text, word] of [['½usa', '½Usa'], ['²usa', '²Usa'], ['(usa', '(Usa'], ['‘usa', '‘Usa'], ['ʼusa', 'ʼusa'], ['\u0301usa', '\u0301usa'], ['٣usa', '٣usa'], ['12abc', '12abc'], ["'usa", "'usa"]]) assert.equal(first(text), word, text);
});

test('a text of several numbers in a number format is worked out as a formula (core-ts-names-2)', () => {
  const arabic = (text, symbols = NumberSymbols.DEFAULT) => applyGeneralSwitches(FieldInstruction.parse('QUOTE "" \\* Arabic'), text, { numberSymbols: symbols, language: 'en-US' });
  for (const [text, result] of [['3 cats and 4 dogs', '7'], ['10:30', '40'], ['12-5', '7'], ['3 * 4', '12'], ['(5) and 7', '2'], ['1,234', '1234'], ['12,5', '17'], ['no numbers', 'no numbers'],
    ['3 * -2', '-6'], ['6 / -2', '-3'], ['3 - -2', '5'], ['3 + -2', '1'], ['-5', '-5'], ['555-1234', '-679'], ['1/0', '1/0'], ['0/0 and 5', '0/0 and 5']]) assert.equal(arabic(text), result, text);
});

test('letters by a language, past what the round asks in a text', () => {
  assert.deepEqual(['de-DE', 'de-CH', 'de', 'de-AT', 'en-US'].map((l) => upperCase('aß', l, true)), ['ASS', 'ASS', 'ASS', 'Aß', 'Aß']);
  assert.deepEqual([upperCase('ß', 'de-DE', true), upperCase('a ß b', 'de-DE', true), upperCase('ßa', 'de-DE', true)], ['ß', 'A ß B', 'ßA']);
  assert.deepEqual(['de-DE', 'en-US'].map((l) => CaseMapping.upper('aß', l)), ['Aß', 'Aß']);
  assert.deepEqual([upperCase('ⓐ', 'en-US', true), upperCase('ⓐ', 'en-US')], ['ⓐ', 'Ⓐ']);
  for (const language of ['el-GR', 'el', 'el-CY']) assert.deepEqual(['ΟΔΟΣ', 'Σ', 'ΣΣ', 'ΣΑΣ’Σ', 'ΟΔΟΣ2'].map((t) => lowerCase(t, language)), ['οδος', 'ς', 'σς', 'σας’ς', 'οδος2']);
  assert.equal(lowerCase('ΟΔΟΣ ΟΔΟΣ', 'en-US'), 'οδοσ οδοσ');
  assert.equal(lowerCase('ႠႥ', 'ka-GE'), 'აჵ'.replace('ჵ', String.fromCodePoint(0x10a5 + 0x30)));
  assert.deepEqual(['ǆep', 'ǳep', 'ǅep'].map((t) => titleCase(t, 'hr-HR')), ['ǅep', 'ǲep', 'ǅep']);
});
