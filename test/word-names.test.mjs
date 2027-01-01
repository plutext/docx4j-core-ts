// CR-042 section 13: month and day names, capitals, numbers in a format and the order of a field's switches, held to Word 365's round
// core-ts-names (test/language/names/).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { CaseMapping, formatDate, PlainText, Texts, WordprocessingMLPackage } from '../dist/index.mjs';
import { formatClock } from '../dist/model/fields/dates.mjs';
import { lowerCase, titleCase, upperCase } from '../dist/model/letterCase.mjs';
import { applyGeneralSwitches } from '../dist/model/fields/formattingSwitches.mjs';
import { FieldInstruction } from '../dist/model/fields/FieldInstruction.mjs';
import { NumberSymbols } from '../dist/model/fields/NumberSymbols.mjs';

const here = dirname(fileURLToPath(import.meta.url)), dir = join(here, 'language', 'names');
const rows = (name) => readFileSync(join(dir, name), 'utf8').replace(/\n$/, '').split('\n').map((l) => l.split('\t'));
const ANSWERS = rows('answers.tsv').map(([file, id, kind, language, content, word]) => ({ file, id, kind, language, content, word }));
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
  assert.equal(sums.length, 9);
  for (const [sum, name] of sums) assert.equal(createHash('sha1').update(readFileSync(join(dir, name))).digest('hex'), sum, name);
  execFileSync(process.execPath, [join(here, '..', 'scripts', 'generate-word-date-names.mjs'), '--check'], { stdio: 'pipe' });
});

test('every month and day of the week in 118 languages, in a field and in a control: all 16,992 as Word has them but for four Belarusian months it misspells', () => {
  let n = 0;
  const corrected = new Map();
  for (const [language, kind, picture, ...word] of rows('names.tsv')) {
    word.forEach((text, m) => {
      for (const write of kind === 'both' ? [field, control] : [kind === 'field' ? field : control]) {
        const ours = write(picture, language, m + 1, DAYS[m]);
        if (language === 'be-BY' && ours !== text) corrected.set(text, ours);
        else assert.equal(ours, text, `${write.name} ${language} ${picture}`);
        n++;
      }
    });
  }
  assert.equal(n, 16992);
  // Word's own mistake, WD-017 in the portfolio's list, which isn't copied (section 13.6)
  assert.deepEqual([...corrected], [['2 лютыа 2027', '2 лютага 2027'], ['2 жнівеня 2027', '2 жніўня 2027'], ['7 верасеня 2027', '7 верасня 2027'], ['3 снежаня 2027', '3 снежня 2027']]);
});

const NO_FORM = 'Error! Number cannot be represented in specified format.';
/** What Word gets wrong, and isn't copied (section 13.6): a Belarusian month, an error from 0.5 up to 1, and dollars cut apart from their cents. */
const ONE = { CardText: 'one', OrdText: 'first', Ordinal: '1st', Arabic: '1', ArabicDash: '- 1 -', roman: 'i', Roman: 'I', alphabetic: 'a', Alphabetic: 'A', Hex: '1' };
const DOLLARS = { '=-0.5': ['zero and 50/100', NO_FORM], '=0.995': ['zero and 00/100', 'one and 00/100'], '=0.999': ['zero and 00/100', 'one and 00/100'],
  '=14.999': ['fourteen and 00/100', 'fifteen and 00/100'], '=999999.999': ['nine hundred ninety-nine thousand nine hundred ninety-nine and 00/100', NO_FORM] };
function corrected(content, word) {
  if (word.includes('лютыа')) return word.replace(/лютыа/g, 'лютага');
  const [, value, format] = /^(\S+) \\\* (\w+)$/.exec(content) ?? [];
  const [wrong, right] = format === 'DollarText' ? DOLLARS[value] ?? [] : /^=0\.(5|55|99|995|999)$/.test(value) ? [NO_FORM, ONE[format]] : [];
  if (right !== undefined) assert.equal(word, wrong, content);
  return right;
}

for (const [file, n, mistakes] of [['o1-pictures-fields', 280, 7], ['o1-pictures-controls', 280, 7], ['n1-words', 328, 20], ['n2-numerals', 511, 35], ['s1-switches', 123, 0]]) {
  test(`${file}: all ${n} as Word has them${mistakes ? `, but for ${mistakes} it gets wrong` : ''}`, async () => {
    const ours = await read(file), all = ANSWERS.filter((a) => a.file === file);
    assert.equal(all.length, n);
    for (const { id, language, content, word } of all) assert.equal(ours.get(id), corrected(content, word) ?? word, `${id} ${language} ${content}`);
    assert.equal(all.filter(({ content, word }) => corrected(content, word) !== undefined).length, mistakes);
  });
}

test('g1-capitals: all 294 as Word has them but for an accent in France\'s French, which is kept here', async () => {
  const ours = await read('g1-capitals', { small_caps: 'upper' });
  const straight = (s) => s.replace(/\u2019/g, "'");                   // what w:caps draws is in Word's text save, which has a curly apostrophe straight
  const all = ANSWERS.filter((a) => a.file === 'g1-capitals'), differ = [];
  assert.equal(all.length, 294);
  for (const { id, kind, language, content, word } of all) {
    const mine = kind === 'case switch' ? ours.get(id) : straight(ours.get(id));
    if (mine !== word) differ.push([id, language, mine.normalize('NFD').replace(/[\u0300-\u0302]/g, '') === word.normalize('NFD').replace(/[\u0300-\u0302]/g, '')]);
  }
  // small capitals leave ⓐ, which w:caps draws as Ⓐ: small_caps: upper writes them as w:caps (C282)
  assert.deepEqual(differ.pop(), ['C282', 'en-US', false]);
  assert.deepEqual(differ, ['C127', 'C129', 'C130', 'C131', 'C132', 'C133', 'C135', 'C136', 'C137', 'C138'].map((id) => [id, 'fr-FR', true]));
  // small capitals are written as the text has them, unless a reading asks
  const stored = await read('g1-capitals');
  for (const { id, content } of all.filter(({ kind }) => kind === 'w:smallCaps')) assert.equal(stored.get(id), content);
});

test('a language Word wasn\'t asked about has the names of the one nearest it, and the runtime\'s where there is none', () => {
  assert.equal(field('d MMM yyyy', 'en-SG', 9, 4), '4 Sep 2027');
  assert.equal(field('d MMM yyyy', 'de', 3, 4), '4 Mrz 2027');
  assert.equal(field('MMMM', 'sr-Cyrl-BA', 2, 4), 'фебруар');
  assert.equal(field('MMMM', 'sr-Latn-BA', 2, 4), 'februar');
  assert.equal(field('MMMM', 'PL_pl', 2, 4), 'luty');
  assert.equal(field('MMMM', 'ast-ES', 2, 4), new Intl.DateTimeFormat('ast-ES', { month: 'long', timeZone: 'UTC' }).format(new Date(Date.UTC(2027, 1, 4))));
  assert.equal(field('dddd d MMMM', 'dv-MV', 2, 1), 'Monday 1 February');
});

test('French has 1er before a long month alone, and a Japanese, Korean or Chinese control is in English', () => {
  for (const write of [field, control]) {
    assert.equal(write('dddd d MMMM yyyy', 'fr-CA', 4, 1), 'jeudi 1er avril 2027');
    for (const [picture, text] of [['d MMM', '1 avr.'], ['d/MM/yyyy', '1/04/2027'], ['dd MMMM', '01 avril'], ['MMMM d', 'avril 1'], ['d', '1']]) assert.equal(write(picture, 'fr-FR', 4, 1), text);
    assert.equal(write('d MMMM', 'fr-FR', 4, 21), '21 avril');
    assert.equal(write('d MMMM', 'it-IT', 4, 1), '1 aprile');
  }
  for (const [language, month] of [['ja-JP', '2月'], ['ko-KR', '2월'], ['zh-TW', '二月']]) {
    assert.equal(field('MMMM', language, 2, 1), month);
    assert.equal(control('MMMM', language, 2, 1), 'February');
  }
});

test('\\* Caps: the words in capitals Word leaves alone (docx4j\'s rule, 126 texts of four rounds)', () => {
  const caps = (text, language = 'en-US') => applyGeneralSwitches(FieldInstruction.parse('QUOTE "" \\* Caps'), text, NumberSymbols.DEFAULT, language);
  for (const [text, word] of [["the DON'T", "The DON'T"], ['the DON’T', 'The DON’T'], ["the ROCK'N'ROLL", "The ROCK'N'ROLL"], ["the NASA's", "The NASA's"], ["the O'NEIL", "The O'neil"], ["the O'NEIL end", "The O'NEIL End"],
    ['in the USA', 'In The Usa'], ['in the USA.', 'In The USA.'], ['def 12ABC', 'Def 12abc'], ['the 1990S', 'The 1990S'], ["the 1990'S", "The 1990'S"], ['the USAʼ', 'The USAʼ'], ["DON'T", "Don't"]]) assert.equal(caps(text), word);
});

test('letters by a language, past what the round asks in a text', () => {
  assert.deepEqual(['de-DE', 'de-CH', 'de', 'de-AT', 'en-US'].map((l) => upperCase('ß', l, true)), ['SS', 'SS', 'SS', 'ß', 'ß']);
  assert.deepEqual(['de-DE', 'en-US'].map((l) => CaseMapping.upper('ß', l)), ['ß', 'ß']);
  assert.deepEqual([upperCase('ⓐ', 'en-US', true), upperCase('ⓐ', 'en-US')], ['ⓐ', 'Ⓐ']);
  assert.deepEqual(['ΟΔΟΣ', 'Σ', 'ΣΣ', 'ΣΑΣ’Σ', 'ΟΔΟΣ2'].map((t) => lowerCase(t, 'el-GR')), ['οδος', 'ς', 'σσ', 'σας’ς', 'οδος2']);
  assert.deepEqual(['el', 'el-CY', 'en-US'].map((l) => lowerCase('ΟΔΟΣ', l)), ['οδοσ', 'οδοσ', 'οδοσ']);
  assert.deepEqual(['ǆep', 'ǳep', 'ǅep'].map((t) => titleCase(t, 'hr-HR')), ['ǅep', 'ǲep', 'ǅep']);
});
