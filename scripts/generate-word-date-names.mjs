#!/usr/bin/env node
// Writes src/model/fields/wordDateNames.generated.mts, the month and day names a date field and a date control are written in, by language (CR-042
// sections 13 and 14), from what Word 365 wrote on twelve dates of 2027 in six pictures (test/language/names/names.tsv and names-2.tsv) and, where Word has
// no names of a language's own or has them wrong, from Windows' own table (windows.tsv there):
//
//   node scripts/generate-word-date-names.mjs [--check]
//
// With --check, the file is compared, not written.
import { createHash } from 'node:crypto';
import { readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = dirname(dirname(fileURLToPath(import.meta.url)));
const dir = 'test/language/names/';
const SOURCES = ['names.tsv', 'names-2.tsv', 'windows.tsv'].map((name) => ({ name, bytes: readFileSync(join(root, dir, name)) }));
const rowsOf = (i) => SOURCES[i].bytes.toString('utf8').trimEnd().split('\n').map((line) => line.split('\t'));
const DAYS = [4, 2, 3, 1, 7, 5, 4, 2, 7, 6, 4, 3];                     // the twelve dates, one a month

/**
 * Word's own misspellings, corrected here (CR-042 section 13.6, the portfolio's policy of 2027-01-02), as CLDR spells them, and Windows' own table does beside a day (alone it
 * has the Turkmen and Azeri ones wrong too): four Belarusian
 * months after a day (WD-017 in its list of Word defects), Turkmen June and July with an l for their first letter, and an Azeri January with a Latin j.
 */
const CORRECTED = {
  'be-BY': { лютыа: 'лютага', жнівеня: 'жніўня', верасеня: 'верасня', снежаня: 'снежня' },
  'tk-TM': { lýun: 'iýun', lýul: 'iýul' },
  'az-Cyrl-AZ': { jанвар: 'јанвар' },
};
/** The languages in which Word puts a month in another form after its day; in any other, what Windows has in that place isn't used, as Word doesn't. */
const DATED = new Set(['pl', 'cs', 'sk', 'ru', 'uk', 'be', 'lt', 'el', 'hr']);

/** language -> picture -> the twelve names, the day before and the year after taken off; a field's where a control has others. */
const names = new Map();
for (const [languages, kind, picture, ...written] of [...rowsOf(0), ...rowsOf(1)]) {
  if (kind === 'control') continue;
  for (const language of languages.split(' ')) {
    const of = names.get(language) ?? new Map();
    names.set(language, of.set(picture, written.map((text, m) => {
      let name = text;
      if (picture.startsWith('d M')) {
        const day = /^1er /.test(text) && DAYS[m] === 1 ? '1er ' : `${DAYS[m]} `;    // French, which the code knows
        if (!name.startsWith(day)) throw new Error(`${language} ${picture}: no day first in ${text}`);
        name = name.slice(day.length);
      }
      if (picture.endsWith('yyyy')) {
        if (!name.endsWith(' 2027')) throw new Error(`${language} ${picture}: no year last in ${text}`);
        name = name.slice(0, -5);
      }
      if (name === '' || /[|\t\n]/.test(name)) throw new Error(`${language} ${picture}: ${text}`);
      return CORRECTED[language]?.[name] ?? name;
    })));
  }
}

/** The seven days of the week, Sunday first, from the twelve dates, which hold each at least once. */
function week(language, written) {
  const out = [];
  written.forEach((name, m) => {
    const day = new Date(Date.UTC(2027, m, DAYS[m])).getUTCDay();
    if (out[day] !== undefined && out[day] !== name) throw new Error(`${language}: ${out[day]} and ${name}`);
    out[day] = name;
  });
  if (out.length !== 7 || out.includes(undefined)) throw new Error(`${language}: a day missing`);
  return out;
}

/** language -> its months, the months after their day, the short months, the days and the short days, each joined by `|`. */
const table = new Map();
for (const [language, of] of names) {
  const [dated, alone, short, shortAlone] = ['d MMMM yyyy', 'MMMM yyyy', 'd MMM yyyy', 'MMM yyyy'].map((p) => of.get(p).join('|'));
  if (short !== shortAlone) throw new Error(`${language}: a short month with two forms`);
  table.set(language, [alone, dated, short, week(language, of.get('dddd')).join('|'), week(language, of.get('ddd')).join('|')]);
}
// A language that isn't English and is written in it: a region Word doesn't recognise, whose names it takes from the machine, and Thailand. Each is left out, for
// Windows' own names below, or for its nearest relative's, which the code finds (Word's own Thai, by the tag `th`).
const ENGLISH = table.get('en-US').join('\t');
for (const [language, row] of table) if (!language.startsWith('en') && row.join('\t') === ENGLISH) table.delete(language);
for (const [languages, months, dated, ...rest] of rowsOf(2)) {
  for (const language of languages.split(' ')) {
    const word = table.get(language);
    if (language.startsWith('hr')) table.set(language, [months, language === 'hr-HR' ? word[1] : dated, ...word.slice(2)]);   // the right form in each place
    else if (word === undefined || language === 'ps-AF') table.set(language, [months, DATED.has(language.split('-')[0]) ? dated : months, ...rest]);
    else throw new Error(`${language}: Word has names of its own`);
  }
}
table.set('hr', table.get('hr-HR'));

const sets = new Map();
for (const [language, [months, dated, ...rest]] of table) {
  const row = [months, dated === months ? '' : dated, ...rest].join('\t');
  sets.set(row, [...(sets.get(row) ?? []), language]);
}
const text = [...sets].map(([row, languages]) => `${languages.join(' ')}\t${row}`).join('\n');
const out = `// The month and day names a date field and a date control are written in, by language: the ones Word 365 writes, read from its own saves of Word's
// rounds (CR-042 sections 13 and 14; ${dir}), and Windows' own where Word has none for the region. What Word gets wrong is corrected (section 13.6).
//
// Generated by scripts/generate-word-date-names.mjs: ${table.size} languages, ${sets.size} sets of names. Do not edit; run the script instead. From
${SOURCES.map(({ name, bytes }) => `//   ${dir}${name} (SHA-256 ${createHash('sha256').update(bytes).digest('hex')})`).join('\n')}

/**
 * A set of names a row, its columns apart by tabs, the names in one apart by \`|\`: the languages (apart by spaces), the months, the months beside
 * their day where they differ, the short months, the days of the week from Sunday, the short days.
 */
export const WORD_DATE_NAMES: string = ${JSON.stringify(text)};
`;
const target = join(root, 'src/model/fields/wordDateNames.generated.mts');
if (process.argv[2] === '--check') {
  if (readFileSync(target, 'utf8') !== out) {
    console.error(`${target} differs from ${dir}`);
    process.exit(1);
  }
  console.log(`${target} is ${dir}'s (${table.size} languages)`);
} else {
  writeFileSync(target, out);
  console.log(`wrote ${target}: ${table.size} languages, ${sets.size} sets, ${out.length} characters`);
}
