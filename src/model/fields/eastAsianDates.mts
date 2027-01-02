// CR-042 section 14.6: the East Asian parts of a date picture, in a `\@` picture and a date control's `w:dateFormat` alike, as Word 365 writes them
// (its round core-ts-japanese, 510 pictures): `ggge年M月d日` is `令和9年12月8日`, and `aaa` `水`. The picture asks for them, whatever the language: an
// English or a German date has them in Japanese. Only Chinese and Korean have others of their own.
import { primaryLanguageOf, scriptOf } from '../language.mjs';
import type { WallClock } from '../dateZone.mjs';

/** The letters that ask for one: an era (`g`, `G`), its year (`e`, `E`), a month (`O`) and a day (`A`) in Chinese numerals, a weekday (`aaa`). */
export const EAST_ASIAN_LETTER = /^[gGeEOAa]/;
/** The one that is a word: morning or afternoon. */
export const EAST_ASIAN_HALF_DAY = 'AMPM';

/** An era of Japan's: the day it began, by the year, month and day as one number, its name, and its letter. The first of the name stands for it. */
const ERAS: readonly (readonly [from: number, name: string, letter: string])[] = [
  [20190501, '令和', 'R'], [19890108, '平成', 'H'], [19261225, '昭和', 'S'], [19120730, '大正', 'T'], [18681023, '明治', 'M'],
];
const DIGITS = '〇一二三四五六七八九';

/** A number up to 99 in Chinese numerals: `十二`, `二十`, `三十一`. */
function numeral(n: number): string {
  const [tens, units] = [Math.floor(n / 10), n % 10];
  return (tens > 1 ? DIGITS[tens]! : '') + (tens > 0 ? '十' : '') + (units > 0 ? DIGITS[units]! : '');
}

/** A year digit by digit, its zero a circle outside China: `二○二七`, `二〇二七`. */
const yearInNumerals = (year: number, zero: string): string => [...String(year)].map((d) => (d === '0' ? zero : DIGITS[Number(d)]!)).join('');

/** A run of one letter cut into the parts it is read as, the longest first: `gggg` is `ggg` and `g`. */
const cut = (run: string, longest: number): string[] => run.match(new RegExp(`.{1,${longest}}`, 'gs'))!;

/**
 * A run of one of the letters (or `AMPM`) written for a date; undefined where the language has no such part, which Word refuses. `beforeYear` is whether the
 * word for a year, `年`, follows: an era's first year is `元年` there, and 1 anywhere else.
 *
 * A date before the first era, Meiji, has its year of our own calendar and no era. Word has 1 January 1900 in a control for any date before that day,
 * another date than the document's, which isn't copied (section 13.6). Nor is the weekday of a text in Japanese of no region, `a`.
 */
export function eastAsianPart(run: string, clock: WallClock, language: string, beforeYear: boolean): string | undefined {
  const primary = primaryLanguageOf(language);
  const chinese = primary === 'zh' ? (scriptOf(language) === 'Hant' ? 'traditional' : 'simplified') : undefined;
  const korean = primary === 'ko';
  if (run === EAST_ASIAN_HALF_DAY) return (chinese ? ['上午', '下午'] : korean ? ['오전', '오후'] : ['午前', '午後'])[clock.hour < 12 ? 0 : 1];

  const era = ERAS.find(([from]) => (clock.year * 100 + clock.month) * 100 + clock.day >= from);
  const year = era === undefined ? clock.year : clock.year - Math.floor(era[0] / 10000) + 1;
  const each = (longest: number, write: (part: string) => string): string => cut(run, longest).map(write).join('');
  switch (run[0]) {
    case 'g':
      if (chinese === 'traditional') return '';
      if (korean) return each(3, () => '단기');
      return era === undefined ? '' : each(3, (part) => [era[2], era[1][0]!, era[1]][part.length - 1]!);
    case 'G':
      if (chinese === 'traditional') return '';
      if (korean) return undefined;
      return era === undefined ? '' : each(2, (part) => era[1].slice(0, part.length));
    case 'e':
      if (chinese === 'simplified') return String(clock.year);
      if (chinese || korean) return run;
      return beforeYear && year === 1 && run.length === 1 ? '元' : each(2, (part) => String(year).padStart(part.length, '0'));
    case 'E':
      if (korean) return undefined;
      if (chinese) return yearInNumerals(clock.year, chinese === 'simplified' ? '〇' : '○');
      return each(2, (part) => (part.length === 2 || era === undefined ? yearInNumerals(clock.year, '○') : beforeYear && year === 1 ? '元' : numeral(year)));
    case 'O': return korean ? undefined : each(1, () => numeral(clock.month));
    case 'A': return korean ? undefined : each(1, () => numeral(clock.day));
    default: {
      if (chinese) return run;
      const day = new Date(Date.UTC(2000, clock.month - 1, clock.day));
      day.setUTCFullYear(clock.year, clock.month - 1, clock.day);
      return each(3, (part) => (part.length === 3 ? (korean ? '일월화수목금토' : '日月火水木金土')[day.getUTCDay()]! : 'a'));
    }
  }
}
