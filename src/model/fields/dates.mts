// CR-012 phase 5a: a date field's text, as Word writes it (WD REQ-524): in a `\@` picture, docx4j's
// FormattingSwitchHelper.formatDate over Java's SimpleDateFormat, and in none, its WindowsDateFormats (docx4j CR-089 phase
// 10, measured in Word's rounds cr089-at1 to -at4). The month and day names are Word's own (CR-042 sections 13 and 14), the Gregorian
// calendar's in ASCII digits whatever the language; AM and PM are Windows' own for it. Never the host's language.
import { type WallClock, wallClockIn } from '../dateZone.mjs';
import { primaryLanguageOf, scriptOf } from '../language.mjs';
import { lowerCase } from '../letterCase.mjs';
import { EAST_ASIAN_HALF_DAY, EAST_ASIAN_LETTER, eastAsianPart } from './eastAsianDates.mjs';
import { WINDOWS_DATE_FORMATS } from './windowsDateFormats.generated.mjs';
import { WORD_DATE_NAMES } from './wordDateNames.generated.mjs';

/** One culture's patterns: short date, long time, AM, PM. */
interface Culture { readonly name: string; readonly shortDate: string; readonly longTime: string; readonly am: string; readonly pm: string }

const EN_US: Culture = { name: 'en-US', shortDate: 'M/d/yyyy', longTime: 'h:mm:ss tt', am: 'AM', pm: 'PM' };
let cultures: Map<string, Culture> | undefined;

/**
 * Windows' culture for a language tag (`de-DE`): that culture; for a language alone (`de`) or one whose region Windows has
 * no culture for, the language's own country's (`de-DE`), else its first; undefined where Windows has none of the language.
 */
function cultureOf(lang: string | undefined): Culture | undefined {
  const tag = (lang ?? '').trim().replace(/_/g, '-').toLowerCase();
  if (tag === '') return undefined;
  if (cultures === undefined) {
    cultures = new Map();
    for (const row of WINDOWS_DATE_FORMATS.split('\n')) {
      const [name, shortDate, longTime, am, pm] = row.split('\t') as [string, string, string, string, string];
      cultures.set(name.toLowerCase(), { name, shortDate, longTime, am, pm });
    }
  }
  const language = tag.split('-')[0]!;
  const own = cultures.get(tag) ?? cultures.get(`${language}-${language}`);
  if (own !== undefined) return own;
  for (const [name, culture] of cultures) if (name.startsWith(`${language}-`)) return culture;
  return undefined;
}

/** Windows' short date pattern for a language (`d/MM/yyyy` for `en-AU`), en-US's where it has none. */
export function shortDatePattern(lang: string | undefined): string {
  return (cultureOf(lang) ?? EN_US).shortDate;
}

/** The language's locale where the runtime has its names, else en-US: `Intl` itself would fall back to the host's. */
function localeOf(lang: string): string {
  try {
    return Intl.DateTimeFormat.supportedLocalesOf(lang)[0] ?? 'en-US';
  } catch {
    return 'en-US';                                                    // no language tag
  }
}

/** One language's names: its months alone and beside their day, its short months, its days of the week from Sunday. */
interface Names { readonly months: string[]; readonly dated: string[]; readonly shortMonths: string[]; readonly days: string[]; readonly shortDays: string[] }

let wordNames: Map<string, Names> | undefined;
/** What `nearestNames` found for a tag the table hasn't. */
const nearest = new Map<string, Names | undefined>();

/** A tag as the names are kept by: small letters, with hyphens. */
const keyOf = (lang: string): string => lang.trim().replace(/_/g, '-').toLowerCase();

/**
 * A language's names: the tag's own, Word's or, where Word has none for the region, Windows'; else those of the first one that shares most of it, in the
 * same script (`de-XX` has `de`'s, and a Kashmiri in Devanagari not those in Arabic letters).
 */
function wordNamesOf(lang: string): Names | undefined {
  if (wordNames === undefined) {
    wordNames = new Map();
    for (const row of WORD_DATE_NAMES.split('\n')) {
      const [tags, ...columns] = row.split('\t') as [string, ...string[]];
      const [months, dated, shortMonths, days, shortDays] = columns.map((c) => c.split('|')) as [string[], string[], string[], string[], string[]];
      const names = { months, dated: dated.length === 1 ? months : dated, shortMonths, days, shortDays };
      for (const tag of tags.split(' ')) wordNames.set(keyOf(tag), names);
    }
  }
  const key = keyOf(lang);
  const own = wordNames.get(key);
  if (own !== undefined) return own;
  if (!nearest.has(key)) nearest.set(key, nearestNames(key, wordNames));
  return nearest.get(key);
}

/** The names of the first tag that has the most of this one's subtags, and its script, where it has one anyone can tell. */
function nearestNames(key: string, table: ReadonlyMap<string, Names>): Names | undefined {
  const script = scriptOf(key);
  const subtags = key.split('-');
  for (let n = subtags.length; n > 0; n--) {
    const start = subtags.slice(0, n).join('-');
    const relatives = [start, ...[...table.keys()].filter((tag) => tag.startsWith(`${start}-`))];
    const names = table.get(relatives.find((tag) => table.has(tag) && (script === undefined || scriptOf(tag) === script)) ?? '');
    if (names !== undefined) return names;
  }
  return undefined;
}

/**
 * A month's or weekday's name in a language, in a field and a date control alike (CR-042 sections 13 and 14): `wordNamesOf`'s, in the form a month has
 * beside its day where `dated` (Polish `1 lutego`, `luty`). In a language neither Word nor Windows has, the runtime's, as it stands alone, and English where
 * the runtime hasn't it either: never the machine's, which is what Word takes for a region it doesn't recognise.
 */
function nameOf(clock: WallClock, part: 'month' | 'weekday', length: 'long' | 'short', lang: string, dated = false): string {
  const date = new Date(Date.UTC(2000, clock.month - 1, clock.day));
  date.setUTCFullYear(clock.year);
  const names = wordNamesOf(lang);
  if (names !== undefined) {
    if (part === 'weekday') return (length === 'long' ? names.days : names.shortDays)[date.getUTCDay()]!;
    return (length === 'short' ? names.shortMonths : dated ? names.dated : names.months)[date.getUTCMonth()]!;
  }
  return new Intl.DateTimeFormat(localeOf(lang), { timeZone: 'UTC', calendar: 'gregory', numberingSystem: 'latn', [part]: length } as Intl.DateTimeFormatOptions).format(date);
}

const pad = (n: number, width: number): string => String(n).padStart(width, '0');

/** The AM or PM of a language: Windows' (de-DE's are empty), else the runtime's, in capitals. */
function designator(clock: WallClock, lang: string): string {
  const culture = cultureOf(lang);
  if (culture !== undefined) return clock.hour < 12 ? culture.am : culture.pm;
  const locale = localeOf(lang);
  const value = new Intl.DateTimeFormat(locale, { hour: 'numeric', hour12: true, timeZone: 'UTC' })
    .formatToParts(new Date(Date.UTC(2000, 0, 1, clock.hour))).find((p) => p.type === 'dayPeriod')?.value;
  return value?.toLocaleUpperCase(locale) ?? (clock.hour < 12 ? 'AM' : 'PM');
}

/** What Word shows for a picture with a part its language hasn't, a Korean `E`. */
const UNKNOWN_CHARACTER = 'Error! Unknown character in picture string.';

/** A part of a date its language hasn't. */
class NoSuchPart extends Error {}

/**
 * An instant in a `\@` picture (`d MMMM yyyy`, `h:mm am/pm`), on the wall clock of `zone`, its names in `lang` (en-US where
 * none is known). A letter that is no part of a date is itself, as in Word: `tt`, or the `t` of a `the` without its quotes, `t129`. Throws for a picture with a
 * quote that doesn't end, and for one in another script with no part of a date in it, Thai Word's `ว ดดดด ปปปป`, which is a date where it was written: the field keeps its cached result.
 */
export function formatInPicture(picture: string, date: Date, lang: string | undefined, zone: string | undefined): string {
  return formatClock(picture, wallClockIn(date, zone), lang);
}

/** The same, of a wall clock already read (a date parsed from a text, which names no zone). */
export function formatClock(picture: string, clock: WallClock, lang = EN_US.name): string {
  const items = itemsOf(picture);
  if (items.every((item) => 'literal' in item) && /(?![A-Za-z])\p{L}/u.test(picture.replace(/'[^']*'/g, ''))) throw new Error(`No date part in ${picture}`);
  try {
    return writeItems(items, clock, lang);
  } catch (e) {
    if (e instanceof NoSuchPart) return UNKNOWN_CHARACTER;
    throw e;
  }
}

/** An item of a picture: text as it stands, a run of one letter that stands for a part of the date (`a` for AM or PM), or an East Asian part (`eastAsianPart`). */
export type PictureItem = { readonly literal: string } | { readonly field: string } | { readonly eastAsian: string };

/**
 * A picture's items written for a date, as Word writes them in a field and a date control alike. A month is in the form it has beside its day
 * only where the day comes before it in the picture, whatever stands between (`1 2027 lutego`, but `luty 1`); in Lithuanian, either side. In French
 * the first of a month is `1er` where one space and the long name follow it: `1er avril`, but `1 avr.` and `1/avril`. And what stands between the parts
 * of a date has the language's own comma or hyphen (`punctuated`).
 *
 * `own` is the language the East Asian parts go by, where that isn't `lang`: a date control's, whose names may be in English. Throws for a part it hasn't.
 */
export function writeItems(items: readonly PictureItem[], clock: WallClock, lang: string, own = lang): string {
  const language = primaryLanguageOf(lang);
  const fields = items.map((item) => ('field' in item ? item.field : ''));
  const firstDay = fields.findIndex((f) => f === 'd' || f === 'dd');
  return items.map((item, i) => {
    if ('literal' in item) return punctuated(item.literal, lang);
    if ('eastAsian' in item) {
      const next = items.slice(i + 1).find((other) => !('literal' in other) || other.literal.trim() !== '');
      const before = items[i - 1];
      const part = EAST_ASIAN_HALF_DAY.test(item.eastAsian) && primaryLanguageOf(own) === 'ii' ? designator(clock, own) : eastAsianPart(item.eastAsian, clock, own, {
        beforeYear: next !== undefined && 'literal' in next && next.literal.trimStart().startsWith('年'),
        afterEra: before !== undefined && 'eastAsian' in before && /^g/i.test(before.eastAsian),
      });
      if (part === undefined) throw new NoSuchPart(`No date part ${item.eastAsian} in ${own}`);
      return part;
    }
    const n = item.field.length;
    switch (item.field[0]) {
      case 'M': return n >= 3 ? nameOf(clock, 'month', n >= 4 ? 'long' : 'short', lang, firstDay >= 0 && (firstDay < i || language === 'lt')) : pad(clock.month, n);
      case 'd':
        if (n === 3 || n === 4) return nameOf(clock, 'weekday', n === 4 ? 'long' : 'short', lang);
        return n === 1 && clock.day === 1 && language === 'fr' && isSpace(items[i + 1]) && fields[i + 2]?.startsWith('MMMM') ? '1er' : pad(clock.day, n);
      case 'y': return n === 2 ? pad(clock.year % 100, 2) : pad(clock.year, n);
      case 'H': return pad(clock.hour, n);
      case 'h': return pad(clock.hour % 12 === 0 ? 12 : clock.hour % 12, n);
      case 'm': return pad(clock.minute, n);
      case 's': return pad(clock.second, n);
      default: return designator(clock, lang);
    }
  }).join('');
}

const isSpace = (item: PictureItem | undefined): boolean => item !== undefined && 'literal' in item && item.literal === ' ';

/** The languages whose comma in a date is the Arabic one, of those Word has names of (the round core-ts-names-3); Sindhi, Kurdish and Punjabi where they are in Arabic letters. */
const ARABIC_COMMA = /^(?:ar|fa|prs|ps|ur|ug|syr|dv)(?:-|$)|^(?:sd|ku|pa)-arab(?:-|$)/;

/** What a picture has between the parts of a date, as Word writes it in a language: an Arabic comma for a comma, `،`, and in Hebrew and Yiddish a dash for a hyphen, `1–2–2027`. */
function punctuated(literal: string, lang: string): string {
  const key = keyOf(lang);
  if (ARABIC_COMMA.test(key)) return literal.replace(/,/g, '\u060c');
  return /^(?:he|yi)(?:-|$)/.test(key) ? literal.replace(/-/g, '\u2013') : literal;
}

/** Word's picture letters, whichever case it takes them in, as the field each names: `M` (month), `d`, `y`, `H`, `h`, `m`, `s`. */
const LETTERS: Readonly<Record<string, string>> = { M: 'M', d: 'd', D: 'd', y: 'y', Y: 'y', H: 'H', h: 'h', m: 'm', s: 's' };

/** A picture's items: runs of one letter, `am/pm` in any case and `a/p` in small letters, text in single quotes, and any other character itself. */
function itemsOf(picture: string): PictureItem[] {
  const out: PictureItem[] = [];
  let i = 0;
  while (i < picture.length) {
    const c = picture[i]!;
    if (c === "'") {
      const close = picture.indexOf("'", i + 1);
      if (close < 0) throw new Error(`Unterminated quote in ${picture}`);
      out.push({ literal: picture.slice(i + 1, close) });
      i = close + 1;
    } else if (picture.startsWith('a/p', i) || /^am\/pm/i.test(picture.slice(i, i + 5))) {
      out.push({ field: 'a' });
      i += picture[i + 1] === '/' ? 3 : 5;
    } else if (EAST_ASIAN_HALF_DAY.test(picture.slice(i, i + 4))) {
      out.push({ eastAsian: picture.slice(i, i + 4) });
      i += 4;
    } else {
      let end = i + 1;
      while (picture[end] === c) end++;
      const run = picture.slice(i, end);
      const letter = LETTERS[c];
      if (letter !== undefined) out.push({ field: letter.repeat(run.length) });
      else if (EAST_ASIAN_LETTER.test(c)) out.push({ eastAsian: run });
      else out.push({ literal: run });
      i = end;
    }
  }
  return out;
}

/**
 * An instant as Word writes a date field with no picture: the short date, a space and the long time of the document's
 * default language, in Windows' patterns for it, or in en-US's where the document names none or Windows has none of it.
 */
export function shortDateLongTime(date: Date, lang: string | undefined, zone: string | undefined): string {
  const culture = cultureOf(lang) ?? EN_US;
  const clock = wallClockIn(date, zone);
  return `${inWindowsPattern(culture.shortDate, clock, culture)} ${inWindowsPattern(culture.longTime, clock, culture)}`;
}

/**
 * The date a document property holds, where its field has no picture: the short date of the document's default language and, where it is `timed`, the time to the
 * minute, in Windows' patterns. Word writes it in the format its own computer is set to, whatever the document says, which no reader can know.
 */
export function shortDateOf(clock: WallClock, lang: string | undefined, timed: boolean): string {
  const culture = cultureOf(lang) ?? EN_US;
  const date = inWindowsPattern(culture.shortDate, clock, culture);
  return timed ? `${date} ${inWindowsPattern(culture.longTime.replace(/[:.]s+/, ''), clock, culture)}` : date;
}

/** A Windows date or time pattern applied; a quoted text or a character after `\` is itself, as is any other character. */
function inWindowsPattern(pattern: string, clock: WallClock, culture: Culture): string {
  return pattern.replace(/'([^']*)(?:'|$)|"([^"]*)(?:"|$)|\\(.)|(d+|M+|y+|h+|H+|m+|s+|t+|g+)/gs, (_m, single?: string, double?: string, escaped?: string, run?: string) => {
    if (run === undefined) return single ?? double ?? escaped ?? '';
    const n = run.length;
    const width = Math.min(n, 2);
    switch (run[0]) {
      case 'd': return n >= 3 ? nameOf(clock, 'weekday', n >= 4 ? 'long' : 'short', culture.name) : pad(clock.day, width);
      case 'M': return n >= 3 ? nameOf(clock, 'month', n >= 4 ? 'long' : 'short', culture.name) : pad(clock.month, width);
      case 'y': return n <= 2 ? pad(clock.year % 100, n) : pad(clock.year, n);
      case 'h': return pad(clock.hour % 12 === 0 ? 12 : clock.hour % 12, width);
      case 'H': return pad(clock.hour, width);
      case 'm': return pad(clock.minute, width);
      case 's': return pad(clock.second, width);
      case 'g': return new Intl.DateTimeFormat(localeOf(culture.name), { era: 'short', timeZone: 'UTC' }).formatToParts(new Date(Date.UTC(2000, 0, 1))).find((p) => p.type === 'era')?.value ?? 'AD';
      default: {
        const text = clock.hour < 12 ? culture.am : culture.pm;
        return n === 1 ? text.slice(0, 1) : text;
      }
    }
  });
}

// --- a date read from text ----------------------------------------------------------------------------

/** The forms a field's text is read as a date in, docx4j's DateFormatInferencer's international ones: day before month. */
const DATE_FORMS: readonly RegExp[] = [
  /^(?<y>\d{4})(?<M>\d{2})(?<d>\d{2})$/,
  /^(?<d>\d{1,2})-(?<M>\d{1,2})-(?<y>\d{4})(?: (?<H>\d{1,2}):(?<m>\d{2})(?::(?<s>\d{2}))?)?$/,
  /^(?<y>\d{4})-(?<M>\d{1,2})-(?<d>\d{1,2})(?:[ T](?<H>\d{1,2}):(?<m>\d{2})(?::(?<s>\d{2}))?Z?)?$/i,
  /^(?<y>\d{4})-(?<M>\d{1,2})-(?<d>\d{1,2}) (?<H>\d{1,2}):(?<m>\d{2}):(?<s>\d{2})\.\d{1,3}$/,
  /^(?<d>\d{1,2})\/(?<M>\d{1,2})\/(?<y>\d{4})(?: (?<H>\d{1,2}):(?<m>\d{2}):(?<s>\d{2}))?$/,
  /^(?<d>\d{1,2}) (?<name>[a-z]{3,}) (?<y>\d{4})(?: (?<H>\d{1,2}):(?<m>\d{2})(?::(?<s>\d{2}))?)?$/i,
];
const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];

/**
 * The wall clock a field's text states, where it is in a form docx4j reads as a date (`13/04/2013`, `2013-04-13`,
 * `13 Apr 2013`), day before month, a month named in English; undefined for any other text, on which `\@` has no effect.
 * An impossible day or month rolls over, as Java's lenient reading has it.
 */
export function dateOfText(text: string): WallClock | undefined {
  for (const form of DATE_FORMS) {
    const g = form.exec(text)?.groups;
    if (!g) continue;
    let month = Number(g.M ?? 0);
    if (g.name !== undefined) {
      const name = g.name.toLowerCase();
      month = MONTHS.findIndex((m) => m === name || m.slice(0, 3) === name) + 1;
      if (month === 0) return undefined;
    }
    const date = new Date(Date.UTC(2000, month - 1, Number(g.d), Number(g.H ?? 0), Number(g.m ?? 0), Number(g.s ?? 0)));
    date.setUTCFullYear(Number(g.y), month - 1, Number(g.d));
    date.setUTCHours(Number(g.H ?? 0), Number(g.m ?? 0), Number(g.s ?? 0), 0);
    return wallClockIn(date, 'UTC');
  }
  return undefined;
}

// A text that is a date and nothing else, docx4j's forms (TextWorth.isDate): its year has four digits, and it may have a time and a zone after it.
const TIME = String.raw`(?:(?:\s*T|,?\s+)\d{1,2}:\d{2}(?::\d{2}(?:[.,]\d{1,9})?)?(?:\s?[AaPp]\.?[Mm]\.?)?\s?(?:Z|[-+]\d{2}:?\d{2})?)?`;
const WEEKDAY = String.raw`(?:\p{L}{2,20}\.?,?\s)?`;
const ORDINAL = String.raw`(?:\.|st|nd|rd|th|er|º)?`;
const OF = String.raw`(?:\sde)?`;
const MONTH_NAME = String.raw`(?<name>\p{L}[\p{L}\p{M}]{0,20})`;
const WHOLE_DATES: readonly RegExp[] = [
  String.raw`\d{4}(?<sep>[-/.])(?<M>\d{1,2})\k<sep>(?<d>\d{1,2})`,
  String.raw`(?<d>\d{1,2})(?<sep>[-/.])(?<M>\d{1,2})\k<sep>\d{4}`,
  String.raw`\d{4}\s?[年년]\s?(?<M>\d{1,2})\s?[月월]\s?(?<d>\d{1,2})\s?[日일]`,
  String.raw`${WEEKDAY}(?<d>\d{1,2})${ORDINAL}${OF}[\s-]${MONTH_NAME}\.?,?${OF}[\s-]\d{4}`,
  String.raw`${WEEKDAY}${MONTH_NAME}\.?\s(?<d>\d{1,2})${ORDINAL},?\s\d{4}`,
].map((form) => new RegExp(`^${form}${TIME}$`, 'u'));

let monthNames: Set<string> | undefined;
/** A month's name as `monthNames` has it: in small letters, with no point after a short one. */
const monthKey = (name: string): string => lowerCase(name.normalize('NFC'), undefined).replace(/\.$/, '');

/** Whether a word is a month's name, long or short, in any language Word or Windows has names for. */
function isMonthName(word: string): boolean {
  if (monthNames === undefined) {
    monthNames = new Set();
    for (const row of WORD_DATE_NAMES.split('\n')) {
      for (const name of row.split('\t').slice(1, 4).join('|').split('|')) if (name.length > 1) monthNames.add(monthKey(name));
    }
  }
  return monthNames.has(monthKey(word));
}

/**
 * Whether the whole text is a date, with a time or not: `2027-12-08T20:05:06`, `8/12/2027`, `8.12.2027`, `8 December 2027`, `Dec 8, 2027`, `2027年12月8日`. A date
 * is no sum, though Word makes one of it (CR-042 section 14.8). `8/12/27` and `10:30` could be something else, and so could a date among other words.
 */
export function isDate(text: string): boolean {
  const t = text.trim();
  if (t.length < 8 || t.length > 80) return false;
  for (const form of WHOLE_DATES) {
    const g = form.exec(t)?.groups;
    if (!g) continue;
    const day = Number(g.d), month = g.name === undefined ? Number(g.M) : 1;
    const is = (d: number, m: number): boolean => d >= 1 && d <= 31 && m >= 1 && m <= 12;
    if ((is(day, month) || (form === WHOLE_DATES[1] && is(month, day))) && (g.name === undefined || isMonthName(g.name))) return true;
  }
  return false;
}

const W3CDTF = /^(\d{4})(?:-(\d{2})(?:-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?)?)?(Z|[+-]\d{2}:\d{2})?$/;

/**
 * A core property's date and time (W3CDTF, ISO 8601), or undefined. A value with no offset and a date alone are UTC, as Word
 * reads a core property's (docx4j CR-067 section 12.2, measured); to the minute, as Word shows a file's time.
 */
export function instantOfProperty(value: string): Date | undefined {
  const m = W3CDTF.exec(value.trim());
  if (!m) return undefined;
  const offset = m[7] === undefined || m[7] === 'Z' ? 0 : (m[7][0] === '-' ? -1 : 1) * (Number(m[7].slice(1, 3)) * 60 + Number(m[7].slice(4)));
  const [year, month, day, hour, minute] = [m[1], m[2] ?? 1, m[3] ?? 1, m[4] ?? 0, m[5] ?? 0].map(Number) as [number, number, number, number, number];
  const date = new Date(Date.UTC(year, month - 1, day, hour, minute));
  if (date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day || hour > 24 || minute > 59) return undefined;   // no such date
  return new Date(date.getTime() - offset * 60_000);
}
