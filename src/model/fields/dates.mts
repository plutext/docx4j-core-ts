// CR-012 phase 5a: a date field's text, as Word writes it (WD REQ-524): in a `\@` picture, docx4j's
// FormattingSwitchHelper.formatDate over Java's SimpleDateFormat, and in none, its WindowsDateFormats (docx4j CR-089 phase
// 10, measured in Word's rounds cr089-at1 to -at4). The month and day names are Word's own (CR-042 section 13), the Gregorian
// calendar's in ASCII digits whatever the language; AM and PM are Windows' own for it. Never the host's language.
import { type WallClock, wallClockIn } from '../dateZone.mjs';
import { primaryLanguageOf } from '../language.mjs';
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

/** One language's names as Word writes them: its months alone and beside their day, its short months, its days of the week from Sunday. */
interface Names { readonly months: string[]; readonly dated: string[]; readonly shortMonths: string[]; readonly days: string[]; readonly shortDays: string[] }

let wordNames: Map<string, Names> | undefined;

/** Word's own names of a language, where Word was asked: the tag's, else those of the first one asked that shares most of it (`en-SG`, `sr-Latn-BA`). */
function wordNamesOf(lang: string): Names | undefined {
  if (wordNames === undefined) {
    wordNames = new Map();
    for (const row of WORD_DATE_NAMES.split('\n')) {
      const [tags, ...columns] = row.split('\t') as [string, ...string[]];
      const [months, dated, shortMonths, days, shortDays] = columns.map((c) => c.split('|')) as [string[], string[], string[], string[], string[]];
      const names = { months, dated: dated.length === 1 ? months : dated, shortMonths, days, shortDays };
      for (const tag of tags.split(' ')) wordNames.set(tag.toLowerCase(), names);
    }
  }
  const subtags = lang.trim().replace(/_/g, '-').toLowerCase().split('-');
  for (let n = subtags.length; n > 0; n--) {
    const start = subtags.slice(0, n).join('-');
    const own = wordNames.get(start);
    if (own !== undefined) return own;
    for (const [tag, names] of wordNames) if (tag.startsWith(`${start}-`)) return names;
  }
  return undefined;
}

/**
 * A month's or weekday's name in a language as Word writes it, in a field and a date control alike (CR-042 section 13): Word's own, from its
 * rounds, in the form a month has beside its day where `dated` (Polish `1 lutego`, `luty`). In a language Word wasn't asked about, the
 * runtime's, as it stands alone, and English where the runtime hasn't it either.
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

/**
 * An instant in a `\@` picture (`d MMMM yyyy`, `h:mm am/pm`), on the wall clock of `zone`, its names in `lang` (en-US where
 * none is known). Throws for a picture holding a letter that is no part of a date outside quotes, which docx4j's refuses
 * too: the field keeps its cached result.
 */
export function formatInPicture(picture: string, date: Date, lang: string | undefined, zone: string | undefined): string {
  return formatClock(picture, wallClockIn(date, zone), lang);
}

/** The same, of a wall clock already read (a date parsed from a text, which names no zone). */
export function formatClock(picture: string, clock: WallClock, lang = EN_US.name): string {
  return writeItems(itemsOf(picture), clock, lang);
}

/** An item of a picture: text as it stands, or a run of one letter that stands for a part of the date (`a` for AM or PM). */
export type PictureItem = { readonly literal: string } | { readonly field: string };

/**
 * A picture's items written for a date, as Word writes them in a field and a date control alike. A month is in the form it has beside its day
 * only where the day comes before it in the picture, whatever stands between (`1 2027 lutego`, but `luty 1`); in Lithuanian, either side. In French
 * the first of a month is `1er` before its long name: `1er avril`, `1 avr.`. In Arabic and Persian a comma is theirs, `،` (the round core-ts-language).
 */
export function writeItems(items: readonly PictureItem[], clock: WallClock, lang: string): string {
  const language = primaryLanguageOf(lang);
  const fields = items.map((item) => ('field' in item ? item.field : ''));
  const firstDay = fields.findIndex((f) => f === 'd' || f === 'dd');
  return items.map((item, i) => {
    if ('literal' in item) return language === 'ar' || language === 'fa' ? item.literal.replace(/,/g, '\u060c') : item.literal;
    const n = item.field.length;
    switch (item.field[0]) {
      case 'M': return n >= 3 ? nameOf(clock, 'month', n >= 4 ? 'long' : 'short', lang, firstDay >= 0 && (firstDay < i || language === 'lt')) : pad(clock.month, n);
      case 'd':
        if (n === 3 || n === 4) return nameOf(clock, 'weekday', n === 4 ? 'long' : 'short', lang);
        return n === 1 && clock.day === 1 && language === 'fr' && /^M{4}/.test(fields.slice(i + 1).find((f) => f !== '') ?? '') ? '1er' : pad(clock.day, n);
      case 'y': return n === 2 ? pad(clock.year % 100, 2) : pad(clock.year, n);
      case 'H': return pad(clock.hour, n);
      case 'h': return pad(clock.hour % 12 === 0 ? 12 : clock.hour % 12, n);
      case 'm': return pad(clock.minute, n);
      case 's': return pad(clock.second, n);
      default: return designator(clock, lang);
    }
  }).join('');
}

/** Word's picture letters, whichever case it takes them in, as the field each names: `M` (month), `d`, `y`, `H`, `h`, `m`, `s`. */
const LETTERS: Readonly<Record<string, string>> = { M: 'M', d: 'd', D: 'd', y: 'y', Y: 'y', H: 'H', h: 'h', m: 'm', s: 's' };

/** A picture's items: runs of one letter, `am/pm` in any case, text in single quotes, and any other character itself. */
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
    } else if (/^am\/pm/i.test(picture.slice(i, i + 5))) {
      out.push({ field: 'a' });
      i += 5;
    } else {
      let end = i + 1;
      while (picture[end] === c) end++;
      const run = picture.slice(i, end);
      const letter = LETTERS[c];
      if (letter !== undefined) out.push({ field: letter.repeat(run.length) });
      else if (/[A-Za-z]/.test(c)) throw new Error(`No date part ${run} in ${picture}`);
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
  /^(?<y>\d{4})-(?<M>\d{1,2})-(?<d>\d{1,2})(?:[ T](?<H>\d{1,2}):(?<m>\d{2})(?::(?<s>\d{2}))?)?$/i,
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
