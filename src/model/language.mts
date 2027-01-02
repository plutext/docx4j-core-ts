// CR-042 (the portfolio's language policy): the language that stands in where a document names none, one for a package's readers and
// writers, and never the machine's.

/** What stands in where neither the document, nor `pkg.defaultLanguage`, nor a reading's `default_language` says. */
export const DEFAULT_LANGUAGE = 'en-US';

/**
 * RFC 5646's `Language-Tag` (section 2.1): a `langtag`, a private-use tag or a grandfathered one, case-insensitively. A
 * tag this grammar accepts is well formed (section 2.2.9); whether its subtags are registered is not asked.
 */
const LANGUAGE_TAG = new RegExp('^(?:'
  + '(?:[a-z]{2,3}(?:-[a-z]{3}){0,3}|[a-z]{4}|[a-z]{5,8})' // language, with up to three extlang
  + '(?:-[a-z]{4})?' // script
  + '(?:-(?:[a-z]{2}|[0-9]{3}))?' // region
  + '(?:-(?:[a-z0-9]{5,8}|[0-9][a-z0-9]{3}))*' // variants
  + '(?:-[a-wyz0-9](?:-[a-z0-9]{2,8})+)*' // extensions
  + '(?:-x(?:-[a-z0-9]{1,8})+)?' // private use
  + '|x(?:-[a-z0-9]{1,8})+'
  + '|en-GB-oed|i-(?:ami|bnn|default|enochian|hak|klingon|lux|mingo|navajo|pwn|tao|tay|tsu)|sgn-(?:BE-FR|BE-NL|CH-DE)'
  + ')$', 'i');

/** A BCP 47 tag as given, trimmed; undefined for anything that isn't well formed. */
export function languageTagOf(value: unknown): string | undefined {
  const s = typeof value === 'string' ? value.trim() : '';
  return LANGUAGE_TAG.test(s) ? s : undefined;
}

/** The same, refusing one that isn't well formed with a `RangeError`, so that a mistyped tag can't select the default unnoticed. */
export function assertLanguageTag(value: unknown): string {
  const tag = languageTagOf(value);
  if (tag === undefined) throw new RangeError(`'${String(value)}' is not a well-formed BCP 47 language tag, such as en-US or tr-TR`);
  return tag;
}

/** A tag's first subtag, in small letters: `tr` for `tr-TR`, `az` for `az-Latn-AZ`; `''` where there is none. */
export function primaryLanguageOf(language: string | undefined): string {
  return (language ?? '').trim().split(/[-_]/, 1)[0]!.toLowerCase();
}

/**
 * The scripts, by ISO 15924 code, whose languages fill a slot of their own in a new document's `w:lang` and `w:themeFontLang`: the
 * portfolio's list for all three engines (its language policy, section 8.1; Jason, 2027-01-01), which follows the scripts Word gives
 * the East Asian or the complex-script font ([MS-OI29500] 17.3.2.26). Tibetan, Ethiopic, Georgian, Armenian and Mongolian aren't among them.
 */
export const EAST_ASIAN_SCRIPTS: ReadonlySet<string> = new Set(['Jpan', 'Hans', 'Hant', 'Kore',
  'Hani', 'Hira', 'Kana', 'Hrkt', 'Hang', 'Bopo']);                    // the parts of ja, zh and ko, for a tag that states one
export const COMPLEX_SCRIPTS: ReadonlySet<string> = new Set(['Arab', 'Hebr', 'Syrc', 'Thaa', 'Nkoo', 'Thai', 'Laoo', 'Khmr', 'Mymr',
  'Deva', 'Beng', 'Guru', 'Gujr', 'Orya', 'Taml', 'Telu', 'Knda', 'Mlym', 'Sinh']);

/** ES2020's `Intl.Locale`, which this build's `lib` has no type for. */
const { Locale } = Intl as unknown as { Locale: new (tag: string) => { maximize(): { script?: string } } };

/** The script a language is written in, an ISO 15924 code: the one its tag states, else its usual one (CLDR's likely subtags); undefined where nobody can tell. */
export function scriptOf(language: string): string | undefined {
  try {
    return new Locale(language).maximize().script;
  } catch {
    return undefined;                                                  // a grandfathered or private-use tag
  }
}

/** The slot a language fills by itself, by its script; `latin` for any other. */
export function scriptSlotOf(language: string): 'latin' | 'eastAsia' | 'bidi' {
  const script = scriptOf(language);
  return script === undefined ? 'latin' : EAST_ASIAN_SCRIPTS.has(script) ? 'eastAsia' : COMPLEX_SCRIPTS.has(script) ? 'bidi' : 'latin';
}

/** The languages a new document states: `createPackage`'s options. */
export interface DocumentLanguages {
  /**
   * The language of the document's text, a BCP 47 tag (`en-AU`): the document defaults' `w:lang`, and the settings part's
   * `w:themeFontLang`, by which Word chooses the theme's fonts. `en-US` by default. One written in an East Asian or a complex script
   * (`ja-JP`, `he-IL`) fills that script's slot in both too, where the option below for it isn't given. `null` states none, and Word
   * then takes its own Windows' region. A tag that isn't well formed is refused with a `RangeError`.
   */
  language?: string | null;
  /** The language of Chinese, Japanese and Korean text (`ja-JP`), which chooses the theme's font for it. */
  eastAsianLanguage?: string;
  /** The language of text in a complex script, Arabic, Hebrew, Thai or Devanagari say (`he-IL`), which chooses the theme's font for it. */
  complexScriptLanguage?: string;
}

/** A `w:lang` or `w:themeFontLang`'s attributes. */
export interface LanguageSlots {
  val?: string;
  eastAsia?: string;
  bidi?: string;
}

/**
 * What a new document's `w:lang` and `w:themeFontLang` say for these options (CR-042 section 3.3); undefined for an element it leaves
 * out. An East Asian or complex-script language isn't `w:themeFontLang`'s `w:val`, since Word chooses the font of Latin text by that:
 * `ja-JP` there would put English words and digits in Yu Mincho. Nor is a slot nobody chose stated there.
 */
export function languageSlotsOf(options: DocumentLanguages): { lang?: LanguageSlots; themeFontLang?: LanguageSlots } {
  const given = (tag: string | undefined): string | undefined => (tag === undefined ? undefined : assertLanguageTag(tag));
  const language = options.language === null ? undefined : assertLanguageTag(options.language ?? DEFAULT_LANGUAGE);
  const own = language === undefined ? 'latin' : scriptSlotOf(language);
  const eastAsia = given(options.eastAsianLanguage) ?? (own === 'eastAsia' ? language : undefined);
  const bidi = given(options.complexScriptLanguage) ?? (own === 'bidi' ? language : undefined);
  const slots = (all: LanguageSlots): LanguageSlots | undefined => {
    const stated = Object.fromEntries(Object.entries(all).filter(([, tag]) => tag !== undefined)) as LanguageSlots;
    return Object.keys(stated).length === 0 ? undefined : stated;
  };
  const lang = slots({ val: language, eastAsia: eastAsia ?? language, bidi: bidi ?? (language === undefined ? undefined : 'ar-SA') } as LanguageSlots);
  const themeFontLang = slots({ val: language === undefined || own === 'latin' ? language : DEFAULT_LANGUAGE, eastAsia, bidi } as LanguageSlots);
  return { ...(lang && { lang }), ...(themeFontLang && { themeFontLang }) };
}
