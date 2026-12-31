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
