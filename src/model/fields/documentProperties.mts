// CR-012 phase 5a: what DOCPROPERTY and the document-information fields read, docx4j's
// org.docx4j.model.fields.docproperty.DocPropertyResolver (its #244, #277 and CR-067 section 16, measured in Word 365).
import type * as core from '@docx4j/generated-objects-ts/modules/org_docx4j_docProps_core';
import type * as custom from '@docx4j/generated-objects-ts/modules/org_docx4j_docProps_custom';
import type * as extended from '@docx4j/generated-objects-ts/modules/org_docx4j_docProps_extended';
import { calendarText, clockMs } from '../calendarText.mjs';
import { type WallClock, wallClockIn } from '../dateZone.mjs';
import { instantOfProperty } from './dates.mjs';

/** The three properties parts' contents, each undefined where the package lacks the part or it can't be read. */
export interface DocumentPropertiesParts {
  readonly core?: core.CoreProperties | undefined;
  readonly app?: extended.Properties | undefined;
  readonly custom?: custom.Properties | undefined;
}

export type PropertiesRole = keyof DocumentPropertiesParts;

/** A property the package holds no value for: `result` is what Word shows for DOCPROPERTY of it, no switches applied. */
export class PropertyAbsentError extends Error {
  constructor(key: string, readonly result: string) {
    super(`No value found for DOCPROPERTY ${key}`);
  }
}

/** A field's value that can't be found: it keeps its cached result. */
export class NoFieldValueError extends Error {}

const first = (literal: unknown): string | undefined => {
  const v = typeof literal === 'object' && literal !== null && 'value' in literal && 'name' in literal ? (literal as { value: unknown }).value : literal;
  return (v as { content?: string[] } | undefined)?.content?.[0];
};

/** Word's names for the core properties, and what each reads. */
const CORE: Readonly<Record<string, (c: core.CoreProperties) => unknown>> = {
  Author: (c) => first(c.creator),
  Comments: (c) => first(c.description),
  CreateTime: (c) => first(c.created),
  Keywords: (c) => c.keywords,
  LastPrinted: (c) => calendarText(c.lastPrinted),
  LastSavedBy: (c) => c.lastModifiedBy,
  LastSavedTime: (c) => first(c.modified),
  RevisionNumber: (c) => c.revision,
  Subject: (c) => first(c.subject),
  Title: (c) => first(c.title),
};

/** Word's names for the application properties, and what each reads. */
const APP: Readonly<Record<string, (p: extended.Properties) => unknown>> = {
  Characters: (p) => p.characters,
  CharactersWithSpaces: (p) => p.charactersWithSpaces,
  Company: (p) => p.company,
  HyperlinkBase: (p) => p.hyperlinkBase,
  Lines: (p) => p.lines,
  Manager: (p) => p.manager,
  NameofApplication: (p) => p.application,
  Pages: (p) => p.pages,
  Paragraphs: (p) => p.paragraphs,
  Security: (p) => p.docSecurity,
  Template: (p) => p.template,
  TotalEditingTime: (p) => p.totalTime,
  Words: (p) => p.words,
};

const UNKNOWN = 'Error! Unknown document property name.';

/**
 * What Word gives DOCPROPERTY for a built-in property with no value, its part gone or holding nothing alike. The rest are
 * Word's own, whatever the file says (its clock, its counts, its name): they keep the cached result.
 */
const WITHOUT_A_VALUE: Readonly<Record<string, string>> = {
  Title: UNKNOWN, Subject: UNKNOWN, Author: UNKNOWN, Keywords: UNKNOWN, Comments: UNKNOWN, LastSavedBy: UNKNOWN,
  Company: '', Manager: '', HyperlinkBase: '', LastSavedTime: '', LastPrinted: '', RevisionNumber: '1', TotalEditingTime: '0',
};

/** Word's built-in names nothing here reads: not unknown names, so without a custom property of the name they keep the cached result. */
const NOT_READ = ['Bytes', 'Category', 'Format', 'HiddenSlides', 'MMClips', 'Notes', 'Slides'];

/** A name as the list spells it, matched in any case, as Word matches one. */
const inAnyCase = (names: readonly string[], key: string): string | undefined => {
  const wanted = key.toLowerCase();
  return names.find((name) => name.toLowerCase() === wanted);
};

/**
 * A property's value by the name DOCPROPERTY gives it, in any case: a built-in one, else a custom one. Throws
 * `PropertyAbsentError` where Word shows a result of its own for want of a value, `NoFieldValueError` for the rest. `needs`
 * is called with the part looked in.
 */
export function documentProperty(parts: DocumentPropertiesParts, key: string, needs?: (role: PropertiesRole) => void): string {
  const coreName = inAnyCase(Object.keys(CORE), key);
  const appName = coreName === undefined ? inAnyCase(Object.keys(APP), key) : undefined;
  let value: unknown;
  if (coreName !== undefined) {
    needs?.('core');
    value = parts.core && CORE[coreName]!(parts.core);
  } else if (appName !== undefined) {
    needs?.('app');
    value = parts.app && APP[appName]!(parts.app);
  } else {
    needs?.('custom');
    const properties = parts.custom?.property ?? [];
    const property = properties.find((p) => p.name === key) ?? properties.find((p) => p.name?.toLowerCase() === key.toLowerCase());
    if (property === undefined) throw inAnyCase(NOT_READ, key) === undefined ? new PropertyAbsentError(key, UNKNOWN) : new NoFieldValueError(key);
    value = property.lpwstr ?? calendarText(property.filetime ?? property.date);
  }
  if (value !== undefined && value !== null) return String(value);
  const word = WITHOUT_A_VALUE[coreName ?? appName ?? ''];
  if (word === undefined) throw new NoFieldValueError(key);            // Word's own value, or a custom property of a type not read
  throw new PropertyAbsentError(key, word);
}

/**
 * The date a property holds, for DOCPROPERTY's `\@` picture, by the name the field gives it; undefined for one that is no date. A custom property is its date
 * alone, as Word shows it, its time midnight (CR-042 section 14.6): the day the file states, which is nominal (docx4j CR-067). A built-in one is its
 * instant on the wall clock of `zone`, as CREATEDATE and SAVEDATE have it.
 */
export function datePropertyOf(parts: DocumentPropertiesParts, key: string, zone: string | undefined): WallClock | undefined {
  const coreName = inAnyCase(Object.keys(CORE), key);
  if (coreName !== undefined) {
    if (!/^(?:CreateTime|LastSavedTime|LastPrinted)$/.test(coreName)) return undefined;
    const value = parts.core && CORE[coreName]!(parts.core);
    const date = value === undefined || value === null ? undefined : instantOfProperty(String(value));
    return date && wallClockIn(date, zone);
  }
  if (inAnyCase(Object.keys(APP), key) !== undefined) return undefined;
  const properties = parts.custom?.property ?? [];
  const property = properties.find((p) => p.name === key) ?? properties.find((p) => p.name?.toLowerCase() === key.toLowerCase());
  if (property === undefined || property.lpwstr !== undefined) return undefined;
  const { year, month, day } = (property.filetime ?? property.date ?? {}) as { year?: number; month?: number; day?: number };
  const ms = clockMs({ year, month, day });
  return ms === undefined ? undefined : wallClockIn(new Date(ms), 'UTC');
}
