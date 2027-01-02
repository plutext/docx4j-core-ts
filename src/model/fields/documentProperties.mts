// CR-012 phase 5a: what DOCPROPERTY and the document-information fields read, docx4j's
// org.docx4j.model.fields.docproperty.DocPropertyResolver (its #244, #277 and CR-067 section 16, measured in Word 365).
import type * as core from '@docx4j/generated-objects-ts/modules/org_docx4j_docProps_core';
import type * as custom from '@docx4j/generated-objects-ts/modules/org_docx4j_docProps_custom';
import type * as extended from '@docx4j/generated-objects-ts/modules/org_docx4j_docProps_extended';
import { calendarText, clockMs, zoneMinutes } from '../calendarText.mjs';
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

/** A custom property by its name, in any case where none has it as it is written. */
function customProperty(parts: DocumentPropertiesParts, key: string): custom.Properties.Property | undefined {
  const properties = parts.custom?.property ?? [];
  return properties.find((p) => p.name === key) ?? properties.find((p) => p.name?.toLowerCase() === key.toLowerCase());
}

/**
 * A property's value by the name DOCPROPERTY gives it, in any case: a built-in one, else a custom one. Throws
 * `PropertyAbsentError` where Word shows a result of its own for want of a value, `NoFieldValueError` for the rest. `needs`
 * is called with the part looked in. A custom property that is a number has the document's `decimal` symbol, and one that is a yes or a no is `Y` or `N`, as in Word.
 */
export function documentProperty(parts: DocumentPropertiesParts, key: string, needs?: (role: PropertiesRole) => void, decimal = '.'): string {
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
    const property = customProperty(parts, key);
    if (property === undefined) throw inAnyCase(NOT_READ, key) === undefined ? new PropertyAbsentError(key, UNKNOWN) : new NoFieldValueError(key);
    value = property.lpwstr ?? calendarText(property.filetime ?? property.date)
      ?? (property.bool === undefined ? (property.r8 ?? property.i4)?.toString().replace('.', decimal) : property.bool ? 'Y' : 'N');
  }
  if (value !== undefined && value !== null) return String(value);
  const word = WITHOUT_A_VALUE[coreName ?? appName ?? ''];
  if (word === undefined) throw new NoFieldValueError(key);            // Word's own value, or a custom property of a type not read
  throw new PropertyAbsentError(key, word);
}

/** The date a document property holds: a wall clock, and whether its time is part of it. */
export interface PropertyDate { readonly clock: WallClock; readonly timed: boolean }

/**
 * The date a property holds, for DOCPROPERTY, by the name the field gives it; undefined for one that is no date. It is on the wall clock of `zone`, as CREATEDATE
 * and SAVEDATE have theirs, one that states no zone taken as UTC. A custom property is its day there alone, as Word shows it, so that 13:00 UTC on
 * 8 December is 9 December in Sydney (CR-042 section 14.7).
 */
export function datePropertyOf(parts: DocumentPropertiesParts, key: string, zone: string | undefined): PropertyDate | undefined {
  const coreName = inAnyCase(Object.keys(CORE), key);
  if (coreName !== undefined) {
    if (!/^(?:CreateTime|LastSavedTime|LastPrinted)$/.test(coreName)) return undefined;
    const value = parts.core && CORE[coreName]!(parts.core);
    const date = value === undefined || value === null ? undefined : instantOfProperty(String(value));
    return date && { clock: wallClockIn(date, zone), timed: true };
  }
  if (inAnyCase(Object.keys(APP), key) !== undefined) return undefined;
  const property = customProperty(parts, key);
  if (property === undefined || property.lpwstr !== undefined) return undefined;
  const calendar = (property.filetime ?? property.date ?? {}) as Parameters<typeof clockMs>[0] & { timezone?: number };
  const ms = clockMs(calendar);
  return ms === undefined ? undefined
    : { clock: { ...wallClockIn(new Date(ms - (zoneMinutes(calendar) ?? 0) * 60_000), zone), hour: 0, minute: 0, second: 0 }, timed: false };
}

/** What Word shows for DOCPROPERTY of a property there is a value of here, where that is its error: one stored as a `vt:date`, a type it doesn't read. */
export function errorInWordFor(parts: DocumentPropertiesParts, key: string): string | undefined {
  if (inAnyCase([...Object.keys(CORE), ...Object.keys(APP)], key) !== undefined) return undefined;
  const property = customProperty(parts, key);
  return property !== undefined && property.lpwstr === undefined && property.filetime === undefined && property.date !== undefined ? UNKNOWN : undefined;
}
