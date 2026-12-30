// Change tracking (CR-002 phase F, section 3.7): the revision markup every mutation of the
// content API writes when `pkg.changeTrackingMode` is on. Word's shapes are ECMA-376 17.13.5:
// `w:ins` and `w:del` around runs, `w:delText` for deleted text, `w:pPr/w:rPr/w:ins` and
// `w:pPr/w:rPr/w:del` for a paragraph mark, `w:rPrChange` and `w:pPrChange` for formatting,
// `w:trPr/w:ins` and `w:trPr/w:del` for a table row.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type * as math from '@docx4j/generated-objects-ts/modules/org_docx4j_math';
import { deepCopy, deepCopyAsSync } from '@docx4j/generated-objects-ts';
import * as el from '@docx4j/generated-objects-ts/el/org_docx4j_wml';
import {
  createCTTrackChange, createCTRPrChange, createCTRPrChangeRPr, createCTPPrChange, createCTMarkup,
  createDelText, createPPr, createParaRPr, createTrPr, createParaRPrChange, createCTParaRPrOriginal,
  createCTTcPrChange, createCTTblPrChange,
} from '@docx4j/generated-objects-ts/factory/org_docx4j_wml';
import { rPrToElements, rPrFromElements } from '@docx4j/generated-objects-ts/builders/wml';
import { Docx4JException } from '../../opc/exceptions.mjs';
import { type Element, type RevisionHolder, W_NS, linkParents, walk, typeNameOf, revisionKindOf, childrenOf, rowsOf, cellsOf, isAlternateContent, isElement, branchesOf, ALTERNATE_CONTENT } from './tree.mjs';
import type * as mce from '@docx4j/generated-objects-ts/modules/org_docx4j_mce';
import type { Author } from './comments.mjs';

import { wallClockIn, instantOf } from '../dateZone.mjs';
import { zoneMinutes } from '../calendarText.mjs';

/** Office JS `Word.ChangeTrackingMode`. */
export type ChangeTrackingMode = 'Off' | 'TrackAll' | 'TrackMineOnly';

/**
 * `w:id` on these is the one annotation id space (ECMA-376 17.13.5.4): revisions, bookmarks,
 * comment range marks and permissions share it. `w:comment/@w:id` (docx4j `Comments.Comment`,
 * which also extends `CTMarkup`) is a different space and is excluded, so that phase G's
 * comment ids and phase F's revision ids never have to agree.
 */
export const MARKUP_TYPES: ReadonlySet<string> = new Set([
  'org_docx4j_wml.CTMarkup', 'org_docx4j_wml.CTBookmark', 'org_docx4j_wml.CTBookmarkRange',
  'org_docx4j_wml.CTCellMergeTrackChange', 'org_docx4j_wml.CTMarkupRange', 'org_docx4j_wml.CTMathRunTrackChange',
  'org_docx4j_wml.CTMoveBookmark', 'org_docx4j_wml.CTMoveFromRangeEnd', 'org_docx4j_wml.CTMoveToRangeEnd',
  'org_docx4j_wml.CTPPrChange', 'org_docx4j_wml.CTRPrChange', 'org_docx4j_wml.CTSectPrChange',
  'org_docx4j_wml.CTTblGridChange', 'org_docx4j_wml.CTTblPrChange', 'org_docx4j_wml.CTTblPrExChange',
  'org_docx4j_wml.CTTcPrChange', 'org_docx4j_wml.CTTrPrChange', 'org_docx4j_wml.CTTrackChange',
  'org_docx4j_wml.CTTrackChangeNumbering', 'org_docx4j_wml.CTTrackChangeRange',
  'org_docx4j_wml.ParaRPrChange', 'org_docx4j_wml.RunDel', 'org_docx4j_wml.RunIns', 'org_docx4j_wml.RunTrackChange',
]);

/**
 * The highest annotation id in a tree (`MARKUP_TYPES` only, the one `w:id` space of ECMA-376
 * 17.13.5.4). Shared so that the tracker's scan of the unmarshalled parts and the package's
 * private read of the rest cannot drift apart (CR-002 section 28.2).
 */
export function highestAnnotationId(root: object, from = 0): number {
  let highest = from;
  walk(root, (value) => {
    const tn = (value as { TYPE_NAME?: string }).TYPE_NAME;
    const id = (value as { id?: unknown }).id;
    if (tn !== undefined && MARKUP_TYPES.has(tn) && typeof id === 'number' && id > highest) highest = id;
  });
  return highest;
}

/** New annotation ids for the markup in a copy of content the document still has, each from `next`; a range's start and end alike. */
export function renewAnnotationIds(copy: object, next: () => number): void {
  const renewed = new Map<number, number>();
  walk(copy, (value) => {
    const markup = value as { TYPE_NAME?: string; id?: unknown };
    if (markup.TYPE_NAME === undefined || !MARKUP_TYPES.has(markup.TYPE_NAME) || typeof markup.id !== 'number') return;
    let id = renewed.get(markup.id);
    if (id === undefined) renewed.set(markup.id, id = next());
    markup.id = id;
  });
}

/** What a package offers so that its edits can be tracked; `WordprocessingMLPackage` implements it. */
export interface TrackingHost {
  /**
   * The revision author (Office JS takes it from the signed-in user; here it is the package's).
   * The same `author` phase G's comments use, so a revision and a comment made in one session
   * carry one identity; only its `name` reaches `w:author`.
   */
  readonly author: Author;
  /** A fixed date for new revisions; `undefined` means now, read once per revision. */
  readonly trackedChangeDate?: Date | undefined;
  /**
   * The zone a stamp's `w:date` wall-clock fields are written in, and a `w:date` without `dateUtc` read in: the
   * package's `dateTimeZone`, an IANA id; undefined is the runtime's zone (CR-018, the portfolio's date rule).
   */
  readonly dateTimeZone?: string | undefined;
  /** The trees to scan for the highest annotation id in use: the parts already unmarshalled. */
  markupRoots(): object[];
  /**
   * A floor for the annotation id, above every id in the parts that were **not** unmarshalled
   * (`seedAnnotationIds()` reads them privately). 0 until it is seeded; `markupRoots()` covers the
   * rest, so the next id is one above the greater of the two (CR-002 section 28.2).
   */
  readonly annotationIdFloor: number;
  /**
   * The last annotation id issued in the document, or `undefined` until the first, when the tracker
   * scans for the highest in use. The host holds it rather than the tracker because a document has
   * one id space and may have several trackers over its life - `withTracking` can make one with
   * another mode - and a tracker with a counter of its own reissues the ids another one gave out
   * (CR-002 section 31).
   */
  annotationIdCounter: number | undefined;
}

/**
 * What `WordprocessingMLPackage.withTracking` records for the duration of one call: who, when, and
 * which mode (`TrackAll` unless said otherwise). The document's own `w:trackRevisions` is not
 * touched - an editor's agent records its edits as itself in a room whose setting belongs to the
 * document, not to the caller (CR-002 section 28.1).
 */
export interface TrackingScope {
  author: Author;
  /** The `w:date` for every revision in the call; `undefined` means now, to the minute. */
  date?: Date | undefined;
  /** `TrackAll` unless given; `Off` runs `fn` with tracking suppressed for the call. */
  mode?: ChangeTrackingMode | undefined;
}

/** The tracker of a package whose mode is not `Off`; `undefined` when it is (duck typed, no import cycle). */
export function trackerOf(pkg: unknown): ChangeTracker | undefined {
  return (pkg as { changeTracker?: ChangeTracker } | undefined)?.changeTracker;
}

/**
 * Now, with the seconds and milliseconds dropped, which is what Word stamps a revision with
 * (CR-002 section 28.2). A caller that sets `trackedChangeDate` gets exactly the date it asked for,
 * truncated or not. (Section 28.2 gave a second reason, that Word groups adjacent revisions by their
 * timestamp; check 23 found otherwise for Office JS's list, where an hour apart is still one change,
 * CR-002 section 29.)
 */
export function nowToTheMinute(): Date {
  const now = new Date();
  now.setUTCSeconds(0, 0);
  return now;
}

/** An `XmlCalendar` in UTC, ending in `Z`: `w16du:dateUtc`, or any xsd:dateTime meant as UTC. */
export function calendarOf(date: Date): wml.XmlCalendar {
  return {
    year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate(),
    hour: date.getUTCHours(), minute: date.getUTCMinutes(), second: date.getUTCSeconds(), timezone: 0,
  };
}

/** The `Date` of an xsd:dateTime read as it says - a missing offset as UTC - or undefined when there is none. */
export function dateOf(cal: wml.XmlCalendar | undefined): Date | undefined {
  if (!cal || cal.year === undefined) return undefined;
  const ms = Date.UTC(cal.year, (cal.month ?? 1) - 1, cal.day ?? 1, cal.hour ?? 0, cal.minute ?? 0, cal.second ?? 0);
  return new Date(ms - (zoneMinutes(cal) ?? 0) * 60_000);
}

/**
 * A revision's `w:date` as Word writes it: the local wall-clock time, with a `Z` that does not mean
 * UTC (CR-002 section 29, check 23: Office JS read `01:00:00Z` as 15:00 UTC the day before, at
 * UTC+10; Word's own files carry the true UTC beside it in `w16du:dateUtc`). "Local" is `zone`, the
 * package's `dateTimeZone` (CR-018), else this process's time zone, which is the add-in's for Office JS.
 */
export function wordCalendarOf(date: Date, zone?: string): wml.XmlCalendar {
  const clock = wallClockIn(date, zone);
  return { year: clock.year, month: clock.month, day: clock.day, hour: clock.hour, minute: clock.minute, second: clock.second, timezone: 0 };
}

/**
 * A revision's date as Word means it: `w16du:dateUtc` when there is one, which is UTC; else
 * `w:date` read as local wall-clock time, its `Z` notwithstanding, as Office JS reads it (check 23),
 * in `zone` (the package's `dateTimeZone`, CR-018), else the runtime's zone.
 * A `w:date` with a non-zero offset, which Word does not write, is read as it says.
 */
export function revisionDateOf(value: { date?: wml.XmlCalendar; dateUtc?: wml.XmlCalendar }, zone?: string): Date | undefined {
  if (value.dateUtc?.year !== undefined) return dateOf(value.dateUtc);
  const cal = value.date;
  if (!cal || cal.year === undefined) return undefined;
  if (zoneMinutes(cal)) return dateOf(cal);
  return instantOf({ year: cal.year, month: cal.month ?? 1, day: cal.day ?? 1, hour: cal.hour ?? 0, minute: cal.minute ?? 0, second: cal.second ?? 0 }, zone);
}

// --- the author's local time (WD REQ-702; docx4j `RevisionDates`, 17.3.5; CR-012 section 23.7) ---------------------

/** A stamp's fields as written: an `XmlCalendar`, or its lexical form as a reader may hold it. */
type Stamp = wml.XmlCalendar | string | null | undefined;

const STAMP = /^(-?\d{4,})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?)?(Z|[+-]\d{2}:\d{2})?$/;

/** A stamp's date and time as written, its fields read as a UTC clock's (milliseconds), and its zone in minutes; undefined for no year. */
function clockOf(stamp: Stamp): { ms: number; timezone: number | undefined } | undefined {
  if (stamp === undefined || stamp === null) return undefined;
  if (typeof stamp === 'string') {
    const m = STAMP.exec(stamp.trim());
    if (!m) return undefined;
    const zone = m[7];
    const timezone = zone === undefined ? undefined : zone === 'Z' ? 0
      : (zone.startsWith('-') ? -1 : 1) * (Number(zone.slice(1, 3)) * 60 + Number(zone.slice(4, 6)));
    return { ms: utcClock(Number(m[1]), Number(m[2]), Number(m[3]), Number(m[4] ?? 0), Number(m[5] ?? 0), Number(m[6] ?? 0)), timezone };
  }
  if (stamp.year === undefined) return undefined;
  return { ms: utcClock(stamp.year, stamp.month ?? 1, stamp.day ?? 1, stamp.hour ?? 0, stamp.minute ?? 0, stamp.second ?? 0), timezone: zoneMinutes(stamp) };
}

function utcClock(year: number, month: number, day: number, hour: number, minute: number, second: number): number {
  const d = new Date(Date.UTC(2000, month - 1, day, hour, minute, second));
  d.setUTCFullYear(year);
  return d.getTime();
}

/** The offsets clocks keep, in seconds: UTC-12:00 to UTC+14:00. */
const MIN_OFFSET = -12 * 3600;
const MAX_OFFSET = 14 * 3600;

/**
 * The author's local time of a revision's or comment's `w:date`: its date and time as stored, in ISO 8601's extended form
 * with no designator (`2026-10-31T11:00:00`), any designator not read, a missing time 00:00:00, fractions of a second
 * dropped; undefined for no date. Word writes the author's wall clock labelled `Z` (CR-002 section 29), and shows it as it
 * is. docx4j `RevisionDates.localTime`.
 */
export function authorLocalTime(date: Stamp): string | undefined {
  const clock = clockOf(date);
  return clock === undefined ? undefined : clockText(clock.ms);
}

/**
 * The author's UTC offset in minutes: `w:date` less `dateUtc` (`w16du:dateUtc`, or a comment's `w16cex:dateUtc`), where both
 * are present and differ by a whole number of quarter hours from -12:00 to +14:00, as a clock's offset does; else
 * undefined, so a pair a producer wrote inconsistently gives no offset rather than a wrong one. `dateUtc` without a zone is
 * UTC, and one with an offset is moved by it. docx4j `RevisionDates.offset`.
 */
export function authorOffsetMinutes(date: Stamp, dateUtc: Stamp): number | undefined {
  const local = clockOf(date);
  const utc = clockOf(dateUtc);
  if (local === undefined || utc === undefined) return undefined;
  const seconds = Math.round((local.ms - (utc.ms - (utc.timezone ?? 0) * 60000)) / 1000);
  if (seconds % 900 !== 0 || seconds < MIN_OFFSET || seconds > MAX_OFFSET) return undefined;
  return seconds / 60;
}

/**
 * A revision's or comment's stamp as WD REQ-702 writes it: the author's local time (`authorLocalTime`), with the author's
 * offset after it where it is known (`2026-10-31T11:00:00+11:00`; `+00:00` for UTC, never `Z`); `dateUtc` with `Z` where
 * there is no `w:date`; undefined where there is neither. The `Z` Word stores on `w:date` is never written, and nothing is
 * converted to another zone. docx4j `RevisionDates.text`.
 */
export function revisionDateText(date: Stamp, dateUtc: Stamp): string | undefined {
  const local = clockOf(date);
  if (local === undefined) {
    const utc = clockOf(dateUtc);
    return utc === undefined ? undefined : `${clockText(utc.ms - (utc.timezone ?? 0) * 60000)}Z`;
  }
  const offset = authorOffsetMinutes(date, dateUtc);
  if (offset === undefined) return clockText(local.ms);
  const abs = Math.abs(offset);
  return `${clockText(local.ms)}${offset < 0 ? '-' : '+'}${String(Math.floor(abs / 60)).padStart(2, '0')}:${String(abs % 60).padStart(2, '0')}`;
}

/** A UTC clock's milliseconds as `uuuu-MM-ddTHH:mm:ss`. */
function clockText(ms: number): string {
  const d = new Date(ms);
  const p2 = (n: number): string => String(n).padStart(2, '0');
  const year = d.getUTCFullYear();
  const y = year < 0 ? `-${String(-year).padStart(4, '0')}` : String(year).padStart(4, '0');
  return `${y}-${p2(d.getUTCMonth() + 1)}-${p2(d.getUTCDate())}T${p2(d.getUTCHours())}:${p2(d.getUTCMinutes())}:${p2(d.getUTCSeconds())}`;
}

/** Properties compared as values: keys sorted, `PARENT`, `TYPE_NAME` and absent values left out. */
export function canonical(value: unknown): string {
  return JSON.stringify(value, (key, v) => {
    if (key === 'PARENT' || key === 'TYPE_NAME' || v === undefined) return undefined;
    if (v && typeof v === 'object' && !Array.isArray(v)) return Object.fromEntries(Object.keys(v).sort().map((k) => [k, (v as Record<string, unknown>)[k]]));
    return v;
  });
}

/** The part a tracker writes into, as far as the tracker needs it: its tree, once unmarshalled. */
export interface TrackedPart {
  readonly contents?: unknown;
}

/**
 * Makes sure the part's root lists a prefix in `mc:Ignorable`, appending it when absent, so that
 * content in that prefix's namespace may be written in it; the facade then declares the prefix.
 * This is docx4j's pattern - the writer of the content adds its prefix
 * (`Paginate.declareW14Ignorable`) - and Jason's decision (CR-002 section 29). Since objects 0.3.1
 * (its CR-008) the marshaller does it for every writer as well; these calls stay as the writer's
 * own statement. False when there is no unmarshalled root to put it on. Every part a
 * `Body` is over (document, header, footer, notes, comments) has a root that binds `mc:Ignorable`.
 *
 * The prefix must be the facade's conventional one for its namespace (`w15`, `w16du`): an
 * application that does not know the namespace (Word 2010 and `w15`) opens the part only when the
 * prefix is ignorable, as Word's own files declare it (CR-002 section 40).
 */
export function declareIgnorable(part: TrackedPart | undefined, prefix: string): boolean {
  const contents = part?.contents as { value?: unknown } | undefined;
  if (!contents || typeof contents !== 'object') return false;
  const root = (contents.value && typeof contents.value === 'object' ? contents.value : contents) as { ignorable?: string };
  const prefixes = (root.ignorable ?? '').split(/\s+/).filter((p) => p.length > 0);
  if (!prefixes.includes(prefix)) root.ignorable = [...prefixes, prefix].join(' ');
  return true;
}

/** `w16du` in the part's `mc:Ignorable`, so that `w16du:dateUtc` may be written in it. */
function declareDateUtc(part: TrackedPart | undefined): boolean {
  return declareIgnorable(part, 'w16du');
}

function element<T>(localPart: string, value: T): Element<T> {
  return { name: { namespaceURI: W_NS, localPart }, value };
}

/**
 * The per-package writer of revision markup. Created by the package while
 * `changeTrackingMode` is not `Off`; every content-API mutation asks its `Body` for one and,
 * when it gets one, writes revisions instead of editing in place.
 *
 * Departure from docx4j, which has no such class: docx4j leaves revision markup to the caller.
 * The name follows Office JS's vocabulary (`Word.ChangeTrackingMode`).
 */
export class ChangeTracker {
  private readonly perPart = new WeakMap<TrackedPart, ChangeTracker>();

  constructor(
    readonly host: TrackingHost,
    readonly mode: ChangeTrackingMode,
    /** The part this tracker writes into, when known: it decides whether `w16du:dateUtc` is written. */
    readonly part?: TrackedPart,
  ) {}

  /**
   * This tracker for revisions written into one part (a `Body` asks for its own). The id counter is
   * the host's, so every tracker over a document draws ids from one space.
   */
  forPart(part: TrackedPart | undefined): ChangeTracker {
    if (!part || part === this.part) return this;
    let tracker = this.perPart.get(part);
    if (!tracker) { tracker = new ChangeTracker(this.host, this.mode, part); this.perPart.set(part, tracker); }
    return tracker;
  }

  /** The `w:author` a new revision carries: the package author's name. */
  get author(): string {
    return this.host.author.name;
  }

  /**
   * The next annotation id: one above the highest in use anywhere in the document - the parts
   * already unmarshalled, scanned here, and the rest through the host's `annotationIdFloor`,
   * which `seedAnnotationIds()` fills from their bytes without unmarshalling them (CR-002
   * section 28.2; before that this saw only the unmarshalled parts, so a revision in an unread
   * footnote or comment part did not raise the counter).
   *
   * The scan runs once per document, not per tracker: the counter is the host's. The floor is
   * consulted on every call, so a `seedAnnotationIds()` awaited after the first id still counts.
   */
  nextId(): number {
    const host = this.host;
    let counter = host.annotationIdCounter;
    if (counter === undefined) {
      counter = 0;
      for (const root of host.markupRoots()) counter = highestAnnotationId(root, counter);
    }
    counter = Math.max(counter, host.annotationIdFloor) + 1;
    host.annotationIdCounter = counter;
    return counter;
  }

  /**
   * The `w:id`, `w:author` and `w:date` a new revision carries, `w:date` in Word's local wall-clock
   * convention (`wordCalendarOf`, in the host's `dateTimeZone`), and `w16du:dateUtc`, the true UTC, as Word writes them both. The
   * part's root is made to list `w16du` in `mc:Ignorable` first (`declareDateUtc`): a consumer that
   * does not know `w16du` must reject it unless it is declared ignorable. A tracker bound to no part -
   * the package's own - writes `w:date` alone (CR-002 section 29).
   */
  markup(): { id: number; author: string; date: wml.XmlCalendar; dateUtc?: wml.XmlCalendar } {
    const when = this.host.trackedChangeDate ?? nowToTheMinute();
    const markup: { id: number; author: string; date: wml.XmlCalendar; dateUtc?: wml.XmlCalendar } = { id: this.nextId(), author: this.author, date: wordCalendarOf(when, this.host.dateTimeZone) };
    if (declareDateUtc(this.part)) markup.dateUtc = calendarOf(when);
    return markup;
  }

  /** A `w:ins` / `w:del` attribute set: the id, this package's author and the date. */
  trackChange(): wml.CTTrackChange {
    return createCTTrackChange(this.markup());
  }

  /** `w:ins` around run-level items (they go under `customXmlOrSmartTagOrSdt`, not `content`). */
  ins(items: Element[]): Element<wml.RunIns> {
    const value: wml.RunIns = { TYPE_NAME: 'org_docx4j_wml.RunIns', ...this.markup(), customXmlOrSmartTagOrSdt: items as wml.RunIns['customXmlOrSmartTagOrSdt'] };
    const wrapper = element('ins', value);
    linkParents(items, value);
    return wrapper;
  }

  /** `w:del` around run-level items; the caller has already turned their `w:t` into `w:delText`. */
  del(items: Element[]): Element<wml.RunDel> {
    const value: wml.RunDel = { TYPE_NAME: 'org_docx4j_wml.RunDel', ...this.markup(), customXmlOrSmartTagOrSdt: items as wml.RunDel['customXmlOrSmartTagOrSdt'] };
    const wrapper = element('del', value);
    linkParents(items, value);
    return wrapper;
  }

  /** True when this revision is an insertion this package's author may extend rather than nest in. */
  ownInsertion(revision: RevisionHolder | undefined): boolean {
    return revision?.kind === 'ins' && revision.value.author === this.author;
  }

  /** Refuses an edit that would change deleted text; rejecting the deletion first is the way. */
  assertEditable(revision: RevisionHolder | undefined): void {
    if (revision?.kind === 'del' || revision?.kind === 'moveFrom') {
      throw new Docx4JException(`Cannot edit text inside a w:${revision.kind} (deleted by ${revision.value.author}); reject the deletion first`);
    }
  }

  /** Records the run's properties as they are now in `w:rPrChange`, once (a later write keeps the first original). */
  recordRPrChange(rPr: wml.RPr): void {
    if (rPr.rPrChange) return;
    const original = createCTRPrChangeRPr({ egrPrBase: rPrToElements(rPr) });
    rPr.rPrChange = createCTRPrChange({ ...this.markup(), rPr: original });
    linkParents(rPr.rPrChange, rPr);
  }

  /**
   * After a tracked formatting write: the run's `w:rPrChange` goes when its properties are back to
   * what it recorded, since Word keeps no formatting change that changes nothing, whoever changed the
   * formatting back (`test/README.md` check 24: bold then unbold by the same author, and by another; a
   * character style applied then cleared; CR-002 section 29). An `w:rPr` then left empty goes too, as
   * Word writes none.
   */
  settleRPrChange(run: { rPr?: wml.RPr }): void {
    const rPr = run.rPr;
    const change = rPr?.rPrChange;
    if (!rPr || !change) return;
    const { rPrChange: _recorded, ...current } = rPr;
    if (canonical(current) !== canonical(rPrFromElements(change.rPr?.egrPrBase ?? []))) return;
    delete rPr.rPrChange;
    if (Object.keys(rPr).every((key) => key === 'TYPE_NAME')) delete run.rPr;
  }

  /**
   * Records a paragraph mark's formatting as it is now in its `w:rPrChange`, once: what a tracked `font`
   * write over a range holding the mark writes (check 52 case 56: `<w:rPrChange><w:rPr/></w:rPrChange>`
   * for a mark that had no formatting). The mark's own revisions (inserted, deleted) are not its formatting.
   */
  recordMarkRPrChange(rPr: wml.ParaRPr): void {
    if (rPr.rPrChange) return;
    const original = createCTParaRPrOriginal({ egrPrBase: rPrToElements(rPr as wml.RPr) });
    rPr.rPrChange = createParaRPrChange({ ...this.markup(), rPr: original });
    linkParents(rPr.rPrChange, rPr);
  }

  /** `settleRPrChange` for a paragraph mark: its `w:rPrChange` goes where its formatting is back to what it recorded. */
  settleMarkRPrChange(p: wml.P): void {
    const rPr = p.pPr?.rPr;
    const change = rPr?.rPrChange;
    if (!rPr || !change) return;
    const { rPrChange: _recorded, ins: _ins, del: _del, moveFrom: _from, moveTo: _to, ...current } = rPr;
    if (canonical(current) !== canonical(rPrFromElements(change.rPr?.egrPrBase ?? []))) return;
    delete rPr.rPrChange;
    pruneParagraphProperties(p);
  }

  /** Records the paragraph's properties as they are now in `w:pPrChange`, once. */
  recordPPrChange(pPr: wml.PPr): void {
    if (pPr.pPrChange) return;
    // w:pPrChange's child is a CT_PPrBase: `deepCopyAsSync` types the copy as the base and drops
    // what CT_PPrBase does not declare (w:rPr, w:sectPr, w:pPrChange), so no xsi:type is marshalled.
    // Synchronous: the part this runs on is unmarshalled, so the Jsonix context is built.
    const original = deepCopyAsSync<wml.PPrBase>(pPr, 'org_docx4j_wml.PPrBase');
    pPr.pPrChange = createCTPPrChange({ ...this.markup(), pPr: original });
    linkParents(pPr.pPrChange, pPr);
  }

  /**
   * Records a cell's properties as they are now in `w:tcPrChange`, once (a later write keeps the first original), as
   * Word records a tracked `shadingColor` write (CR-002 section 67.3, ts09). `deepCopyAsSync` types the copy as
   * `CT_TcPrInner`, which has no `w:tcPrChange`.
   */
  recordTcPrChange(tcPr: wml.TcPr): void {
    if (tcPr.tcPrChange) return;
    const original = deepCopyAsSync<wml.TcPrInner>(tcPr, 'org_docx4j_wml.TcPrInner');
    tcPr.tcPrChange = createCTTcPrChange({ ...this.markup(), tcPr: original });
    linkParents(tcPr.tcPrChange, tcPr);
  }

  /** `settleRPrChange` for a cell: its `w:tcPrChange` goes where its properties are back to what it recorded. */
  settleTcPrChange(tcPr: wml.TcPr): void {
    const change = tcPr.tcPrChange;
    if (!change) return;
    const { tcPrChange: _recorded, ...current } = tcPr;
    if (canonical(current) === canonical(change.tcPr)) delete tcPr.tcPrChange;
  }

  /** Records a table's properties as they are now in `w:tblPrChange`, once; the copy is a `CT_TblPrBase`. */
  recordTblPrChange(tblPr: wml.TblPr): void {
    if (tblPr.tblPrChange) return;
    const original = deepCopyAsSync<wml.CTTblPrBase>(tblPr, 'org_docx4j_wml.CTTblPrBase');
    tblPr.tblPrChange = createCTTblPrChange({ ...this.markup(), tblPr: original });
    linkParents(tblPr.tblPrChange, tblPr);
  }

  /** `settleRPrChange` for a table: its `w:tblPrChange` goes where its properties are back to what it recorded. */
  settleTblPrChange(tblPr: wml.TblPr): void {
    const change = tblPr.tblPrChange;
    if (!change) return;
    const { tblPrChange: _recorded, ...current } = tblPr;
    if (canonical(current) === canonical(change.tblPr)) delete tblPr.tblPrChange;
  }

  /** `w:pPr/w:rPr/w:ins`: the paragraph mark is an insertion. */
  markParagraphInserted(p: wml.P): void {
    const rPr = paraRPrOf(p);
    rPr.ins = this.trackChange();
    linkParents(rPr.ins, rPr);
  }

  /** `w:pPr/w:rPr/w:del`: the paragraph mark is deleted (accepting joins the paragraph with the next). */
  markParagraphDeleted(p: wml.P): void {
    const rPr = paraRPrOf(p);
    if (rPr.del) throw new Docx4JException('This paragraph mark is already marked deleted');
    rPr.del = this.trackChange();
    linkParents(rPr.del, rPr);
  }

  /** `w:trPr/w:ins`: the table row is an insertion (CR-002 phase C's `Table` calls this). */
  markRowInserted(tr: wml.Tr): void {
    const trPr = rowPrOf(tr);
    trPr.ins = this.trackChange();
    linkParents(trPr.ins, trPr);
  }

  /** `w:trPr/w:del`: the table row is deleted. */
  markRowDeleted(tr: wml.Tr): void {
    const trPr = rowPrOf(tr);
    if (trPr.del) throw new Docx4JException('This row is already marked deleted');
    trPr.del = this.trackChange();
    linkParents(trPr.del, trPr);
  }
}

/**
 * A whole paragraph inserted: the mark is marked inserted (unless it already is) and every run of it
 * goes into a `w:ins` - the runs in its hyperlinks, inline content controls, fields and smart tags as
 * well (`wrapNewRuns`). Word, splitting a paragraph, marks the *first* paragraph's mark instead and
 * leaves the new one the original mark; marking the new paragraph's own mark is the same document once
 * accepted or rejected and keeps the edit to the element that was added (CR-002 section 13).
 */
export function trackInsertedParagraph(tracker: ChangeTracker, p: wml.P): void {
  if (!p.pPr?.rPr?.ins) tracker.markParagraphInserted(p);
  wrapNewRuns(tracker, p);
}

/**
 * Every run of the paragraph not already in a revision, wrapped in one `w:ins` per group of touching
 * runs - at the top level and inside the run-level holders, where Word's form decides (`test/README.md`
 * check 30, CR-002 section 37 item 7): in a hyperlink or a simple field the `w:ins` goes inside, since
 * neither can be in one (`CT_RunTrackChange` holds `EG_ContentRunContent` only); a smart tag goes
 * *into* the `w:ins` with the runs beside it, its own runs plain; an inline content control or custom
 * XML element keeps the `w:ins` inside and is itself marked inserted (`markHolderInserted`). Before,
 * only the top level was wrapped, so that rejecting an inserted paragraph left a link's text behind
 * (the editor's finding on 0.3.0, CR-002 section 37 item 4).
 */
export function wrapNewRuns(tracker: ChangeTracker, p: wml.P): void {
  wrapInsertedRuns(tracker, p.content as Element[] | undefined, p);
}

/** True for what goes into a `w:ins` beside the runs: a run, or a smart tag (Word's form, check 30). */
function wrapsAsRun(item: Element): boolean {
  const tn = typeNameOf(item);
  return (tn === 'org_docx4j_wml.R' || tn === 'org_docx4j_wml.CTSmartTagRun') && revisionKindOf(item) === undefined;
}

/**
 * `wrapNewRuns` over run-level items that are about to go into a paragraph (`Paragraph.insertItemsAt`):
 * the runs among them, and those in their holders, wrapped in `w:ins`; a content control or custom
 * XML element among them marked inserted. `parent` is what the items' array belongs to.
 */
export function wrapInsertedRuns(tracker: ChangeTracker, items: Element[] | undefined, parent: object): void {
  if (!items) return;
  for (let i = 0; i < items.length; i++) {
    const item = items[i]!;
    if (revisionKindOf(item) !== undefined) continue;                   // already a revision
    if (wrapsAsRun(item)) {
      let j = i;
      while (j < items.length && wrapsAsRun(items[j]!)) j++;
      const runs = items.splice(i, j - i);
      const ins = tracker.ins(runs);
      items.splice(i, 0, ins);
      linkParents(ins, parent);
      continue;
    }
    const value = item.value;
    if (typeof value !== 'object' || value === null) continue;
    const holder = (value as { sdtContent?: object }).sdtContent ?? value;
    if (HOLDER_TYPES.has(typeNameOf(item) ?? '')) {
      const before = items.length;
      markHolderInserted(tracker, item, items, () => wrapInsertedRuns(tracker, childrenOf(value), holder));
      i += items.length - before;
      continue;
    }
    wrapInsertedRuns(tracker, childrenOf(value), holder);
  }
}

/** A whole table inserted: every row is marked inserted and everything in its cells is an insertion (`trackInsertedBlocks`). */
export function trackInsertedTable(tracker: ChangeTracker, tbl: wml.Tbl): void {
  // every branch of a kept row- or cell-level mc:AlternateContent (CR-013 phase 3)
  for (const row of rowsOf(tbl, 'every')) {
    const tr = row.element.value;
    if (!tr.trPr?.ins) tracker.markRowInserted(tr);
    for (const cell of cellsOf(tr, 'every')) trackInsertedBlocks(tracker, childrenOf(cell.element.value));
  }
}

/**
 * Block content inserted, whatever it holds: a paragraph (`trackInsertedParagraph`), a table
 * (`trackInsertedTable`: rows inside row-level content controls, nested tables in its cells), and a
 * block-level content control's or custom XML element's content, recursively, the element itself
 * marked inserted (`markHolderInserted`; `owner` is the array holding `block`, which takes the
 * markers). What `Body.insertElement` and `Table.addRows` track new content by (CR-002 section 37).
 */
export function trackInsertedBlock(tracker: ChangeTracker, block: Element, owner: Element[]): void {
  const tn = typeNameOf(block);
  if (tn === 'org_docx4j_wml.P') trackInsertedParagraph(tracker, block.value as wml.P);
  else if (tn === 'org_docx4j_wml.Tbl') trackInsertedTable(tracker, block.value as wml.Tbl);
  else if (typeof block.value !== 'object' || block.value === null) return;
  else if (HOLDER_TYPES.has(tn ?? '')) markHolderInserted(tracker, block, owner, () => trackInsertedBlocks(tracker, childrenOf(block.value as object)));
  // a kept block-level mc:AlternateContent: every branch's content (CR-013 phase 3)
  else if (tn === ALTERNATE_CONTENT) for (const branch of branchesOf(block.value as mce.AlternateContent)) trackInsertedBlocks(tracker, branch);
  else trackInsertedBlocks(tracker, childrenOf(block.value));
}

/** `trackInsertedBlock` over every item of a list, which is their owner. */
export function trackInsertedBlocks(tracker: ChangeTracker, items: Element[] | undefined): void {
  if (!items) return;
  for (let i = 0; i < items.length; i++) {
    const before = items.length;
    trackInsertedBlock(tracker, items[i]!, items);
    i += items.length - before;                                        // past the markers just put in
  }
}

/**
 * The elements Word marks inserted as a whole with `w:customXmlInsRangeStart` / `End`: a content
 * control or a custom XML element (check 30 measured the control at run and block level; a smart tag
 * goes into the `w:ins` instead, and a hyperlink or field has no form of its own). Row- and cell-level
 * ones are listed for the reader: `trackInsertedTable` walks through them to the rows and cells, and
 * does not mark them.
 */
export const HOLDER_TYPES: ReadonlySet<string> = new Set([
  'org_docx4j_wml.SdtRun', 'org_docx4j_wml.SdtBlock', 'org_docx4j_wml.CTSdtRow', 'org_docx4j_wml.CTSdtCell',
  'org_docx4j_wml.CTCustomXmlRun', 'org_docx4j_wml.CTCustomXmlBlock', 'org_docx4j_wml.CTCustomXmlRow', 'org_docx4j_wml.CTCustomXmlCell',
]);

/** The list a holder's content is in (`w:sdtContent`'s for a control, its own for custom XML), created when absent. */
export function holderItemsOf(value: object): Element[] | undefined {
  const v = value as { content?: Element[]; sdtContent?: { content?: Element[] } };
  if (v.sdtContent) return (v.sdtContent.content ??= []);
  if ('element' in v) return (v.content ??= []);                        // w:customXml carries w:element
  return undefined;
}

/**
 * A content control or custom XML element inserted under tracking, as Word writes it (check 30): a
 * `w:customXmlInsRangeStart` before the element with its `w:customXmlInsRangeEnd` first inside its
 * content, and a second start last inside with its end after the element. Rejecting takes the element
 * away and leaves its content where it stood (`TrackedChange`'s `holder` target); without the markers
 * an element holding only an insertion reads as one that was there before and was typed into, which
 * rejecting keeps (check 30, existing-control-typed). `inside` tracks the content between the two
 * pairs, so that the ids run in document order as Word's do.
 */
export function markHolderInserted(tracker: ChangeTracker, holder: Element, owner: Element[], inside: () => void): void {
  markHolder(tracker, holder, owner, inside, 'ins');
}

/**
 * A content control or custom XML element deleted under tracking, as Word writes it (check 54 cases 15 and 17, a
 * range across paragraphs holding a whole control): `markHolderInserted`'s form with `w:customXmlDelRangeStart` and
 * `w:customXmlDelRangeEnd`, its content marked deleted between the two pairs (`inside`). Accepting takes the element
 * away; rejecting, the markers (`TrackedChange`'s `holder` target).
 */
export function markHolderDeleted(tracker: ChangeTracker, holder: Element, owner: Element[], inside: () => void): void {
  markHolder(tracker, holder, owner, inside, 'del');
}

function markHolder(tracker: ChangeTracker, holder: Element, owner: Element[], inside: () => void, revision: 'ins' | 'del'): void {
  const at = owner.indexOf(holder);
  const items = holderItemsOf(holder.value as object);
  if (at < 0 || !items) { inside(); return; }
  const [start, end] = revision === 'ins' ? [el.customXmlInsRangeStart, el.customXmlInsRangeEnd] : [el.customXmlDelRangeStart, el.customXmlDelRangeEnd];
  const value = holder.value as { PARENT?: object; sdtContent?: object };
  const first = tracker.markup();
  const outerStart = start(createCTTrackChange(first)) as Element;
  const innerEnd = end(createCTMarkup({ id: first.id })) as Element;
  owner.splice(at, 0, outerStart);
  items.unshift(innerEnd);
  inside();
  const second = tracker.markup();
  const innerStart = start(createCTTrackChange(second)) as Element;
  const outerEnd = end(createCTMarkup({ id: second.id })) as Element;
  items.push(innerStart);
  owner.splice(owner.indexOf(holder) + 1, 0, outerEnd);
  linkParents([outerStart, outerEnd], value.PARENT);
  linkParents([innerEnd, innerStart], value.sdtContent ?? value);
}

/** The paragraph mark's run properties (`w:pPr/w:rPr`), created when absent. */
export function paraRPrOf(p: wml.P): wml.ParaRPr {
  const pPr = (p.pPr ??= createPPr());
  linkParents(pPr, p);
  const rPr = (pPr.rPr ??= createParaRPr());
  linkParents(rPr, pPr);
  return rPr;
}

/** The row's properties (`w:trPr`), created when absent. */
export function rowPrOf(tr: wml.Tr): wml.TrPr {
  const trPr = (tr.trPr ??= createTrPr());
  linkParents(trPr, tr);
  return trPr;
}

/** Drops `w:pPr/w:rPr` and `w:pPr` once nothing is left in them, so that accepting or rejecting leaves no husk. */
export function pruneParagraphProperties(p: wml.P): void {
  const pPr = p.pPr;
  if (!pPr) return;
  const rPr = pPr.rPr;
  if (rPr && isEmpty(rPr)) delete pPr.rPr;
  if (isEmpty(pPr)) delete p.pPr;
}

function isEmpty(value: object): boolean {
  return Object.keys(value).every((key) => key === 'TYPE_NAME' || (value as Record<string, unknown>)[key] === undefined);
}

/** True when a paragraph's mark is marked deleted. */
export function markDeleted(p: wml.P): boolean {
  return p.pPr?.rPr?.del !== undefined;
}

/** True when a paragraph's mark is marked inserted. */
export function markInserted(p: wml.P): boolean {
  return p.pPr?.rPr?.ins !== undefined;
}

// --- an equation deleted (CR-002 section 62.2, D2) ----------------------------------------

/** Each equation structure's properties, whose `m:ctrlPr` marks the structure inserted or deleted (CR-002 section 51). */
const MATH_STRUCTURES: Readonly<Record<string, string>> = Object.fromEntries(
  ['Acc', 'Bar', 'BorderBox', 'Box', 'D', 'EqArr', 'F', 'Func', 'GroupChr', 'LimLow', 'LimUpp', 'M', 'Nary', 'Phant', 'Rad', 'SPre', 'SSub', 'SSubSup', 'SSup']
    .map((n) => [`org_docx4j_math.CT${n}`, `${n[0]!.toLowerCase()}${n.slice(1)}Pr`]));

/**
 * An equation (`m:oMath`, `m:oMathPara`) marked deleted where it stands, in Word's form (check 57 cases 7 to 10): each
 * math run's content inside a `w:del` in its `m:r`, and each structure's `m:ctrlPr` holding a `w:del` around its run
 * properties, as Word's tracked `delete()` writes them. An argument's own `m:ctrlPr` marks no structure, and is left as
 * it is. An equation holding a revision of its own (`equationRevisionIn`) is the caller's to put in a `w:del` whole.
 */
export function markEquationDeleted(tracker: ChangeTracker, equation: object): void {
  const visit = (value: unknown, depth: number): void => {
    if (typeof value !== 'object' || value === null || depth > 64) return;
    if (Array.isArray(value)) { for (const v of value) visit(v, depth + 1); return; }
    const named = value as { name?: unknown; value?: unknown };
    if (named.name !== undefined && 'value' in named) { visit(named.value, depth + 1); return; }
    const tn = (value as { TYPE_NAME?: string }).TYPE_NAME ?? '';
    if (!tn.startsWith('org_docx4j_math.') || tn.endsWith('Pr')) return;
    if (tn === 'org_docx4j_math.CTR') { deleteMathRun(tracker, value as math.CTR); return; }
    const key = MATH_STRUCTURES[tn];
    if (key !== undefined) deleteMathStructure(tracker, value as Record<string, unknown>, tn, key);
    for (const k of Object.keys(value)) if (k !== 'PARENT' && k !== 'TYPE_NAME' && k !== key) visit((value as Record<string, unknown>)[k], depth + 1);
  };
  visit(equation, 0);
}

/** A math run's content moved into a `w:del` in it (`CT_MathRunTrackChange`), its `m:t` kept as `m:t`, as Word writes it. */
function deleteMathRun(tracker: ChangeTracker, run: math.CTR): void {
  const content = (run.content ??= []) as Element[];
  const value = { TYPE_NAME: 'org_docx4j_wml.CTMathRunTrackChange', ...tracker.markup(), rest: content.splice(0) } as wml.CTMathRunTrackChange;
  const del = element('del', value);
  linkParents(value.rest, value);
  content.push(del as Element);
  linkParents(del, run);
}

/** A structure's `m:ctrlPr` holding a `w:del` with the run properties it had, its properties made where it had none. */
function deleteMathStructure(tracker: ChangeTracker, structure: Record<string, unknown>, tn: string, key: string): void {
  const properties = (structure[key] ??= { TYPE_NAME: `${tn}Pr` }) as { ctrlPr?: math.CTCtrlPr };
  const ctrlPr = (properties.ctrlPr ??= { TYPE_NAME: 'org_docx4j_math.CTCtrlPr' });
  const rPr = createCTRPrChangeRPr({ egrPrBase: ctrlPr.rPr ? rPrToElements(ctrlPr.rPr) : [] });
  ctrlPr.del = createCTRPrChange({ ...tracker.markup(), rPr });
  delete ctrlPr.rPr;
  linkParents(properties, structure);
}

/**
 * A revision an equation holds of its own, or undefined: a math run's, a structure's or an argument's, or a `w:ins` or
 * `w:del` among its runs. How Word deletes such an equation isn't measured, so a tracked deletion puts it whole in a
 * `w:del`, the form this package wrote for every equation before (CR-002 section 62.2, D2).
 */
export function equationRevisionIn(equation: object): string | undefined {
  let found: string | undefined;
  walk(equation, (value) => {
    if (found) return;
    const tn = (value as { TYPE_NAME?: string }).TYPE_NAME;
    if (tn === 'org_docx4j_wml.CTMathRunTrackChange') found = 'a math run\'s revision';
    else if (tn === 'org_docx4j_wml.RunIns' || tn === 'org_docx4j_wml.RunDel' || tn === 'org_docx4j_wml.RunTrackChange') found = 'a revision among its runs';
    else if (tn === 'org_docx4j_math.CTCtrlPr' && ((value as math.CTCtrlPr).ins || (value as math.CTCtrlPr).del)) found = 'a structure\'s revision';
  });
  return found;
}

// --- w:t <-> w:delText -------------------------------------------------------------------

const DELETED_NAME: Record<string, string> = { t: 'delText', instrText: 'delInstrText' };
const RESTORED_NAME: Record<string, string> = { delText: 't', delInstrText: 'instrText' };

/** Turns a run's `w:t` into `w:delText` and `w:instrText` into `w:delInstrText`, in place. */
export function toDeletedText(run: wml.R): void {
  rename(run, DELETED_NAME, true);
}

/** The inverse, for `reject()` of a deletion. */
export function toRestoredText(run: wml.R): void {
  rename(run, RESTORED_NAME, false);
}

function rename(run: wml.R, table: Record<string, string>, deleting: boolean): void {
  renameIn(run.content as Element[] | undefined, run, table, deleting);
}

/**
 * `rename` over a run's items, and over every branch of a kept `mc:AlternateContent` among them: a deletion
 * writes `w:delText` in each branch, and its rejection `w:t` back, as Word's saves have an emoji's `Fallback`
 * (CR-040 D3 (a): phase 0's `e05` and `e08`, docx4j's round symex5 and `d9ed3e000`). Before CR-040 only the
 * selected branch was renamed (CR-012 section 12.2, the editor's ED-009 section 3.6). A branch's unbound
 * content (DOM) is left as it is.
 */
function renameIn(content: Element[] | undefined, parent: object, table: Record<string, string>, deleting: boolean): void {
  if (!content) return;
  for (let i = 0; i < content.length; i++) {
    const item = content[i]!;
    if (isAlternateContent(item)) {
      const ac = item.value as mce.AlternateContent;
      for (const branch of [...(ac.choice ?? []), ...(ac.fallback ? [ac.fallback] : [])]) {
        if (branch.any) renameIn(branch.any as Element[], branch, table, deleting);
      }
      continue;
    }
    if (!isElement(item)) continue;
    const to = table[item.name.localPart];
    if (to === undefined) continue;
    const v = item.value as wml.Text;
    const value: wml.Text | wml.DelText = deleting && to === 'delText'
      ? createDelText({ value: v.value, ...(v.space === undefined ? {} : { space: v.space }) })
      : { TYPE_NAME: 'org_docx4j_wml.Text', value: v.value, ...(v.space === undefined ? {} : { space: v.space }) };
    content[i] = element(to, value) as (typeof content)[number];
    linkParents(content[i], parent);
  }
}

// --- w:rPr <-> w:rPrChange/w:rPr ---------------------------------------------------------
// The conversion itself is the builders' `rPrToElements` / `rPrFromElements` (objects CR-003
// section 3.5, in 0.1.4): every EG_RPrBase member in schema order, the w14 effects included.

/** Replaces a run's direct formatting with `original`, keeping nothing of what is there. */
export function restoreRPr(holder: { rPr?: wml.RPr }, original: wml.RPr): void {
  if (Object.keys(original).filter((k) => k !== 'TYPE_NAME').length === 0) delete holder.rPr;
  else { holder.rPr = original; linkParents(original, holder); }
}

/**
 * The properties `restorePPr` gives a paragraph in place of `current`, new, `current` and its paragraph untouched: the
 * recorded ones, copied, with the mark's run properties and the section, `current`'s own objects, their `PARENT` still
 * `current`. docx4j `Props.restoredPPr` (17.3.10), less its two rules on a list paragraph, `rejectedPPr`'s here.
 */
export function restoredPPr(current: wml.PPr, original: wml.PPrBase | undefined): wml.PPr {
  const restored = { TYPE_NAME: 'org_docx4j_wml.PPr' } as wml.PPr;
  for (const [key, value] of Object.entries(original ?? {})) {
    if (key === 'TYPE_NAME' || key === 'PARENT') continue;
    (restored as unknown as Record<string, unknown>)[key] = deepCopy(value);
  }
  if (current.rPr) restored.rPr = current.rPr;
  if (current.sectPr) restored.sectPr = current.sectPr;
  return restored;
}

/** Replaces a paragraph's properties with `original` (a `w:pPrChange/w:pPr`), keeping the mark and the section. */
export function restorePPr(p: wml.P, original: wml.PPrBase | undefined): void {
  const pPr = p.pPr;
  if (!pPr) return;
  const restored = restoredPPr(pPr, original);
  for (const key of Object.keys(pPr)) if (key !== 'TYPE_NAME' && key !== 'PARENT') delete (pPr as unknown as Record<string, unknown>)[key];
  for (const [key, value] of Object.entries(restored)) if (key !== 'TYPE_NAME') (pPr as unknown as Record<string, unknown>)[key] = value;
  linkParents(pPr, p);
  pruneParagraphProperties(p);
}

/** A copy of a run's direct formatting for a new run: the recorded original (`w:rPrChange`) is not carried over. */
export function copyRPr(rPr: wml.RPr | undefined): wml.RPr | undefined {
  if (!rPr) return undefined;
  const copy = deepCopy(rPr);
  delete copy.rPrChange;
  return copy;
}

export type { RevisionHolder, RevisionKind } from './tree.mjs';
