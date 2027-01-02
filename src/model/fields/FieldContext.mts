// CR-012 phase 5a: what a field's evaluator may ask for, docx4j's org.docx4j.model.fields.FieldContext (its CR-067 D10).
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type { Element } from '../content/tree.mjs';
import type { PropertyResolver } from '../properties/PropertyResolver.mjs';
import { type DocumentPropertiesParts, type PropertiesRole, type PropertyDate, datePropertyOf, documentProperty, errorInWordFor } from './documentProperties.mjs';
import { ListNumbers, noteNumbers, storyCounts } from './mainStory.mjs';
import { NumberSymbols } from './NumberSymbols.mjs';

/** What the document gives a field: its trees, read beforehand. */
export interface FieldSource {
  readonly properties: DocumentPropertiesParts;
  readonly settings?: wml.CTSettings | undefined;
  /** The main document part's blocks. */
  readonly content?: readonly Element[] | undefined;
  readonly resolver?: PropertyResolver | undefined;
  /** The language `w:docDefaults` states, in which a date field with no picture is written (WD REQ-524). */
  readonly documentLanguage?: string | undefined;
  /** The zone an instant is shown in: the package's (`pkg.dateTimeZone`), undefined for the runtime's. */
  readonly zone?: string | undefined;
}

/** Where the field about to be evaluated stands. */
export interface FieldPlace {
  /** Its `w:fldSimple`, or the `w:fldChar` that begins it: what a list number is found by. */
  readonly node?: object | undefined;
  /** False in a header, a footer, a note or a comment, where a list number keeps its cached result. */
  readonly inMainStory?: boolean;
  /** The section of the main story it is in, from 1; undefined in another story. */
  readonly section?: number | undefined;
  /** The language in effect on its own runs, which a picture's names are written in (WD REQ-524). */
  language?(): string | undefined;
  /** What stands in where neither they nor the document name one (CR-042). */
  readonly defaultLanguage?: string;
  /** Called with a properties part the field reads, for the reading's `part.not_read` (WD REQ-801). */
  needs?(role: PropertiesRole): void;
}

/** What the fields before a place in the document leave for those after it. */
export interface ComputedState {
  readonly sequences: ReadonlyMap<string, number>;
  readonly bookmarks: ReadonlyMap<string, string>;
}

/** One reading's fields: what the document gives them, and the bookmarks and sequence counters read so far. */
export class FieldContext {
  readonly numberSymbols: NumberSymbols;
  readonly variables: ReadonlyMap<string, string>;
  place: FieldPlace = {};
  /** What Word shows in place of the value computed last, where that is known to be an error message (`computeField`). */
  wordShows: string | undefined;
  /** SEQ's counters, by identifier in upper case. */
  private sequences = new Map<string, number>();
  /** Each bookmark's text, by its name in lower case. */
  private bookmarks: Map<string, string>;
  /** Whether a state handed out or restored holds the map, which is then copied before it's written. */
  private sharedSequences = false;
  private sharedBookmarks = false;
  /** What the main story gives whatever has been read, each made as a field asks for it; one for a context and its forks. */
  private story: { numbers?: ListNumbers; notes?: Map<string, string>; counts?: { words: number; characters: number } } = {};

  /** `initial`: the bookmarks' texts from a first reading of the document, since a REF may come before its bookmark. */
  constructor(readonly source: FieldSource, private readonly initial: ReadonlyMap<string, string>) {
    this.numberSymbols = NumberSymbols.of(source.settings);
    this.variables = new Map((source.settings?.docVars?.docVar ?? []).map((v) => [v.name, v.val]));
    this.bookmarks = new Map(initial);
  }

  /** A context for another reading of the same document: the first reading's bookmarks, and no counter yet. */
  fork(): FieldContext {
    const c = new FieldContext(this.source, this.initial);
    c.story = this.story;
    return c;
  }

  bookmark(name: string): string | undefined {
    return this.bookmarks.get(name.toLowerCase());
  }

  /** A bookmark's text as the reading comes to it, or a SET's or an ASK's value under it. */
  setBookmark(name: string, text: string): void {
    const key = name.toLowerCase();
    if (this.bookmarks.get(key) === text) return;
    if (this.sharedBookmarks) this.bookmarks = new Map(this.bookmarks);
    this.sharedBookmarks = false;
    this.bookmarks.set(key, text);
  }

  sequence(identifier: string): number {
    return this.sequences.get(identifier.toUpperCase()) ?? 0;
  }

  setSequence(identifier: string, n: number): void {
    if (this.sharedSequences) this.sequences = new Map(this.sequences);
    this.sharedSequences = false;
    this.sequences.set(identifier.toUpperCase(), n);
  }

  /** What the fields read so far leave, for a reading that begins here (`restore`). */
  state(): ComputedState {
    this.sharedSequences = this.sharedBookmarks = true;
    return { sequences: this.sequences, bookmarks: this.bookmarks };
  }

  restore(state: ComputedState): void {
    this.sequences = state.sequences as Map<string, number>;
    this.bookmarks = state.bookmarks as Map<string, string>;
    this.sharedSequences = this.sharedBookmarks = true;
  }

  /** A document property by the name DOCPROPERTY gives it (`documentProperty`). */
  property(key: string): string {
    return documentProperty(this.source.properties, key, this.place.needs, this.numberSymbols.decimal);
  }

  /** The date a document property holds, where it is one (`datePropertyOf`). */
  dateProperty(key: string): PropertyDate | undefined {
    return datePropertyOf(this.source.properties, key, this.source.zone);
  }

  /** Word's error for a document property there is a value of here (`errorInWordFor`). */
  errorInWordFor(key: string): string | undefined {
    return errorInWordFor(this.source.properties, key);
  }

  /** The language a picture's names are written in: the field's own runs', else the document's. */
  get language(): string | undefined {
    return this.place.language?.() || this.documentLanguage;
  }

  /** The document's language, else what stands in for it. */
  get documentLanguage(): string | undefined {
    return this.source.documentLanguage || this.place.defaultLanguage;
  }

  get listNumbers(): ListNumbers {
    return (this.story.numbers ??= new ListNumbers(this.source.content, this.source.resolver));
  }

  /** The number of the note each bookmark holds a reference to (NOTEREF). */
  get noteNumbers(): Map<string, string> {
    return (this.story.notes ??= noteNumbers(this.source.content));
  }

  get storyCounts(): { words: number; characters: number } {
    return (this.story.counts ??= storyCounts(this.source.content));
  }
}
