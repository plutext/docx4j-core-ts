import type { FragmentHost } from '../model/customxml/fragments.mjs';
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { createCTCompat, createCTCompatSetting, createCTLanguage } from '@docx4j/generated-objects-ts/factory/org_docx4j_wml';
import { OpcPackage, type PackageSource } from './OpcPackage.mjs';
import { registerPackageClass } from './registry.mjs';
import type { LoadOptions } from '../opc/Load.mjs';
import { ContentTypes } from '../opc/ContentTypes.mjs';
import { Docx4JException } from '../opc/exceptions.mjs';
import { Namespaces } from '../parts/Namespaces.mjs';
import type { Part } from '../parts/Part.mjs';
import { MainDocumentPart, StyleDefinitionsPart, DocumentSettingsPart, GlossaryDocumentPart, type NumberingDefinitionsPart } from '../parts/wml/index.mjs';
import { DocPropsCorePart, DocPropsExtendedPart } from '../parts/docProps/index.mjs';
import { DEFAULT_STYLES_XML } from '../parts/wml/defaultStyles.mjs';
import { languageSlotsOf, type DocumentLanguages } from '../model/language.mjs';
import { ThemePart } from '../parts/dml/index.mjs';
import {
  newFontSettings, themeOfSettings, type FontSettings, type DefaultThemeValue,
} from '../model/fonts/defaultTheme.mjs';
import { HeaderPart, FooterPart } from '../parts/wml/index.mjs';
import { Body, resolveStory, trackedChangesOfStory, type Address, type Outline, type OutlineParagraph, type OutlineTable } from '../model/content/Body.mjs';
import { pieceMatcher, type TrackedChangeSelection } from '../model/content/trackedChangeFilter.mjs';
import type { Paragraph } from '../model/content/Paragraph.mjs';
import type { Author } from '../model/content/comments.mjs';
import { CustomXmlPartCollection } from '../model/customxml/CustomXmlPartCollection.mjs';
import { DefaultXPathEngine, type XPathEngine } from '../model/customxml/xpath.mjs';
import { ChangeTracker, highestAnnotationId, type ChangeTrackingMode, type TrackingHost, type TrackingScope } from '../model/content/tracking.mjs';
import { NumberingFacade } from '../model/content/List.mjs';
import { StylesFacade } from '../model/content/stylesFacade.mjs';
import type { Section } from '../model/content/Section.mjs';
import { PackageSections } from './sections.mjs';
import { flushPendingCommentRemovals } from '../model/content/Comment.mjs';
import { GlossaryEntries } from '../model/content/placeholders.mjs';
import type { Bound } from '../model/content/binder.mjs';
import { PropertyResolver, unreadablePartOf } from '../model/properties/PropertyResolver.mjs';
import type { Emulator } from '../model/listnumbering/Emulator.mjs';
import { PropertyResolverNotCreatedException } from '../opc/exceptions.mjs';
import { type TrackedChange, type NoteRemovals, flushPendingNoteRemovals, notesGoing } from '../model/content/TrackedChange.mjs';
import { type RelationshipRemovals, flushPendingRelationshipRemovals } from '../model/content/relationships.mjs';
import { XmlPart } from '../parts/XmlPart.mjs';
import type { PartSink } from '../opc/PartStore.mjs';
// Registers the comment parts with the content API (CR-002 phase G); no cycle: the model half
// never imports a part, as packages/registry.mts does for the package classes.
import '../parts/wml/comments.mjs';
// Registers the text model's outline reader with Body.outline (CR-012 D3), the same way: the content API
// can't import the text model, which imports it.
import '../model/text/outline.mjs';
import { Texts } from '../model/text/Texts.mjs';
import type { TextContext } from '../model/text/TextContext.mjs';
import type { TextOptions, TextOptionsInit } from '../model/text/TextOptions.mjs';

/** The outline of a document: the body's paragraphs and tables, then each header's and footer's (loaded ones only). */
export interface DocumentOutline extends Outline {
  headers: { relId: string; partName: string; paragraphs: OutlineParagraph[]; tables: OutlineTable[] }[];
  footers: { relId: string; partName: string; paragraphs: OutlineParagraph[]; tables: OutlineTable[] }[];
}

const MAIN_CONTENT_TYPES = [
  ContentTypes.WORDPROCESSINGML_DOCUMENT,
  ContentTypes.WORDPROCESSINGML_DOCUMENT_MACROENABLED,
  ContentTypes.WORDPROCESSINGML_TEMPLATE,
  ContentTypes.WORDPROCESSINGML_TEMPLATE_MACROENABLED,
];

/** docx4j PageSizePaper. */
export type PageSizePaper = 'LETTER' | 'LEGAL' | 'A3' | 'A4' | 'A5' | 'B4JIS';

/** Portrait width and height in twips, and the `w:code`, as docx4j PageDimensions. */
const PAGE_SIZES: Record<PageSizePaper, [w: number, h: number, code: number]> = {
  LETTER: [12240, 15840, 1],
  LEGAL: [12240, 20160, 5],
  A3: [16839, 23814, 8],
  A4: [11907, 16839, 9],
  A5: [8391, 11907, 11],
  B4JIS: [14572, 20639, 12],
};

export interface CreatePackageOptions extends DocumentLanguages {
  pageSize?: PageSizePaper;
  landscape?: boolean;
  /** Which Office theme the new package's theme part carries, and which its font references
   *  resolve against: `'2023'` (the default, Word 365's Aptos Display / Aptos), `'2013'`
   *  (Calibri Light / Calibri) or `'2007'` (Cambria / Calibri). Sets `pkg.fonts.defaultTheme`. */
  defaultTheme?: DefaultThemeValue;
  /** The `w:compat/w:compatSetting` value for `compatibilityMode`: `'15'` (the default) is what
   *  Word 2013 and later write, and is what keeps Word 365 out of compatibility mode. `''`
   *  leaves the setting out, which is docx4j's own `createPackage` behaviour. */
  compatibilityMode?: string;
}

/** A styles part made for a document that has none (CR-042 section 3.2). */
const EMPTY_STYLES_XML = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>';
/** The URI of Word's own compatibility settings (docx4j `DocumentSettingsPart.setWordCompatSetting`). */
const WORD_COMPAT_URI = 'http://schemas.microsoft.com/office/word';

/**
 * The `w:compat/w:compatSetting`s a created document carries, in the order Word writes them.
 * `compatibilityMode` 15 is what Word 2013 and later write and is what keeps Word 365 out of
 * compatibility mode; `overrideTableStyleFontSizeAndJustification` is docx4j's own
 * (`DocumentSettingsPart.setOverrideTableStyleFontSizeAndJustification`).
 */
const DEFAULT_COMPAT_SETTINGS: ReadonlyArray<{ name: string; val: string }> = [
  // The six settings Word 365 writes for a new document, in its order; docx4j's
  // DocumentSettingsPart.setCompatSettingsAsWord365 (9de10aac9) writes the same six.
  { name: 'compatibilityMode', val: '15' },
  { name: 'overrideTableStyleFontSizeAndJustification', val: '1' },
  { name: 'enableOpenTypeFeatures', val: '1' },
  { name: 'doNotFlipMirrorIndents', val: '1' },
  { name: 'differentiateMultirowTableHeaders', val: '1' },
  { name: 'useWord2013TrackBottomHyphenation', val: '1' },
];

/** A docx (docx4j WordprocessingMLPackage). */
export class WordprocessingMLPackage extends OpcPackage implements TrackingHost {
  mainDocumentPart: MainDocumentPart | undefined;

  /**
   * Who this package's comments (CR-002 phase G) and its tracked changes (phase F) are by.
   * There is no signed-in user here, so the package carries the identity; the initials default to
   * the first letter of each word of the name and the email, when given, is written to `w:people`.
   */
  author: Author = { name: 'docx4j' };
  /** A fixed date for new revisions; undefined means the moment each one is written (CR-002 phase F). */
  trackedChangeDate: Date | undefined;
  private trackingMode: ChangeTrackingMode | undefined;
  private tracker: ChangeTracker | undefined;
  /** Set when `changeTrackingMode` was written but the settings part was not unmarshalled yet. */
  private trackingPending = false;
  /**
   * `withTracking`'s mode for the duration of one call: read by the getter before everything else
   * and **never** written by the setter, so it touches neither the settings part, `trackingPending`
   * nor the cached `trackingMode` (CR-002 section 28.1).
   */
  private trackingOverride: ChangeTrackingMode | undefined;
  /**
   * The `withTracking` calls still running, oldest first, and what the package said before the
   * first of them. The latest call's markup applies; when it ends, the latest one still running
   * applies again, and when none is left the package is as it was (CR-002 section 31).
   */
  private trackingScopes: TrackingScope[] = [];
  private beforeScopes: { author: Author; date: Date | undefined; override: ChangeTrackingMode | undefined } | undefined;
  /**
   * Style ids a synchronous setter has given runs, to be defined in the styles part by the time the
   * package is saved: `Range.hyperlink` writes `w:rStyle w:val="Hyperlink"` and cannot await
   * `styles.ensure` (CR-002 section 25). `saveTo` ensures them; nothing is read before then.
   */
  private requiredStyles = new Set<string>();
  /**
   * Comments whose anchored text went with a rejected insertion or an accepted deletion: their
   * markers are gone, their entries go from the comment parts when the comments are next read or
   * the package is saved (check 32; `TrackedChange`). An extension.
   */
  readonly pendingCommentRemovals = new Set<number>();
  /**
   * Footnotes and endnotes whose references went with content a tracked change took away (a rejected
   * insertion, an accepted deletion, a row or cell, a move's other half): their entries go from the
   * notes parts when the package is saved, each unless a reference to it still stands, as Word took
   * them (CR-002 section 44; `TrackedChange`). An extension.
   */
  readonly pendingNoteRemovals: NoteRemovals = { footnote: new Set<number>(), endnote: new Set<number>() };
  /**
   * Relationships, by the name of their part, that a picture removed outright referenced (tracking off,
   * or a picture taken back from its author's own insertion): each goes when the package is saved if
   * nothing then references it, and its part with it when nothing else targets that (CR-002 section
   * 47). Settled on save, not at once, so a picture cut and pasted back keeps its image. An extension.
   */
  readonly pendingRelationshipRemovals: RelationshipRemovals = new Map();
  /**
   * The glossary's placeholder entries: read privately when a body is first read (`getBody`, `Word.run`), and those a
   * placeholder written since names, which go into the glossary when the package is saved, the glossary made where the
   * file has none (CR-002 section 63, D8 and D9). An extension.
   */
  readonly glossaryEntries = new GlossaryEntries();
  /**
   * The parts `seedAnnotationIds()` has read, with what it read: `true` for a part still holding its
   * source, whose bytes cannot change, and otherwise the bytes that were set, which stay the same
   * array until they are set again.
   */
  private seededParts = new WeakMap<XmlPart<unknown>, Uint8Array | true>();

  /**
   * The package's font settings (CR-001 Phase B step 4), docx4j's `docx4j.fonts.*` properties
   * scoped to one package: `defaultTheme` says which Office theme a font reference resolves
   * against where the package has **no theme part**, and which theme part `createPackage()`
   * gives a new one. `'2023'` (Word 365's Aptos Display / Aptos) by default; `'2013'` is
   * Calibri Light / Calibri and `'2007'` Cambria / Calibri. `defaultEastAsiaLanguage` is the
   * language East Asian theme fonts are chosen by where the settings part's `w:themeFontLang`
   * names none, `'ja-JP'` by default (CR-039).
   *
   * Set it before the first `getRunFontSelector()` or `createPackage()`; afterwards call
   * `mainDocumentPart.refreshFonts()`.
   */
  readonly fonts: FontSettings = newFontSettings();

  static override async load(source: PackageSource, options?: LoadOptions): Promise<WordprocessingMLPackage> {
    const pkg = await OpcPackage.load(source, options);
    if (!(pkg instanceof WordprocessingMLPackage)) {
      throw new Docx4JException(`Not a WordprocessingML package: main part is ${pkg.getMainPart()?.contentType ?? 'missing'}`);
    }
    return pkg;
  }

  /**
   * A new document with a main document part (one section, the page size and 2.54 cm margins),
   * docx4j's default styles, settings, and core and extended properties (docx4j createPackage).
   *
   * Its language is `options.language`, `en-US` by default, never the machine's (CR-042):
   * `createPackage({ language: 'en-AU' })`, `createPackage({ language: 'en-US', eastAsianLanguage: 'ja-JP' })`.
   */
  static async createPackage(options: CreatePackageOptions = {}): Promise<WordprocessingMLPackage> {
    const { lang, themeFontLang } = languageSlotsOf(options);           // first, since it refuses a tag that is none
    const pkg = new WordprocessingMLPackage();
    if (options.defaultTheme !== undefined) pkg.fonts.defaultTheme = options.defaultTheme;
    const [pw, ph, code] = PAGE_SIZES[options.pageSize ?? 'A4'];
    const landscape = options.landscape === true;
    const pgSz: wml.SectPr.PgSz = { w: landscape ? ph : pw, h: landscape ? pw : ph, code };
    if (landscape) pgSz.orient = 'landscape';
    const pgMar: wml.SectPr.PgMar = { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 708, footer: 708, gutter: 0 };
    // typed, as a loaded document is, so the objects facade's walks (its onMisplaced, CR-016) see the body as a container
    const document: wml.Document = { TYPE_NAME: 'org_docx4j_wml.Document', body: { TYPE_NAME: 'org_docx4j_wml.Body', content: [], sectPr: { TYPE_NAME: 'org_docx4j_wml.SectPr', pgSz, pgMar } } };
    const main = new MainDocumentPart();
    main.setContents(document);
    pkg.addTargetPart(main);

    const styles = new StyleDefinitionsPart();
    styles.setXml(DEFAULT_STYLES_XML.replace(/<w:lang [^>]*\/>/, lang === undefined ? ''
      : `<w:lang ${Object.entries(lang).map(([slot, tag]) => `w:${slot}="${tag}"`).join(' ')} />`));
    main.addTargetPart(styles);

    /* The settings part carries `w:compat/w:compatSetting compatibilityMode` 15, which Word 2013
     * and later write into every document they create: without it Word 365 opens the document in
     * compatibility mode ("Compatibility Mode" in the title bar, the pre-2013 layout rules).
     * docx4j writes no mode at all (its `getCompatibilityMode()` answers 12 when the setting is
     * absent, and says so), so this is a deliberate departure from it (CR-001 section 17);
     * `{ compatibilityMode: '' }` leaves the setting out and gets docx4j's behaviour back. */
    const settings = new DocumentSettingsPart();
    const compatibilityMode = options.compatibilityMode ?? '15';
    const compatSetting = DEFAULT_COMPAT_SETTINGS
      .filter((s) => s.name !== 'compatibilityMode' || compatibilityMode !== '')
      .map((s) => createCTCompatSetting({
        name: s.name, uri: WORD_COMPAT_URI, val: s.name === 'compatibilityMode' ? compatibilityMode : s.val,
      }));
    settings.setContents({ compat: createCTCompat({ compatSetting }), ...(themeFontLang && { themeFontLang: createCTLanguage(themeFontLang) }) });
    main.addTargetPart(settings);

    const core = new DocPropsCorePart();
    core.setContents({});
    pkg.addTargetPart(core);
    const app = new DocPropsExtendedPart();
    app.setContents({});
    pkg.addTargetPart(app);

    /* The theme part (/word/theme/theme1.xml), as Word puts one in every document it creates
     * and as docx4j's createPackage has done since 17.1.1 (CR-001 section 14.6): without it,
     * the default styles' docDefaults - which reference the theme fonts
     * (w:rFonts w:asciiTheme="minorHAnsi" ...) - had nothing to resolve against, and every
     * consumer had to guess the Office theme's faces for itself. Which theme it is, is
     * `pkg.fonts.defaultTheme`; the same setting answers a themeless package's references. */
    const theme = new ThemePart();
    theme.setXml(themeOfSettings(pkg.fonts).xml);
    main.addTargetPart(theme);

    // so that `pkg.body`'s effective reads work without a further await: the default styles are
    // XML bytes, so this is the one place the resolver has to be built before the caller asks
    await pkg.getPropertyResolver();
    return pkg;
  }

  override setPartShortcut(part: Part, relationshipType: string): boolean {
    if (relationshipType === Namespaces.DOCUMENT || relationshipType === Namespaces.DOCUMENT_STRICT) {
      this.mainDocumentPart = part as MainDocumentPart;
      return true;
    }
    return super.setPartShortcut(part, relationshipType);
  }

  /** The main document part; throws if the package has none. */
  getMainDocumentPart(): MainDocumentPart {
    if (!this.mainDocumentPart) throw new Docx4JException('No main document part');
    return this.mainDocumentPart;
  }

  /** Office JS `document.body`: the main document part's body; the part must be unmarshalled (`getBody()` does that). */
  get body(): Body {
    return this.getMainDocumentPart().body;
  }

  async getBody(): Promise<Body> {
    return this.getMainDocumentPart().getBody();
  }

  // --- property resolution (CR-001 Phase B step 2) ----------------------------------------

  private resolver: PropertyResolver | undefined;
  private resolverPending: Promise<PropertyResolver> | undefined;

  /**
   * docx4j `MainDocumentPart.getPropertyResolver()`: the resolver of effective paragraph, run,
   * paragraph-mark and table properties, built once and kept for the life of the package.
   *
   * Asynchronous because it unmarshals the styles and numbering parts; `propertyResolver` is
   * the synchronous accessor afterwards. A style *added* to the styles part later is found; a
   * style *modified* or *removed* needs `refresh()`.
   */
  async getPropertyResolver(): Promise<PropertyResolver> {
    if (this.resolver) return this.resolver;
    this.resolverPending ??= PropertyResolver.create(this).then((resolver) => {
      this.resolver = resolver;
      this.resolverPending = undefined;
      return resolver;
    }, (e: unknown) => {
      // not kept: a styles part put right (setXml) is read again on the next call
      this.resolverPending = undefined;
      throw e;
    });
    return this.resolverPending;
  }

  /**
   * The resolver, which must already have been created: building it unmarshals parts, which
   * cannot be done synchronously. Throws `PropertyResolverNotCreatedException` naming
   * `getPropertyResolver()` otherwise.
   */
  get propertyResolver(): PropertyResolver {
    if (!this.resolver) throw new PropertyResolverNotCreatedException();
    return this.resolver;
  }

  /** The resolver if it has been created, without throwing (what a read with a fallback wants). */
  get propertyResolverOrUndefined(): PropertyResolver | undefined {
    return this.resolver;
  }

  /** Tells the resolver, when there is one, that the styles part has changed. */
  refreshPropertyResolver(): void {
    this.resolver?.refresh();
    this.mainDocumentPart?.numberingDefinitionsPart?.refreshDefinitions();
  }

  /**
   * Builds the resolver and the numbering definitions again, over the parts the package holds
   * **now**: what docx4j's `getPropertyResolver(true)` does, and what a styles or numbering part
   * *added* after the first resolver was built needs (`refreshPropertyResolver()` re-reads the
   * parts the resolver already knows about, but cannot find new ones).
   */
  async refresh(): Promise<PropertyResolver> {
    this.resolver = undefined;
    this.resolverPending = undefined;
    this.mainDocumentPart?.numberingDefinitionsPart?.refreshDefinitions();
    return this.getPropertyResolver();
  }

  // --- list numbering (CR-001 Phase B step 3) --------------------------------------------

  /** `/word/numbering.xml`, or undefined. docx4j `MainDocumentPart.getNumberingDefinitionsPart()`. */
  get numberingDefinitionsPart(): NumberingDefinitionsPart | undefined {
    return this.mainDocumentPart?.numberingDefinitionsPart;
  }

  /**
   * The numbering emulator over this package's numbering part, with its definitions read
   * (docx4j `NumberingDefinitionsPart.getEmulator()`), or undefined where there is no numbering
   * part. Asynchronous because reading the part is; `numberingDefinitionsPart.getEmulator()` is
   * the synchronous accessor afterwards.
   */
  async getNumberingEmulator(): Promise<Emulator | undefined> {
    const part = this.numberingDefinitionsPart;
    if (part === undefined) return undefined;
    await this.getPropertyResolver();
    await part.getDefinitions();
    return part.getEmulator();
  }

  // --- change tracking (CR-002 phase F, section 3.7) --------------------------------------

  /**
   * Office JS `document.changeTrackingMode`, backed by `w:trackRevisions` in the settings part.
   * While it is not `Off`, every mutation of the content API writes Word's revision markup with
   * `author` and `trackedChangeDate` instead of editing in place.
   *
   * Reading is synchronous, so it reports `Off` for a loaded package whose settings part has not
   * been unmarshalled; `getChangeTrackingMode()` unmarshals it and is the one to await. Writing
   * is synchronous too and is written through to the settings part on save when the part is not
   * unmarshalled yet (`setChangeTrackingMode()` does it there and then).
   */
  get changeTrackingMode(): ChangeTrackingMode {
    if (this.trackingOverride !== undefined) return this.trackingOverride;
    if (this.trackingMode !== undefined) return this.trackingMode;
    const settings = this.mainDocumentPart?.documentSettingsPart;
    if (settings?.isUnmarshalled) return (this.trackingMode = modeOf(settings.contents));
    return 'Off';
  }

  set changeTrackingMode(mode: ChangeTrackingMode) {
    this.trackingMode = mode;
    this.tracker = undefined;
    this.annotationIdCounter = undefined;
    const settings = this.mainDocumentPart ? this.settingsPart() : undefined;
    if (settings?.isUnmarshalled) { writeTrackRevisions(settings.contents, mode); this.trackingPending = false; }
    else this.trackingPending = true;
  }

  /**
   * Runs `fn` with revisions recorded as `markup` says, and the document's own setting untouched:
   * nothing is written to `w:trackRevisions`, no settings part is created, and the mode a later read
   * reports is the one that was there before (CR-002 section 28.1, for an editor whose agent must
   * record its edits as a named author in a room whose tracking setting belongs to the document).
   *
   * The author, the date and the mode are restored in a `finally`, so a throw from `fn` cannot leave
   * the package tracking. It is asynchronous for one reason: it awaits `seedAnnotationIds()` before
   * running `fn`, so a revision written inside it cannot reuse an id from a part nobody has read
   * (section 28.2). `fn` itself may be synchronous.
   *
   * Calls nest, and calls that overlap in time end in whatever order they end without leaving the
   * package tracking. But the markup is the package's for as long as a call runs, not the call's:
   * while two are running, **the later one's author and mode apply to every edit**, the earlier
   * one's included, because nothing here can tell which asynchronous call an edit came from. Await
   * one before starting another when they must be recorded as different authors (section 31).
   */
  async withTracking<T>(markup: TrackingScope, fn: () => T | Promise<T>): Promise<T> {
    await this.seedAnnotationIds();
    const scope: TrackingScope = { ...markup };
    if (this.trackingScopes.length === 0) {
      this.beforeScopes = { author: this.author, date: this.trackedChangeDate, override: this.trackingOverride };
    }
    this.trackingScopes.push(scope);
    this.applyTrackingScope(scope);
    try {
      return await fn();
    } finally {
      this.trackingScopes.splice(this.trackingScopes.indexOf(scope), 1);
      const latest = this.trackingScopes[this.trackingScopes.length - 1];
      if (latest !== undefined) this.applyTrackingScope(latest);
      else if (this.beforeScopes !== undefined) {
        this.author = this.beforeScopes.author;
        this.trackedChangeDate = this.beforeScopes.date;
        this.trackingOverride = this.beforeScopes.override;
        this.beforeScopes = undefined;
      }
    }
  }

  /**
   * One `withTracking` call's markup made the package's. The tracker is left alone: the getter makes
   * another when the mode differs, and the id counter it reads is the package's, so a tracker kept
   * across the call cannot reissue an id given out inside it (section 31).
   */
  private applyTrackingScope(scope: TrackingScope): void {
    this.author = scope.author;
    this.trackedChangeDate = scope.date;
    this.trackingOverride = scope.mode ?? 'TrackAll';
  }

  /** The mode as the settings part has it, unmarshalling the part (docx4j's async counterpart of the getter). */
  async getChangeTrackingMode(): Promise<ChangeTrackingMode> {
    const settings = this.mainDocumentPart?.documentSettingsPart;
    if (!settings) return this.trackingMode ?? 'Off';
    return (this.trackingMode = modeOf(await settings.getContents()));
  }

  /** Writes `w:trackRevisions`, unmarshalling the settings part, or creating it when there is none. */
  async setChangeTrackingMode(mode: ChangeTrackingMode): Promise<void> {
    this.trackingMode = mode;
    this.tracker = undefined;
    this.annotationIdCounter = undefined;
    this.trackingPending = false;
    writeTrackRevisions(await this.settingsPart().getContents(), mode);
    if (mode !== 'Off') await this.seedAnnotationIds();
  }

  /** The settings part, created (with its relationship and content type) when the document has none. */
  private settingsPart(): DocumentSettingsPart {
    const main = this.getMainDocumentPart();
    let settings = main.documentSettingsPart;
    if (!settings) {
      settings = new DocumentSettingsPart();
      settings.setContents({});
      main.addTargetPart(settings);
    }
    return settings;
  }

  /**
   * Office JS `document.getTrackedChanges()`: every tracked change in the main document part,
   * in document order (headers and footers have their own `Body`; `getAllTrackedChanges` lists
   * every story). The part must be unmarshalled, as `body` needs it to be.
   */
  getTrackedChanges(): TrackedChange[] {
    return this.body.getTrackedChanges();
  }

  /**
   * Every tracked change in every story, in docx4j's order (its CR-043 `TrackedChanges.in`, CR-011):
   * the main document, each footnote, each endnote, each comment, then the headers and footers in the
   * order the sections reference them; a text box's after the story it is in. Each story's are its
   * `Body.getTrackedChanges()`, grouped as Office JS groups them, so changes never group across two
   * stories. `TrackedChange.part` says which part each is in.
   *
   * With a filter, the changes with a piece it matches, each whole (docx4j's `in(pkg, filter)`).
   *
   * A story part whose source holds no revision markup is not read, so it keeps its bytes; one that
   * does is unmarshalled, since the views returned must be resolvable, and so is re-marshalled on save.
   * An extension: Office JS lists one body at a time.
   */
  async getAllTrackedChanges(filter?: TrackedChangeSelection): Promise<TrackedChange[]> {
    const matches = filter === undefined ? undefined : pieceMatcher(filter);
    const out: TrackedChange[] = [];
    for (const body of await this.revisedStories()) out.push(...trackedChangesOfStory(body));
    return matches ? out.filter((change) => change.pieces.some(matches)) : out;
  }

  /**
   * Accepts every tracked change in every story: the main document, the footnotes, the endnotes and
   * the comments, the headers and footers, and the text boxes in each. Word's
   * `Document.AcceptAllRevisions` did that on docx4j's CR-043 probe (Word 16.0.20326), and left no
   * revision in any story; `Body.acceptAll` resolves its own story only, as Office JS's `body` does
   * (CR-002 section 49). A story part with no revision markup is not read, so it keeps its bytes.
   * Returns how many changes were listed, story by story. An extension, named after Word's verb.
   *
   * With a filter (CR-011), only the single changes it matches are accepted, as `Body.acceptAll`
   * takes one, and the count is of the listed changes with a matching piece.
   *
   * A package whose styles or numbering part cannot be read, which the content API refuses (CR-001
   * section 26), is resolved all the same, as docx4j resolves it: resolving a change reads no style
   * (CR-012 section 31). The part is left as it is, so a save copies it as it was read.
   */
  async acceptAllRevisions(filter?: TrackedChangeSelection): Promise<number> {
    return this.resolveEveryStory('accept', filter);
  }

  /** Rejects every tracked change in every story, as `acceptAllRevisions` accepts them (Word's `Document.RejectAllRevisions`). */
  async rejectAllRevisions(filter?: TrackedChangeSelection): Promise<number> {
    return this.resolveEveryStory('reject', filter);
  }

  private async resolveEveryStory(what: 'accept' | 'reject', filter: TrackedChangeSelection | undefined): Promise<number> {
    if (filter !== undefined) pieceMatcher(filter);        // a filter misread throws before anything is read or resolved
    let count = 0;
    for (const body of await this.revisedStories(true)) count += resolveStory(body, what, filter);
    return count;
  }

  /**
   * A story part's body for resolve-all: `getBody()`, or, where the package's resolver refuses the document
   * because its styles or numbering part cannot be read (CR-001 section 26), the body without the resolver,
   * which resolving a change doesn't read (CR-012 section 31). The numbering definitions are still read where
   * that part can be, for Reject's rule on a list paragraph's recorded indent (`dropLevelIndent`).
   */
  private async resolvableBody(part: MainDocumentPart | HeaderPart | FooterPart): Promise<Body> {
    try {
      return await part.getBody();
    } catch (e) {
      if (unreadablePartOf(e) === undefined) throw e;
    }
    await part.getContents();
    await this.numberingDefinitionsPart?.getDefinitions().catch(() => undefined);
    await this.glossaryEntries.load(this.getMainDocumentPart().glossaryDocumentPart);
    return part.body;
  }

  /**
   * The body of every story whose part holds revision markup, in docx4j's order (its CR-043
   * `TrackedChanges.in`): the main document, each footnote, each endnote, each comment, then the
   * headers and footers in section order (`inSectionOrder`). A footnote, an endnote or a comment is a
   * body of its own over its content. `resolving`: for resolve-all, which reads a package whose styles or
   * numbering part cannot be read (`resolvableBody`); the listing refuses it, since its views read formatting.
   */
  private async revisedStories(resolving = false): Promise<Body[]> {
    const main = this.getMainDocumentPart();
    const bodyOf = (part: MainDocumentPart | HeaderPart | FooterPart): Promise<Body> => resolving ? this.resolvableBody(part) : part.getBody();
    const out: Body[] = [];
    if (await holdsRevisions(main)) out.push(await bodyOf(main));
    // a note or comment a resolution has taken the reference or anchor of goes on save; it is no story now
    const pending = this.pendingNoteRemovals;
    const going = pending.footnote.size + pending.endnote.size > 0 ? notesGoing(await main.readContents(), pending) : pending;
    for (const [part, kind] of [[main.footnotesPart, 'footnote'], [main.endnotesPart, 'endnote']] as const) {
      if (!part || !(await holdsRevisions(part))) continue;
      const contents = await part.getContents();
      for (const note of (kind === 'footnote' ? (contents as wml.CTFootnotes).footnote : (contents as wml.CTEndnotes).endnote) ?? []) {
        if ((note.type === undefined || note.type === 'normal') && going[kind].has(Number(note.id))) continue;
        out.push(new Body(part, note as { content?: never[] }, `${kind}:${note.id}`, this));
      }
    }
    const comments = main.commentsPart;
    if (comments && (await holdsRevisions(comments))) {
      for (const comment of (await comments.getContents()).comment ?? []) {
        if (this.pendingCommentRemovals.has(comment.id as number)) continue;
        out.push(new Body(comments, comment as { content?: never[] }, `comment:${comment.id}`, this));
      }
    }
    const revised: (HeaderPart | FooterPart)[] = [];
    for (const part of [...main.headerParts, ...main.footerParts]) if (await holdsRevisions(part)) revised.push(part);
    for (const part of revised.length > 1 ? await inSectionOrder(main, revised) : revised) out.push(await bodyOf(part));
    return out;
  }

  /** The tracker every content-API mutation asks for; undefined while the mode is `Off`. */
  get changeTracker(): ChangeTracker | undefined {
    const mode = this.changeTrackingMode;
    if (mode === 'Off') return undefined;
    if (!this.tracker || this.tracker.mode !== mode) this.tracker = new ChangeTracker(this, mode);
    return this.tracker;
  }

  /**
   * The objects an XPath selects in a part of this document, through the package's engine
   * (CR-006; docx4j `MainDocumentPart.getJAXBNodesViaXPath`). The part defaults to the main
   * document part, which is what a `//w:p[...]` expression means.
   */
  async selectObjects(xpath: string, options: { part?: XmlPart<unknown>; namespaces?: Record<string, string> } = {}): Promise<Bound[]> {
    const part = options.part ?? this.getMainDocumentPart();
    return part.selectObjects(xpath, { engine: this.xpathEngine, namespaces: options.namespaces });
  }

  /**
   * TrackingHost: a floor for the annotation id, from the WordprocessingML parts that were **not**
   * unmarshalled; `seedAnnotationIds()` fills it. 0 until then (CR-002 section 28.2).
   */
  annotationIdFloor = 0;

  /**
   * TrackingHost: the last annotation id issued, shared by every tracker this package makes (CR-002
   * section 31). Forgotten when the mode is set, as the tracker used to be, so that the next id is
   * found by a fresh scan of whatever has arrived since by other routes (`insertOoxml`, `setContents`).
   */
  annotationIdCounter: number | undefined;

  /**
   * Raises `annotationIdFloor` above every annotation id in the WordprocessingML parts that are not
   * unmarshalled, reading each **privately** (`readContents`, CR-001 Phase D's device), so that a
   * part nobody has touched keeps its byte-for-byte round trip and still cannot have its ids reused.
   *
   * Awaited by `setChangeTrackingMode()` and by `withTracking()`, which is where tracking is turned
   * on; a caller that uses the synchronous `changeTrackingMode` setter on a document with unread
   * parts should await this itself, since `nextId()` cannot (the content API's setters are
   * synchronous, which is why the floor exists at all rather than the scan being made async).
   *
   * A part is read once for the bytes it holds: an agent that wraps every edit in `withTracking`
   * would otherwise re-read every header, footer and note part each time (section 31). Its source
   * bytes cannot change; bytes that were set are read again when they are set again.
   */
  async seedAnnotationIds(): Promise<number> {
    for (const part of this.parts) {
      if (!(part instanceof XmlPart) || part.isUnmarshalled) continue;
      if (!part.partName.name.startsWith('/word/')) continue;
      const read: Uint8Array | true = part.isUntouched ? true : await part.getBytes();
      if (this.seededParts.get(part) === read) continue;
      let tree: unknown;
      try { tree = await part.readContents(); } catch { tree = undefined; }   // an unreadable part cannot hold ids we must avoid
      if (typeof tree === 'object' && tree !== null) {
        this.annotationIdFloor = highestAnnotationId(tree, this.annotationIdFloor);
      }
      this.seededParts.set(part, read);
    }
    return this.annotationIdFloor;
  }

  /**
   * Records the highest annotation id of a part the caller has read itself, so that
   * `seedAnnotationIds()` does not read it again. An editor that imports the main document part into
   * a model of its own knows that part's ids already, and seeding would parse it a second time -
   * 1.06 s for a 255-page document (CR-002 section 34). The floor rises to `highest` at once, and
   * the part counts as read for the bytes it holds now: set its bytes again and the next seed reads
   * it afresh; unmarshal it and the counter's own scan of it covers it.
   *
   * The caller vouches for the number: one lower than the part's highest id lets a new revision
   * reuse an id. Asynchronous only because a part whose bytes were set is keyed on those bytes.
   */
  async noteAnnotationIds(part: XmlPart<unknown>, highest: number): Promise<void> {
    if (!Number.isInteger(highest) || highest < 0) {
      throw new Docx4JException(`The highest annotation id must be a non-negative integer, not ${String(highest)}`);
    }
    if (this.parts.get(part.partName.name) !== part) {
      throw new Docx4JException(`${part.partName.name} is not a part of this package`);
    }
    this.annotationIdFloor = Math.max(this.annotationIdFloor, highest);
    if (!part.isUnmarshalled) this.seededParts.set(part, part.isUntouched ? true : await part.getBytes());
  }

  /** TrackingHost: the trees a new revision id must be above, which is every part already unmarshalled. */
  markupRoots(): object[] {
    const out: object[] = [];
    for (const part of this.parts) {
      if (part instanceof XmlPart && part.isUnmarshalled) {
        const contents = part.contents;
        if (typeof contents === 'object' && contents !== null) out.push(contents);
      }
    }
    return out;
  }

  /**
   * Asks for style definitions a synchronous setter has referenced; they are ensured on save, as
   * `pkg.styles.ensure(ids)` would, and a document that already has them keeps its styles part
   * byte for byte (CR-002 section 25). Await `styles.ensure` instead to have them at once.
   */
  requireStyles(ids: Iterable<string>): void {
    for (const id of ids) this.requiredStyles.add(id);
  }

  /** A clone carries the identity, the tracking date, the theme setting, the XPath engine and the styles still to ensure. */
  protected override copyPackageSettingsTo(target: OpcPackage): void {
    if (!(target instanceof WordprocessingMLPackage)) return;
    target.requireStyles(this.requiredStyles);
    target.author = { ...this.author };
    for (const id of this.pendingCommentRemovals) target.pendingCommentRemovals.add(id);
    for (const id of this.pendingNoteRemovals.footnote) target.pendingNoteRemovals.footnote.add(id);
    for (const id of this.pendingNoteRemovals.endnote) target.pendingNoteRemovals.endnote.add(id);
    for (const [name, ids] of this.pendingRelationshipRemovals) target.pendingRelationshipRemovals.set(name, new Set(ids));
    this.glossaryEntries.copyTo(target.glossaryEntries);
    target.trackedChangeDate = this.trackedChangeDate;
    target.fonts.defaultTheme = this.fonts.defaultTheme;
    target.fonts.defaultEastAsiaLanguage = this.fonts.defaultEastAsiaLanguage;
    target.xpathEngine = this.xpathEngine;
  }

  override async saveTo<R>(sink: PartSink<R>): Promise<R> {
    if (this.trackingPending) await this.setChangeTrackingMode(this.trackingMode ?? 'Off');
    // what removed content took with it, until nothing more goes: a removed note takes the comments
    // anchored in it, and a removed note or comment the relationships its content held, which the last
    // step settles (CR-002 section 50; docx4j's Removals.flush repeats the same way)
    const notes = this.pendingNoteRemovals;
    for (let round = 0; round < 10 && this.pendingCommentRemovals.size + notes.footnote.size + notes.endnote.size > 0; round++) {
      if (this.pendingCommentRemovals.size > 0) await flushPendingCommentRemovals(await this.getBody());
      if (notes.footnote.size + notes.endnote.size > 0) await flushPendingNoteRemovals(this.getMainDocumentPart(), notes, this);
    }
    if (this.pendingRelationshipRemovals.size > 0) flushPendingRelationshipRemovals(this, this.pendingRelationshipRemovals);
    if (this.glossaryEntries.waiting) {
      await this.glossaryEntries.flush(this, {
        glossary: () => new GlossaryDocumentPart(),
        styles: () => new StyleDefinitionsPart('/word/glossary/styles.xml'),
      });
    }
    const restore = await this.sectionsHost?.beforeSave();
    try {
      if (this.requiredStyles.size > 0) {
        await this.styles.ensure([...this.requiredStyles]);
        this.requiredStyles.clear();
      }
      return await super.saveTo(sink);
    } finally {
      restore?.();
    }
  }

  /**
   * The paragraph at an address anywhere in the document: 'body/3', 'header:rId5/0', 'footnote:2/0',
   * 'endnote:1/0', 'comment:5/0', 'body/3/textbox:0/1' (a text box's paragraph, read-only: CR-012 D4 and
   * D5), a paraId, or a text match. Undefined where the address names no paragraph.
   */
  async paragraphAt(address: Address): Promise<Paragraph | undefined> {
    for (const body of await this.bodies(address)) {
      const p = body.paragraphAt(address);
      if (p) return p;
    }
    return undefined;
  }

  /**
   * Every paragraph and table with its address, style and text (CR-002 section 3.3), read by the text model
   * under one context (CR-012 D3: `Body.outline`, whose options it takes): the main document, then each
   * header and footer. Unmarshals the main part, headers and footers.
   */
  async outline(options?: TextOptionsInit | TextOptions, context?: TextContext): Promise<DocumentOutline> {
    const main = await this.getBody();
    const ctx = context ?? await Texts.contextOf(this);
    const out: DocumentOutline = { ...await main.outline(options, ctx), headers: [], footers: [] };
    for (const part of this.getMainDocumentPart().headerParts) {
      const body = await part.getBody();
      out.headers.push({ relId: part.sourceRelationship?.id ?? '', partName: part.partName.name, ...await body.outline(options, ctx) });
    }
    for (const part of this.getMainDocumentPart().footerParts) {
      const body = await part.getBody();
      out.footers.push({ relId: part.sourceRelationship?.id ?? '', partName: part.partName.name, ...await body.outline(options, ctx) });
    }
    return out;
  }

  private async bodies(address: Address): Promise<Body[]> {
    const main = this.getMainDocumentPart();
    if (typeof address === 'string' && !address.startsWith('w14:')) {
      const prefix = address.split('/')[0]!;
      if (prefix === 'body') return [await main.getBody()];
      const [kind, relId] = prefix.split(':');
      if (kind === 'footnote' || kind === 'endnote' || kind === 'comment') {
        // a note's or a comment's body, by its w:id, as the text model and Comment address them (CR-012 D4)
        const part = kind === 'footnote' ? main.footnotesPart : kind === 'endnote' ? main.endnotesPart : main.commentsPart;
        if (!part) return [];
        const contents = await part.getContents() as { footnote?: { id?: unknown }[]; endnote?: { id?: unknown }[]; comment?: { id?: unknown }[] };
        const entry = (contents[kind] ?? []).find((e) => String(e.id) === relId);
        await this.getPropertyResolver().catch(() => undefined);
        return entry ? [new Body(part, entry as { content?: never[] }, `${kind}:${relId}`, this)] : [];
      }
      const parts = kind === 'header' ? main.headerParts : kind === 'footer' ? main.footerParts : [];
      const part = parts.find((p) => p.sourceRelationship?.id === relId || p.partName.fileName === relId);
      return part instanceof HeaderPart || part instanceof FooterPart ? [await part.getBody()] : [];
    }
    const all: Body[] = [await main.getBody()];
    for (const part of [...main.headerParts, ...main.footerParts]) all.push(await part.getBody());
    return all;
  }

  // --- custom XML (CR-002 phase E) ---

  /**
   * The XPath engine the custom XML views use (CR-002 section 3.6): `document.evaluate` in a
   * browser or an add-in, the optional `xpath` package in Node. Settable, so a consumer with
   * another DOM (or one who wants no dynamic import) plugs in its own. Warmed once by
   * `customXmlParts.load()`; every node call is synchronous afterwards.
   */
  xpathEngine: XPathEngine = new DefaultXPathEngine();

  /**
   * The document's style definitions as a verb that needs no `Body`: `ensure(ids)` splices in a
   * style the document lacks, out of the same defaults `createPackage()` writes, with what it is
   * based on and linked to (CR-002 section 22.2).
   */
  get styles(): StylesFacade {
    return (this.stylesFacade ??= new StylesFacade(this));
  }

  private stylesFacade: StylesFacade | undefined;

  /**
   * The document's sections, in order (Office JS `document.sections`; CR-002 section 69), each with its headers and
   * footers: `const [first] = await pkg.getSections(); first.getHeader('Primary').insertParagraph('Draft', 'End')`.
   *
   * Reads the header and footer parts, so that `getHeader` can give its `Body` at once, as Office JS's does; one it
   * reads and nothing changes is still copied from its source on save. {@link sections} is the same list afterwards.
   */
  async getSections(): Promise<Section[]> {
    await this.packageSections.read();
    return this.sections;
  }

  /** The document's sections as they are now, once `getSections()` has read them. */
  get sections(): Section[] {
    return this.packageSections.sections;
  }

  private get packageSections(): PackageSections {
    return (this.sectionsHost ??= new PackageSections(this, () => this.settingsPart()));
  }

  private sectionsHost: PackageSections | undefined;

  /**
   * The styles part, made when the document has none: an empty one, with no document defaults and no language, so that no text
   * already there changes (CR-042 section 3.2; until 0.10.0 it held docx4j's default styles, 11 pt with 10 pt after). A document
   * created here has the default styles from the start. `styles.ensure(ids)` is the way to add a style.
   */
  ensureStyleDefinitionsPart(): StyleDefinitionsPart {
    const main = this.getMainDocumentPart();
    let part = main.styleDefinitionsPart;
    if (!part) {
      part = new StyleDefinitionsPart();
      part.setXml(EMPTY_STYLES_XML);
      main.addTargetPart(part);
    }
    return part;
  }

  /**
   * The document's list definitions as verbs that need no paragraph: `newList()` and
   * `restart(numId)` (CR-002 section 19). `Paragraph.startNewList()` and `List.restart()` are
   * Office JS's shapes and remain; this is for a caller that holds a `w:numId` rather than a
   * paragraph - an editor with its own document model, writing `w:numPr` itself.
   */
  get numbering(): NumberingFacade {
    return (this.numberingFacade ??= new NumberingFacade(this));
  }

  private numberingFacade: NumberingFacade | undefined;

  /**
   * Office JS `document.customXmlParts`: the custom XML data storage parts as views, with
   * `add`, and docx4j's `applyBindings()` / `updateFromContentControls()` (CR-002 section 3.5).
   */
  get customXmlParts(): CustomXmlPartCollection {
    const pkg = this;
    return (this.customXmlPartCollection ??= new CustomXmlPartCollection({
      // a getter, so that setting pkg.xpathEngine later is seen by the collection
      get xpathEngine(): XPathEngine { return pkg.xpathEngine; },
      customXmlDataStorageParts: this.customXmlDataStorageParts,
      getBoundBodies: async () => {
        const main = this.getMainDocumentPart();
        const bodies = [await main.getBody()];
        for (const part of [...main.headerParts, ...main.footerParts]) bodies.push(await part.getBody());
        return bodies;
      },
      boundBodies: () => {
        const main = this.mainDocumentPart;
        if (!main?.isUnmarshalled) return [];
        const bodies = [main.body];
        for (const part of [...main.headerParts, ...main.footerParts]) if (part.isUnmarshalled) bodies.push(part.body);
        return bodies;
      },
      customXmlRelationshipSource: () => this.getMainDocumentPart(),
      xhtmlHost: this,
      fragmentHost: this as unknown as FragmentHost,
      getPropertyResolver: () => this.getPropertyResolver(),
    }));
  }
  private customXmlPartCollection: CustomXmlPartCollection | undefined;

  protected override get progId(): string {
    return 'Word.Document';
  }
}

/**
 * Headers and footers in docx4j's order (its CR-043 `Lister.headersAndFooters`): as the sections
 * reference them, in document order, a part once, then any other in the order of the main part's
 * relationships. The main part's tree is read privately, so a main part nobody has otherwise read keeps
 * its bytes.
 */
async function inSectionOrder<P extends HeaderPart | FooterPart>(main: MainDocumentPart, parts: P[]): Promise<P[]> {
  const rels = main.relationshipsPart;
  if (!rels) return parts;
  const order: P[] = [];
  const add = (part: Part | undefined): void => {
    const known = parts.find((p) => p === part);
    if (known && !order.includes(known)) order.push(known);
  };
  const body = (await main.readContents()).body;
  for (const sectPr of sectionsOf(body)) for (const ref of sectPr.egHdrFtrReferences ?? []) add(rels.getPart(ref.id));
  for (const rel of rels.list) add(rels.getPart(rel));
  for (const part of parts) if (!order.includes(part)) order.push(part);
  return order;
}

/**
 * The body's `w:sectPr`s in document order, the paragraphs' first and the body's own last, as docx4j's
 * walk finds them: not inside a run (where a text box's paragraphs are), DOM the model does not type
 * left alone.
 */
function sectionsOf(body: wml.Body | undefined): wml.SectPr[] {
  const out: wml.SectPr[] = [];
  const visit = (o: unknown): void => {
    if (typeof o !== 'object' || o === null || typeof (o as { nodeType?: unknown }).nodeType === 'number') return;
    if (Array.isArray(o)) { for (const item of o) visit(item); return; }
    const typeName = (o as { TYPE_NAME?: string }).TYPE_NAME;
    if (typeName === 'org_docx4j_wml.SectPr') { out.push(o as wml.SectPr); return; }
    if (typeName === 'org_docx4j_wml.R') return;
    for (const key in o) if (key !== 'PARENT') visit((o as Record<string, unknown>)[key]);
  };
  visit(body?.content);
  if (body?.sectPr) out.push(body.sectPr);
  return out;
}

/** Revision markup, by local name in any prefix: what a story part holds when it has a tracked change to resolve. */
const REVISION_MARKUP = /<(?:[\w.-]+:)?(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange|tblGridChange|tblPrExChange|cellIns|cellDel|cellMerge|numberingChange|customXmlInsRangeStart|customXmlDelRangeStart)[\s/>]/;

/**
 * True when a story part may hold a tracked change: always once it is unmarshalled, else when its
 * source has revision markup, read without unmarshalling it, so a part with none keeps its bytes.
 */
async function holdsRevisions(part: XmlPart<unknown>): Promise<boolean> {
  return part.isUnmarshalled || REVISION_MARKUP.test(await part.getXml());
}

/**
 * `w:trackRevisions` is a flag, so a file cannot distinguish `TrackAll` from `TrackMineOnly`;
 * a document that has it on reads as `TrackAll`, and either value writes it.
 */
function modeOf(settings: wml.CTSettings): ChangeTrackingMode {
  const flag = settings.trackRevisions;
  return flag === undefined || flag.val === false ? 'Off' : 'TrackAll';
}

function writeTrackRevisions(settings: wml.CTSettings, mode: ChangeTrackingMode): void {
  if (mode === 'Off') delete settings.trackRevisions; else settings.trackRevisions = {};
}

registerPackageClass(MAIN_CONTENT_TYPES, WordprocessingMLPackage);
