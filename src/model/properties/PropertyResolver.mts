// docx4j `org.docx4j.model.PropertyResolver` (CR-001 section 6.1 as CR-015 revised it).
//
// Works out the properties which actually apply to a paragraph, a run, a paragraph mark or a
// table, following the order ECMA-376 17.7.2 gives and Word applies:
//
//   effectivePPr(direct)       = docDefaults.pPr ⊕ chainPPr(styleOf(direct)) ⊕ direct
//   effectiveRPr(direct, pPr)  = docDefaults.rPr ⊕ chainRPr(styleOf(pPr)) ⊕ chainRPr(direct.rStyle) ⊕ direct
//   paragraphMarkRPr(pPr)      = docDefaults.rPr ⊕ chainRPr(styleOf(pPr)) ⊕ pPr.rPr
//   tableStyle(tblPr)          = built-in Normal Table (where its chain reaches a style named
//                                "Normal Table", or there is none) ⊕ the chain above that ⊕ tblPr
//
//   in a table cell, given its CellContext (CR-007, docx4j CR-030):
//   effectivePPr(direct, ctx)  = docDefaults.pPr ⊕ table(ctx).pPr ⊕ chainPPr(styleOf(direct)) [⊕ jc exception] ⊕ direct
//   effectiveRPr(direct, pPr, ctx)
//                              = docDefaults.rPr ⊕ level(table(ctx).rPr, chainRPr(styleOf(pPr))) [⊕ size exception]
//                                ⊕ chainRPr(direct.rStyle) ⊕ direct
//   table(ctx)                 = the table style's own pPr/rPr, then its conditional formats which
//                                apply, in ECMA-376-1 17.7.6 order
//
// where `docDefaults` is what the styles part states, and Word's own defaults for an element it
// doesn't have (`DocumentDefaults`, CR-039), `styleOf(pPr)` is the paragraph's `w:pStyle` if it names a paragraph style
// that exists, else the default paragraph style (Word writes no `w:pStyle` for it and treats a missing style
// as it), and `chainPPr`/`chainRPr` are a style's `w:basedOn` chain merged root-first *without*
// the document defaults, cached per style id.  The merging itself is `styleUtil.mts`, driven by
// the property catalogue.  Numbering level indents are folded in per layer.
//
// **Tables** (CR-007).  A table style reaches a paragraph only where the caller hands the
// resolver the paragraph's `CellContext` (`table.mts`): the overloads which take none know
// nothing of tables.  The context comes from a `TableContextTracker` during a walk, or from
// `cellContextOf(p)` for one paragraph, which costs a walk of its table per call; it is
// undefined outside a table, and in a text box, note or comment reached from a cell.  Which
// table style applies is decided by its *name*, as Word decides it, and [MS-DOCX]'s
// `overrideTableStyleFontSizeAndJustification` exception applies below compatibility mode 15
// only, where that setting is not on; its size half wherever the table style formats text at
// all (`CellContext.styleFormatsText`), giving the table level's size, the document defaults'
// where the style states none and they state one.  docx4j's synthetic style ids (`styleIdFor`,
// `syntheticStyle`, `sourceStyleOf`) serve its HTML and FO XSLT pathways and are not ported.
//
// **Colours** (CR-008 phase 2, docx4j CR-034).  A resolved colour's `w:themeColor` (or a shading's
// `w:themeFill`) is what Word draws, the value beside it a cache which can be stale: `resolveColor`
// and its siblings give the colour drawn, in the document's `getThemeColors()` (its theme part, or
// the bundled theme `pkg.fonts.defaultTheme` names where it has none, and the settings'
// `w:clrSchemeMapping`).  The effective properties themselves keep the attributes as written.
//
// **Live objects.** What the style overloads and `getEffectivePPr(pPr)` return is cached and
// shared: copy it before changing it.  The cached objects share no leaf with the styles part,
// and resolution writes nothing into the part (test/properties.test.mjs proves it by
// marshalling the part before and after).
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type * as dml from '@docx4j/generated-objects-ts/modules/org_docx4j_dml';
import { deepCopy } from '@docx4j/generated-objects-ts';
import { Docx4JException, PartUnmarshalException } from '../../opc/exceptions.mjs';
import { log } from './log.mjs';
import { NumberingDefinitions } from '../listnumbering/definitions.mjs';
import {
  applyPPr, applyPPrBase, applyRPr, applyStyle, applyStyleLevel, applyTblPr, applyToggles,
  hasDirectFormattingPPr, hasDirectFormattingRPr, isCyclic, isEmptyStyle,
} from './styleUtil.mjs';
import { DocumentDefaults, defaultStyleIdsOf } from './documentDefaults.mjs';
import { CellContext, TableContext, enclosingCellOf } from './table.mjs';
import { ThemeColors } from '../color/ThemeColors.mjs';
import { WordColors } from '../color/WordColors.mjs';
import type { ResolvedColor } from '../color/ResolvedColor.mjs';
import { themeOfSettings, type DefaultTheme, type FontSettings } from '../fonts/defaultTheme.mjs';

/** The parts the resolver reads. Structural, so this module imports no part class. */
export interface ResolverSource {
  /** The styles part's `w:styles`, or undefined when the package has none. */
  styles?: wml.Styles;
  /** The numbering part's `w:numbering`, or undefined. */
  numbering?: wml.Numbering;
  /**
   * The settings part's `w:settings`, or undefined: read for the compatibility mode and
   * `overrideTableStyleFontSizeAndJustification` (CR-007), and `w:clrSchemeMapping` (CR-008).
   * A document with none is in mode 12.
   */
  settings?: wml.CTSettings;
  /** The theme part's `a:theme`, or undefined where the package has none (CR-008). */
  theme?: dml.Theme;
  /** The bundled theme a package with no theme part is read as having; `defaultThemeSetting()`'s where undefined. */
  defaultTheme?: DefaultTheme;
}

/** As much of an `XmlPart<T>` as the resolver uses. */
interface ReadablePart<T> {
  readContents(): Promise<T>;
  readonly isUnmarshalled: boolean;
  readonly contents: T;
}

/** What `create` accepts: a WordprocessingMLPackage, or the trees on their own. */
interface PackageLike {
  getMainDocumentPart(): {
    styleDefinitionsPart?: ReadablePart<wml.Styles>;
    numberingDefinitionsPart?: ReadablePart<wml.Numbering>;
    documentSettingsPart?: ReadablePart<wml.CTSettings>;
    themePart?: ReadablePart<dml.Theme>;
  };
  fonts?: FontSettings;
}

/** The cache key for "no style" (a styles part with no default paragraph style). */
const NO_STYLE = '';

/** An empty table style: what a table with no style to apply contributes. Shared, never changed. */
const NO_TABLE_STYLE: wml.Style = Object.freeze({ TYPE_NAME: 'org_docx4j_wml.Style' }) as wml.Style;

/** Word's compatibility mode where the document states none (docx4j `CompatibilityOptions.DEFAULT_MODE`). */
const DEFAULT_COMPATIBILITY_MODE = 12;
const WORD_COMPAT_URI = 'http://schemas.microsoft.com/office/word';

/** A `w:compatSetting` of Word's own (`w:uri` its namespace), by name. */
function wordCompatSetting(settings: wml.CTSettings | undefined, name: string): wml.CTCompatSetting | undefined {
  return settings?.compat?.compatSetting?.find((cs) => cs.uri === WORD_COMPAT_URI && cs.name === name);
}

/** `compatibilityMode` (11, 12, 14 or 15); 12 where none is stated or it is unreadable. */
function compatibilityModeOf(settings: wml.CTSettings | undefined): number {
  const val = wordCompatSetting(settings, 'compatibilityMode')?.val;
  if (val === undefined || val === null) return DEFAULT_COMPATIBILITY_MODE;
  const text = String(val).trim();
  // Integer.parseInt: an optional sign and decimal digits, nothing else
  return /^[+-]?\d+$/.test(text) ? parseInt(text, 10) : DEFAULT_COMPATIBILITY_MODE;
}

/** Whether a Word compat setting is stated on (docx4j `CompatibilityOptions.setting(name, false)`). */
function compatSettingOn(settings: wml.CTSettings | undefined, name: string): boolean {
  const val = wordCompatSetting(settings, name)?.val;
  if (val === undefined || val === null) return false;
  const v = String(val).trim().toLowerCase();
  return v === '1' || v === 'true' || v === 'yes' || v === 'on';
}

/** A two-level cache: (paragraph style, table style) and then the conditions' mask - a structured key, never a joined string. */
class CompositionCache<T> {
  private readonly byStyle = new Map<string, Map<string, Map<number, T>>>();

  get(styleId: string | undefined, key: CellContext['key']): T | undefined {
    return this.byStyle.get(styleId ?? NO_STYLE)?.get(key.tableStyleId ?? NO_STYLE)?.get(key.mask);
  }

  set(styleId: string | undefined, key: CellContext['key'], value: T): void {
    let byTable = this.byStyle.get(styleId ?? NO_STYLE);
    if (byTable === undefined) this.byStyle.set(styleId ?? NO_STYLE, byTable = new Map());
    let byMask = byTable.get(key.tableStyleId ?? NO_STYLE);
    if (byMask === undefined) byTable.set(key.tableStyleId ?? NO_STYLE, byMask = new Map());
    byMask.set(key.mask, value);
  }

  clear(): void {
    this.byStyle.clear();
  }
}

/** 108 twips (0.08in): the left and right cell margin of Word's built-in Normal Table. */
export const WORD_DEFAULT_CELL_MARGIN_TWIPS = 108;

/**
 * 10 twips (0.5pt): the left and right cell margin Word gives a table which names no table style, in a package with no
 * default table style and no built-in Normal Table, or no styles part (docx4j CR-085; CR-039).
 */
export const WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS = 10;

const HEADING_NAME = /^heading ([1-9])$/i;
const HEADING_STYLE = 'Heading';

/**
 * The outline level (1-9) of a built-in heading style, from its `w:name` ("heading 1" ...
 * "heading 9"), or -1. Word identifies built-in styles by name, so this holds in every locale;
 * {@link PropertyResolver.getLvlFromHeadingStyle} keys on the English style id.
 */
export function headingLevelByName(style: wml.Style | undefined): number {
  const name = style?.name?.val;
  if (name === undefined) return -1;
  const match = HEADING_NAME.exec(name.trim());
  return match ? Number(match[1]) : -1;
}

/**
 * A styles or numbering part the resolver can't do without: when it can't be read, nothing in the
 * document can be given its formatting, so the document is refused (Jason, 2026-10-17), and the
 * error says so before it says what was wrong where. A `PartUnmarshalException` stays one, with its
 * part, location, line and column, so a caller showing the fault reads the same fields as for any
 * part.
 */
async function readOrRefuse<T>(part: { readContents(): Promise<T> }, role: 'styles' | 'numbering'): Promise<T> {
  try {
    return await part.readContents();
  } catch (e) {
    const why = role === 'styles' ? "every paragraph's formatting depends on it" : "its lists' numbers and indents depend on it";
    const lead = `The document cannot be opened: its ${role} part could not be read, and ${why}.`;
    const refusal = e instanceof PartUnmarshalException
      ? new PartUnmarshalException(`${lead} ${e.message}`, e.partName, { cause: e, location: e.location, line: e.line, column: e.column })
      : new Docx4JException(`${lead} ${e instanceof Error ? e.message : String(e)}`, { cause: e });
    refusals.set(refusal, role);
    throw refusal;
  }
}

/** Each refusal `readOrRefuse` has thrown, with the part it names. */
const refusals = new WeakMap<object, 'styles' | 'numbering'>();

/**
 * The part a refusal of the whole document names, where `e` is one: the resolver refused because the styles or the
 * numbering part cannot be read (CR-001 section 26). Undefined for any other error. Resolve-all reads such a package
 * all the same, since resolving a change reads no style (CR-012 section 31).
 */
export function unreadablePartOf(e: unknown): 'styles' | 'numbering' | undefined {
  return typeof e === 'object' && e !== null ? refusals.get(e) : undefined;
}

/** How `create` reads the parts it is given. */
export interface PropertyResolverCreateOptions {
  /**
   * Called with a styles or numbering part that cannot be read, which the resolver then leaves out, as for a package that
   * lacks it, where `create` would otherwise refuse the whole (`readOrRefuse`). The text model's reading takes this
   * (CR-012 section 28, WD REQ-801's `part.not_read`); the package's own resolver never does, so the content API still
   * refuses such a part (CR-001 section 26).
   */
  onUnreadable?: (role: 'styles' | 'numbering', error: unknown) => void;
}

/** `readOrRefuse`, or, given `onUnreadable`, undefined for a part that cannot be read, reported to it. */
async function readOrOmit<T>(part: { readContents(): Promise<T> }, role: 'styles' | 'numbering',
  onUnreadable: PropertyResolverCreateOptions['onUnreadable']): Promise<T | undefined> {
  if (onUnreadable === undefined) return readOrRefuse(part, role);
  try {
    return await part.readContents();
  } catch (e) {
    onUnreadable(role, e);
    return undefined;
  }
}

export class PropertyResolver {

  private documentDefaultPPr: wml.PPr = { TYPE_NAME: 'org_docx4j_wml.PPr' };
  private documentDefaultRPr: wml.RPr = { TYPE_NAME: 'org_docx4j_wml.RPr' };

  /** All styles in the styles part, keyed by style id (docx4j's `liveStyles`). */
  private readonly liveStyles = new Map<string, wml.Style>();
  /** How many styles the part held when `liveStyles` was last scanned; a miss rescans only when that has changed. */
  private scannedStyleCount = -1;
  /** Whether a style Word reads as its built-in Normal Table was in the styles part when `liveStyles` was last scanned. */
  private builtInNormalTableSeen = false;

  /** A style's `w:basedOn` chain merged root-first, WITHOUT the document defaults, per style id. */
  private readonly chainPPrCache = new Map<string, wml.PPr>();
  private readonly chainRPrCache = new Map<string, wml.RPr>();
  /** A character style's chain as it applies to a run, where it differs from its chain: see {@link characterLevel}. */
  private readonly characterLevelCache = new Map<string, wml.RPr>();
  /** The document defaults with the chain applied over them: what the style overloads return. */
  private readonly effectivePPrByStyle = new Map<string, wml.PPr>();
  private readonly effectiveRPrByStyle = new Map<string, wml.RPr>();

  /** Each table style's `w:basedOn` chain merged, by id; styles only, so `refresh()` clears it. */
  private readonly tableStyleChains = new Map<string, wml.Style>();
  /**
   * A paragraph style composed over a table level, document defaults included; by (paragraph
   * style, table level). What the overloads with a context start from, as
   * `getEffectivePPr(styleId)` is what they start from without one.
   */
  private readonly composedPPrCache = new CompositionCache<wml.PPr>();
  private readonly composedRPrCache = new CompositionCache<wml.RPr>();
  /** See {@link appliesTableStyleSizeJcException}; read once per `refresh()`. */
  private tableStyleSizeJcException = true;
  /**
   * Whether the document defaults state a size, rather than the 10pt the resolver
   * makes explicit where they do not: the size exception takes the document defaults' size only
   * where they state one. Word's own 12pt, where there is no `w:rPrDefault`, counts as stated, as
   * docx4j has it (its save writes them as the `w:docDefaults`; not measured under the exception).
   * Read once per `refresh()`.
   */
  private docDefaultsStateSize = false;

  /** Whether a paragraph style and a character style hide a run, by paragraph style then character style (`isVanishedByStyles`). */
  private readonly vanishCache = new Map<string | undefined, Map<string | undefined, boolean>>();
  /** Whether a table style's merged chain states `w:vanish`, by id (`vanishedInCell`). */
  private readonly tableStyleVanish = new Map<string, boolean>();

  /** Missing styles are logged once each per resolver. */
  private readonly missingLogged = new Set<string>();
  /** So are those a `w:pStyle` names which aren't paragraph styles. */
  private readonly notParagraphStyleLogged = new Set<string>();

  private numberingDefinitions: NumberingDefinitions | undefined;

  defaultParagraphStyleId: string | undefined;
  private defaultCharacterStyleId: string | undefined;
  private defaultTableStyleId: string | undefined;

  private source: ResolverSource;

  private constructor(private readonly provider: () => ResolverSource,
    /** Set when the styles tree the resolver holds is not the styles part's own. */
    private readonly stylesArePrivate: () => boolean = () => false) {
    this.source = provider();
    this.init();
  }

  /**
   * Builds a resolver over a package's styles and numbering parts (docx4j's constructor,
   * which can do this synchronously because JAXB is).
   *
   * The parts are read with `readContents()`, which does **not** mark them unmarshalled, so a
   * document whose styles nobody has edited still saves byte for byte. Once something else
   * unmarshals the part - the comment styles, a caller's `getContents()` - `refresh()` picks
   * up that live tree instead of the private copy.
   *
   * A styles or numbering part that cannot be read refuses the whole, unless `options.onUnreadable` is given, when the part
   * is left out and reported to it.
   */
  static async create(pkg: PackageLike | ResolverSource, options?: PropertyResolverCreateOptions): Promise<PropertyResolver> {
    if (typeof (pkg as PackageLike).getMainDocumentPart !== 'function') {
      const source = pkg as ResolverSource;
      return new PropertyResolver(() => source);
    }
    let main;
    try {
      main = (pkg as PackageLike).getMainDocumentPart();
    } catch (e) {
      throw new Docx4JException('A PropertyResolver needs a main document part', { cause: e });
    }
    const stylesPart = main.styleDefinitionsPart;
    const numberingPart = main.numberingDefinitionsPart;
    const privateStyles = stylesPart === undefined ? undefined : await readOrOmit(stylesPart, 'styles', options?.onUnreadable);
    const privateNumbering = numberingPart === undefined ? undefined : await readOrOmit(numberingPart, 'numbering', options?.onUnreadable);
    // the settings are read for two compatibility values (CR-007), privately, as the others are
    const settingsPart = main.documentSettingsPart;
    let privateSettings: wml.CTSettings | undefined;
    try {
      privateSettings = settingsPart === undefined ? undefined : await settingsPart.readContents();
    } catch (e) {
      log.warn(`The settings part could not be read; taking compatibility mode ${DEFAULT_COMPATIBILITY_MODE}: ${String(e)}`);
    }
    // the theme, for its colours (CR-008), privately too; where there is none, or it can't be read, the bundled theme
    // the package names, parsed now so that getThemeColors() needn't wait
    const themePart = main.themePart;
    let privateTheme: dml.Theme | undefined;
    try {
      privateTheme = themePart === undefined ? undefined : await themePart.readContents();
    } catch (e) {
      log.warn(`The theme part could not be read; its colours are the default theme's: ${String(e)}`);
    }
    const defaultTheme = themeOfSettings((pkg as PackageLike).fonts);
    await ThemeColors.loadDefaultTheme(defaultTheme);
    return new PropertyResolver(
      () => ({
        styles: stylesPart?.isUnmarshalled === true ? stylesPart.contents : privateStyles,
        numbering: numberingPart?.isUnmarshalled === true ? numberingPart.contents : privateNumbering,
        settings: settingsPart?.isUnmarshalled === true ? settingsPart.contents : privateSettings,
        theme: themePart?.isUnmarshalled === true ? themePart.contents : privateTheme,
        defaultTheme,
      }),
      () => stylesPart !== undefined && !stylesPart.isUnmarshalled,
    );
  }

  /** Builds a resolver over object trees directly (a test, or parts already in hand). */
  static fromSource(source: ResolverSource): PropertyResolver {
    return new PropertyResolver(() => source);
  }

  // ------------------------------------------------------------------ init

  private init(): void {
    const styles = this.source.styles;
    this.liveStyles.clear();
    this.scannedStyleCount = -1;
    if (styles !== undefined) this.scanStyles();
    const defaults = defaultStyleIdsOf(styles);
    this.defaultParagraphStyleId = defaults.paragraph;
    this.defaultCharacterStyleId = defaults.character;
    this.defaultTableStyleId = defaults.table;
    if (this.defaultParagraphStyleId === undefined) log.warn('No default paragraph style!!');

    // [MS-DOCX] overrideTableStyleFontSizeAndJustification: see appliesTableStyleSizeJcException
    const settings = this.source.settings;
    this.tableStyleSizeJcException = compatibilityModeOf(settings) < 15
      && !compatSettingOn(settings, 'overrideTableStyleFontSizeAndJustification');

    // what w:docDefaults states, and Word's own where an element is absent (CR-039). Private
    // copies: the resolver's defaults are its own, so nothing below writes into the
    // styles part (until CR-015 phase 3 the w:sz 20 default went into the part, and a docx
    // saved after an export carried it)
    const docDefaults = DocumentDefaults.of(styles);
    this.documentDefaultPPr = docDefaults.pPr();
    this.documentDefaultRPr = docDefaults.rPr();
    this.docDefaultsStateSize = this.documentDefaultRPr.sz !== undefined;
    if (this.documentDefaultRPr.sz === undefined) {
      // the standard's default made explicit: 10pt where a w:rPrDefault states no size (measured, CR-015 probe
      // styles-no-size-anywhere: identical to an explicit 10pt run)
      this.documentDefaultRPr.sz = { TYPE_NAME: 'org_docx4j_wml.HpsMeasure', val: 20 };
    }

    this.numberingDefinitions = this.source.numbering === undefined
      ? undefined
      : new NumberingDefinitions(this.source.numbering, (styleId) => this.getLiveStyle(styleId));
  }

  /** (Re)read the styles part into `liveStyles`. A style with no id is skipped. */
  private scanStyles(): void {
    const list = this.source.styles?.style ?? [];
    this.builtInNormalTableSeen = false;
    for (const style of list) {
      if (style.type === 'table' && PropertyResolver.isBuiltInNormalTable(style)) this.builtInNormalTableSeen = true;
      if (style.styleId === undefined) continue;
      this.liveStyles.set(style.styleId, style);
    }
    this.scannedStyleCount = list.length;
  }

  /**
   * The style with this id, rescanning the styles part on a miss - and only when the list's
   * size has changed - so that a style *added* to the part after this resolver was built is
   * still found. A style *modified* or *removed* needs {@link refresh}.
   */
  private getLiveStyle(styleId: string | undefined): wml.Style | undefined {
    if (styleId === undefined) return undefined;
    let style = this.liveStyles.get(styleId);
    if (style === undefined && (this.source.styles?.style?.length ?? 0) !== this.scannedStyleCount) {
      this.scanStyles();
      style = this.liveStyles.get(styleId);
    }
    return style;
  }

  private logMissing(styleId: string): void {
    if (this.missingLogged.has(styleId)) return;
    this.missingLogged.add(styleId);
    log.warn(`Style definition not found: ${styleId} (logged once)`);
  }

  /**
   * Discard cached state and re-read the styles part. A style merely *added* is picked up
   * automatically; call this when a style has been modified or removed, or the styles part's
   * contents replaced. The content API calls it where it creates a style.
   */
  refresh(): void {
    this.chainPPrCache.clear();
    this.chainRPrCache.clear();
    this.characterLevelCache.clear();
    this.effectivePPrByStyle.clear();
    this.effectiveRPrByStyle.clear();
    this.vanishCache.clear();
    this.clearTableCaches();
    this.missingLogged.clear();
    this.notParagraphStyleLogged.clear();
    this.themeColors = undefined;
    this.source = this.provider();
    this.init();
  }

  // ------------------------------------------------------------------ colours (CR-008 phase 2)

  private themeColors: ThemeColors | undefined;

  /**
   * The document's theme colours: its theme part (or the bundled theme `pkg.fonts.defaultTheme` names where it has
   * none) and the settings' `w:clrSchemeMapping`. Read once per `refresh()`. A resolver made `fromSource` with no
   * theme parses the bundled one, which needs the objects package's context built (`ThemeColors.loadDefaultTheme()`).
   */
  getThemeColors(): ThemeColors {
    this.themeColors ??= ThemeColors.ofTheme(this.source.theme, this.source.defaultTheme)
      .withWordMapping(this.source.settings?.clrSchemeMapping);
    return this.themeColors;
  }

  /**
   * The colour Word draws for a run's `w:color`: its theme reference where it has one (the value beside it is a
   * cache), else its value.
   *
   * @returns undefined for automatic: the caller's default (black text, as a rule)
   */
  resolveColor(color: wml.Color | undefined): ResolvedColor | undefined {
    return WordColors.of(color, this.getThemeColors());
  }

  /** A border's colour, as {@link resolveColor}; undefined for automatic. docx4j `resolveColor(CTBorder)`. */
  resolveBorderColor(border: wml.CTBorder | undefined): ResolvedColor | undefined {
    return WordColors.ofBorder(border, this.getThemeColors());
  }

  /** An underline's colour, as {@link resolveColor}; undefined for automatic (the text's). docx4j `resolveColor(U)`. */
  resolveUnderlineColor(u: wml.U | undefined): ResolvedColor | undefined {
    return WordColors.ofUnderline(u, this.getThemeColors());
  }

  /** A shading's fill (`w:fill`, `w:themeFill`); undefined for automatic. */
  resolveFill(shd: wml.CTShd | undefined): ResolvedColor | undefined {
    return WordColors.fill(shd, this.getThemeColors());
  }

  /** A shading's pattern colour (`w:color`, `w:themeColor`); undefined for automatic. */
  resolvePatternColor(shd: wml.CTShd | undefined): ResolvedColor | undefined {
    return WordColors.pattern(shd, this.getThemeColors());
  }

  // ------------------------------------------------------------------ defaults

  getDocumentDefaultPPr(): wml.PPr {
    return this.documentDefaultPPr;
  }

  getDocumentDefaultRPr(): wml.RPr {
    return this.documentDefaultRPr;
  }

  /**
   * The id of the default paragraph style: the one marked `w:default="1"`, else the paragraph style named "Normal" which
   * isn't custom (`defaultStyleIdsOf`); undefined where the styles part has neither.
   */
  getDefaultParagraphStyleId(): string | undefined {
    return this.defaultParagraphStyleId;
  }

  /** The default paragraph style's effective `w:pPr`, as `getEffectivePPr(styleId)` gives it. */
  getResolvedDefaultParagraphStyle(): wml.PPr {
    return this.getEffectivePPr(this.defaultParagraphStyleId);
  }

  /** The style with this id, or undefined (docx4j `getStyle`). */
  getStyle(styleId: string | undefined): wml.Style | undefined {
    return this.getLiveStyle(styleId);
  }

  /**
   * The styles part's `w:style` elements in document order, from the tree this resolver reads (its
   * private copy, or the part's own once that is unmarshalled); empty where there is no styles part.
   * docx4j reads `StyleDefinitionsPart.getJaxbElement().getStyle()` where order matters
   * (`Emulator.levelStyleId`: the first paragraph style in styles.xml carrying a level owns it).
   */
  getStylesInOrder(): readonly wml.Style[] {
    return this.source.styles?.style ?? [];
  }

  /**
   * The list definitions of the numbering part this resolver read (CR-001 Phase B step 3), or
   * undefined where the package has none. The resolver builds them because the paragraph merge
   * folds a numbering level's `w:ind` into every layer (`NumberingDefinitionsPart.getInd`);
   * `NumberingDefinitionsPart.definitions` hands out this same object, so the counting and the
   * indents read one set of definitions.
   */
  getNumberingDefinitions(): NumberingDefinitions | undefined {
    return this.numberingDefinitions;
  }

  // ------------------------------------------------------------------ the chains

  /**
   * The style and the styles it is based on, root first (the base of the chain at index 0, the
   * style itself last); empty for an unknown id. A cycle, or a chain deeper than 32, ends the
   * walk where it is detected (and throws `CyclicStylesException` when
   * `throwOnCyclicStyles(true)` is set).
   */
  ancestry(styleId: string | undefined): wml.Style[] {
    const leafFirst: wml.Style[] = [];
    const seen: string[] = [];
    let id = styleId;
    while (id !== undefined) {
      if (isCyclic(id, seen)) break;
      seen.push(id);
      const style = this.getLiveStyle(id);
      if (style === undefined) {
        // "DocDefaults" is StyleTree's virtual style for the document defaults, which this
        // resolver applies itself; anything else is a reference to nothing
        if (id !== 'DocDefaults') this.logMissing(id);
        break;
      }
      leafFirst.push(style);
      id = style.basedOn?.val;
    }
    return leafFirst.reverse();
  }

  /**
   * A paragraph style's `w:basedOn` chain merged root-first, WITHOUT the document defaults:
   * what the style contributes on its own. A live, cached object: copy before changing.
   */
  getChainPPr(styleId: string | undefined): wml.PPr {
    if (styleId === undefined) return { TYPE_NAME: 'org_docx4j_wml.PPr' };
    const cached = this.chainPPrCache.get(styleId);
    if (cached !== undefined) return cached;
    const chain: wml.PPr = { TYPE_NAME: 'org_docx4j_wml.PPr' };
    for (const style of this.ancestry(styleId)) {
      this.applyPPrLayer(this.headingLayer(style), chain);
    }
    this.chainPPrCache.set(styleId, chain);
    return chain;
  }

  /**
   * A style's `w:basedOn` chain merged root-first, WITHOUT the document defaults: for a
   * character style, what it contributes over the paragraph's run properties. A live, cached
   * object: copy before changing.
   */
  getChainRPr(styleId: string | undefined): wml.RPr {
    if (styleId === undefined) return { TYPE_NAME: 'org_docx4j_wml.RPr' };
    const cached = this.chainRPrCache.get(styleId);
    if (cached !== undefined) return cached;
    const chain: wml.RPr = { TYPE_NAME: 'org_docx4j_wml.RPr' };
    for (const style of this.ancestry(styleId)) {
      applyRPr<wml.RPr>(style.rPr, chain);
    }
    this.chainRPrCache.set(styleId, chain);
    return chain;
  }

  /**
   * A character style's chain as a level over a run or a paragraph mark: {@link getChainRPr} without its highlight,
   * since Word draws no highlight from a character style (docx4j CR-060 section 13, round 6: alone, with bold, or
   * through `w:basedOn`; its save writes `w:highlight="none"` on such a run). A paragraph style's highlight and a
   * run's own are drawn. docx4j `characterLevel` (1d1b824a9). Cached; live: copy before changing.
   */
  private characterLevel(styleId: string): wml.RPr {
    const chain = this.getChainRPr(styleId);
    if (chain.highlight === undefined) return chain;
    let level = this.characterLevelCache.get(styleId);
    if (level === undefined) {
      level = deepCopy(chain);
      delete level.highlight;
      this.characterLevelCache.set(styleId, level);
    }
    return level;
  }

  /**
   * A style's own `w:pPr` as a layer of its chain. The built-in heading styles have a fixed
   * outline level, which Word takes from the style's built-in NAME ("heading 1" ...
   * "heading 9", the same in every locale; the style id is localised: "Überschrift1",
   * "Titre1"), whatever `w:outlineLvl` the style declares: where they differ the layer is a
   * copy with the level from the name, and the styles part is not touched.
   */
  private headingLayer(style: wml.Style): wml.PPr | undefined {
    const layer = style.pPr;
    const headingLevel = headingLevelByName(style);
    if (headingLevel > 0 && layer !== undefined
      && layer.outlineLvl !== undefined && layer.outlineLvl.val !== undefined
      && layer.outlineLvl.val !== headingLevel - 1) {
      const copy = deepCopy(layer);
      copy.outlineLvl!.val = headingLevel - 1;
      return copy;
    }
    return layer;
  }

  private applyPPrLayer(source: wml.PPr | undefined, destination: wml.PPr): void {
    if (source === undefined) return;
    applyPPrBase(source, destination, this.numberingDefinitions);
    destination.rPr = applyRPr<wml.ParaRPr>(source.rPr, destination.rPr,
      () => ({ TYPE_NAME: 'org_docx4j_wml.ParaRPr' }));
  }

  /** The paragraph's style: its `w:pStyle` where that names a paragraph style that exists, else the default paragraph style. */
  private paragraphStyleOf(pPr: wml.PPr | undefined): string | undefined {
    if (pPr === undefined || pPr.pStyle === undefined) return this.defaultParagraphStyleId;
    const styleId = pPr.pStyle.val;
    if (styleId === undefined) return this.defaultParagraphStyleId;
    return this.existingParagraphStyle(styleId);
  }

  /**
   * The id of the paragraph style a `w:pStyle` of this value gives a paragraph: the id itself where it names a paragraph
   * style (one with no `w:type` is); the default paragraph style's where it is undefined or empty, names no style, or
   * names a character style (even one linked to a paragraph style) or a table style, as Word reads it (docx4j's round
   * style-fallbacks, wps01 to wps05; CR-039 section 1.1). Undefined where the default applies and there is none.
   */
  paragraphStyleIdFor(pStyleVal: string | undefined): string | undefined {
    return this.existingParagraphStyle(pStyleVal === '' ? undefined : pStyleVal);
  }

  /** `styleId` if it names a paragraph style that exists, else the default paragraph style's id (logged once): {@link paragraphStyleIdFor}. */
  private existingParagraphStyle(styleId: string | undefined): string | undefined {
    if (styleId === undefined) return this.defaultParagraphStyleId;
    const style = this.getLiveStyle(styleId);
    if (style === undefined) {
      this.logMissing(styleId);
      return this.defaultParagraphStyleId;
    }
    if (style.type !== undefined && style.type !== 'paragraph') {
      if (!this.notParagraphStyleLogged.has(styleId)) {
        this.notParagraphStyleLogged.add(styleId);
        log.warn(`w:pStyle ${styleId} names a ${style.type} style; read as the default paragraph style, as Word reads it (logged once)`);
      }
      return this.defaultParagraphStyleId;
    }
    return styleId;
  }

  // ------------------------------------------------------------------ paragraphs

  /**
   * The paragraph properties which actually apply, given a paragraph's own `w:pPr`: the
   * document defaults, the paragraph style's chain, then the direct formatting. Run properties
   * are not resolved here; the paragraph mark's `w:rPr` is carried as `pPr/rPr` but is not a
   * run's formatting ({@link getEffectiveParagraphMarkRPr}).
   *
   * What is returned is a live object when the paragraph states no direct formatting: copy it
   * before changing it.
   */
  getEffectivePPr(pPr: wml.PPr | undefined): wml.PPr;
  /**
   * The paragraph properties a style resolves to (document defaults included). A style id
   * naming no paragraph style resolves as the default paragraph style does.
   */
  getEffectivePPr(styleId: string | undefined): wml.PPr;
  /**
   * The paragraph properties which apply to a paragraph in a table cell: as
   * `getEffectivePPr(pPr)`, with the table style's contribution (its own `w:pPr`, then the
   * conditional formats the paragraph is under) between the document defaults and the
   * paragraph's style, and [MS-DOCX]'s justification exception where it applies. An undefined
   * context - a paragraph in no table - resolves exactly as `getEffectivePPr(pPr)`. A live
   * object where the paragraph has no direct formatting: copy it before changing it.
   */
  getEffectivePPr(pPr: wml.PPr | undefined, cellContext: CellContext | undefined): wml.PPr;
  getEffectivePPr(arg: wml.PPr | string | undefined, cellContext?: CellContext | undefined): wml.PPr {
    if (this.composes(cellContext) && typeof arg !== 'string') {
      const composed = this.composedPPr(this.paragraphStyleOf(arg), cellContext);
      if (!hasDirectFormattingPPr(arg)) return composed;
      const effective = deepCopy(composed);
      this.applyPPrLayer(arg, effective);
      return effective;
    }
    if (arg === undefined || typeof arg === 'string') return this.effectivePPrOfStyle(arg);
    const resolved = this.effectivePPrOfStyle(this.paragraphStyleOf(arg));
    if (!hasDirectFormattingPPr(arg)) return resolved;
    const effective = deepCopy(resolved);
    this.applyPPrLayer(arg, effective);
    return effective;
  }

  private effectivePPrOfStyle(styleId: string | undefined): wml.PPr {
    const existing = this.existingParagraphStyle(styleId);
    const key = existing ?? NO_STYLE;
    const cached = this.effectivePPrByStyle.get(key);
    if (cached !== undefined) return cached;
    const resolved = deepCopy(this.documentDefaultPPr);
    this.applyPPrLayer(this.getChainPPr(existing), resolved);
    this.effectivePPrByStyle.set(key, resolved);
    return resolved;
  }

  // ------------------------------------------------------------------ runs

  /**
   * The run properties which apply to a run, given its own `w:rPr` and the `w:pPr` of the
   * paragraph it is in: document defaults, the paragraph style's run properties, the run's
   * character style, then its direct formatting. A new object each call.
   *
   * The paragraph mark's `w:rPr` is never applied to a run; for the mark itself see
   * {@link getEffectiveParagraphMarkRPr}.
   */
  getEffectiveRPr(rPr: wml.RPr | undefined, pPr?: wml.PPr | undefined): wml.RPr;
  /**
   * The run properties a style resolves to on its own: document defaults, then its `w:basedOn`
   * chain. For a paragraph style, the run properties of its paragraphs; for a character style,
   * what it contributes with nothing under it. Undefined when no such style exists.
   */
  getEffectiveRPr(styleId: string): wml.RPr | undefined;
  /**
   * The run properties which apply to a run in a table cell: as `getEffectiveRPr(rPr, pPr)`,
   * with the table style's run properties (its own, then its conditional formats') as a level
   * of the style hierarchy beneath the paragraph style's - the toggle properties combine across
   * the two (ECMA-376-1 17.7.3) - and [MS-DOCX]'s size exception where it applies. An undefined
   * context resolves exactly as `getEffectiveRPr(rPr, pPr)`. A new object each call.
   */
  getEffectiveRPr(rPr: wml.RPr | undefined, pPr: wml.PPr | undefined, cellContext: CellContext | undefined): wml.RPr;
  getEffectiveRPr(arg: wml.RPr | string | undefined, pPr?: wml.PPr | undefined,
    cellContext?: CellContext | undefined): wml.RPr | undefined {
    if (typeof arg === 'string') return this.effectiveRPrOfStyle(arg);
    if (this.composes(cellContext)) {
      const inTable = deepCopy(this.composedRPr(this.paragraphStyleOf(pPr), cellContext));
      this.applyCharacterStyleAndDirect(arg, inTable);
      return inTable;
    }
    const effective = deepCopy(this.documentDefaultRPr);
    applyRPr<wml.RPr>(this.getChainRPr(this.paragraphStyleOf(pPr)), effective);
    this.applyCharacterStyleAndDirect(arg, effective);
    return effective;
  }

  /**
   * Whether a run with no `w:vanish` of its own is hidden by its styles: the effective `w:vanish` of its
   * paragraph style (undefined: the default paragraph style) and its character style, as the text model's
   * hidden rule has it (REQ-507) outside a table; in a cell whose table style states `w:vanish`,
   * {@link vanishedInCell} answers instead. What `Paragraph.text` leaves out, as Office JS does (CR-012 phase 4,
   * check 48b case 20; check 82 in a cell). Cached per pair; a pair naming a style the part lacks is
   * not cached, so that adding the style is seen.
   */
  isVanishedByStyles(paragraphStyleId: string | undefined, runStyleId: string | undefined): boolean {
    let byRunStyle = this.vanishCache.get(paragraphStyleId);
    const cached = byRunStyle?.get(runStyleId);
    if (cached !== undefined) return cached;
    const rPr = runStyleId === undefined ? undefined : { TYPE_NAME: 'org_docx4j_wml.RPr', rStyle: { TYPE_NAME: 'org_docx4j_wml.RStyle', val: runStyleId } } as wml.RPr;
    const pPr = paragraphStyleId === undefined ? undefined : { TYPE_NAME: 'org_docx4j_wml.PPr', pStyle: { TYPE_NAME: 'org_docx4j_wml.PPrBase.PStyle', val: paragraphStyleId } } as wml.PPr;
    const vanish = this.getEffectiveRPr(rPr, pPr).vanish;
    const hidden = vanish !== undefined && vanish !== null && vanish.val !== false;
    if ((paragraphStyleId === undefined || this.getLiveStyle(paragraphStyleId) !== undefined)
      && (runStyleId === undefined || this.getLiveStyle(runStyleId) !== undefined)) {
      if (!byRunStyle) this.vanishCache.set(paragraphStyleId, byRunStyle = new Map());
      byRunStyle.set(runStyleId, hidden);
    }
    return hidden;
  }

  /**
   * For a paragraph in a table cell whose table style states `w:vanish` (its own `w:rPr` or a conditional format's): which
   * of its runs with no `w:vanish` of their own its styles hide, the table style a level beneath the paragraph style and
   * the toggles combined, as Word shows them and Office JS's text leaves them out (Word check 82, CR-012 section 32.2).
   * Undefined for a paragraph in no cell (a text box in a cell included, as `cellContextOf` reads it), in a cell whose
   * table style states no `w:vanish` (where {@link isVanishedByStyles} gives the answer), or whose `PARENT` pointers
   * aren't there. `own` is the paragraph's properties in
   * the view read. The table's context is built once a call, a walk of its rows, and only for such a table: by
   * `tableContextOf` where given (the content API's, over a table Word joins: CR-038 D7).
   */
  vanishedInCell(p: wml.P, own: wml.PPrBase | undefined = p.pPr, tableContextOf: (tbl: wml.Tbl) => TableContext = (tbl) => this.tableContext(tbl)): ((runStyleId: string | undefined) => boolean) | undefined {
    const found = enclosingCellOf(p);
    if (found === undefined) return undefined;
    const styleId = this.getTableStyleIdOf(found.tbl.tblPr as wml.CTTblPrBase | undefined);
    if (!this.tableStyleStatesVanish(styleId)) return undefined;
    const cellContext = tableContextOf(found.tbl).forParagraph(found.tr, found.tc, own as wml.PPr | undefined);
    const pStyle = own?.pStyle?.val;
    const pPr = pStyle === undefined ? undefined : { TYPE_NAME: 'org_docx4j_wml.PPr', pStyle: { TYPE_NAME: 'org_docx4j_wml.PPrBase.PStyle', val: pStyle } } as wml.PPr;
    const byRunStyle = new Map<string | undefined, boolean>();
    return (runStyleId) => {
      let hidden = byRunStyle.get(runStyleId);
      if (hidden === undefined) {
        const rPr = runStyleId === undefined ? undefined : { TYPE_NAME: 'org_docx4j_wml.RPr', rStyle: { TYPE_NAME: 'org_docx4j_wml.RStyle', val: runStyleId } } as wml.RPr;
        const vanish = this.getEffectiveRPr(rPr, pPr, cellContext).vanish;
        hidden = vanish !== undefined && vanish !== null && vanish.val !== false;
        byRunStyle.set(runStyleId, hidden);
      }
      return hidden;
    };
  }

  /** Whether a table style's merged chain states `w:vanish`, in its own `w:rPr` or a conditional format's; cached per id. */
  private tableStyleStatesVanish(styleId: string | undefined): boolean {
    const key = styleId ?? NO_STYLE;
    let states = this.tableStyleVanish.get(key);
    if (states === undefined) {
      const chain = this.getTableStyleChain(styleId);
      states = (chain.rPr?.vanish !== undefined && chain.rPr.vanish !== null)
        || (chain.tblStylePr ?? []).some((pr) => pr?.rPr?.vanish !== undefined && pr.rPr.vanish !== null);
      this.tableStyleVanish.set(key, states);
    }
    return states;
  }

  private effectiveRPrOfStyle(styleId: string): wml.RPr | undefined {
    const cached = this.effectiveRPrByStyle.get(styleId);
    if (cached !== undefined) return cached;
    if (this.getLiveStyle(styleId) === undefined) {
      this.logMissing(styleId);
      return undefined;
    }
    const resolved = deepCopy(this.documentDefaultRPr);
    applyRPr<wml.RPr>(this.getChainRPr(styleId), resolved);
    this.effectiveRPrByStyle.set(styleId, resolved);
    return resolved;
  }

  /**
   * The character style's chain, then the direct formatting.
   *
   * The character style is a **level** of the style hierarchy over the paragraph's, so its
   * toggle properties are XORed with what is beneath rather than overriding it (ECMA-376-1
   * §17.7.3). The direct formatting after it is not a level: an explicit value there is used
   * as it stands.
   */
  private applyCharacterStyleAndDirect(rPr: wml.RPr | undefined, effective: wml.RPr): void {
    const runStyleId = rPr?.rStyle?.val;
    if (runStyleId !== undefined) {
      if (this.getLiveStyle(runStyleId) === undefined) {
        this.logMissing(runStyleId);
      } else {
        applyStyleLevel(this.characterLevel(runStyleId), effective, this.documentDefaultRPr);
      }
    }
    if (hasDirectFormattingRPr(rPr)) applyRPr<wml.RPr>(rPr, effective);
  }

  /**
   * The run properties of the paragraph mark: document defaults, the paragraph style's run
   * properties, the mark's character style, then the `w:pPr`'s own `w:rPr`. What sizes an empty
   * paragraph, and what a list label starts from.
   */
  getEffectiveParagraphMarkRPr(pPr: wml.PPr | undefined, cellContext?: CellContext | undefined): wml.RPr {
    if (this.composes(cellContext)) {
      // in a table cell: the table level beneath the paragraph style's (CR-007)
      const inTable = deepCopy(this.composedRPr(this.paragraphStyleOf(pPr), cellContext));
      if (pPr?.rPr !== undefined) this.applyMarkRPr(pPr.rPr, inTable);
      return inTable;
    }
    const effective = deepCopy(this.documentDefaultRPr);
    applyRPr<wml.RPr>(this.getChainRPr(this.paragraphStyleOf(pPr)), effective);
    if (pPr?.rPr !== undefined) this.applyMarkRPr(pPr.rPr, effective);
    return effective;
  }

  /**
   * The paragraph mark's character style (`w:pPr/w:rPr/w:rStyle`) as a level over what is
   * beneath it, then the mark's direct formatting: the order {@link applyCharacterStyleAndDirect}
   * gives a run. docx4j `applyMarkRPr`, since 17.3.2 (fb2a764f7: until then the mark's
   * `w:rStyle` was copied as an attribute and never resolved, so an empty paragraph whose mark
   * names a 9pt character style was sized at its paragraph style's 12pt).
   */
  private applyMarkRPr(mark: wml.ParaRPr, effective: wml.RPr): void {
    const runStyleId = mark.rStyle?.val;
    if (runStyleId !== undefined) {
      if (this.getLiveStyle(runStyleId) === undefined) {
        this.logMissing(runStyleId);
      } else {
        applyStyleLevel(this.characterLevel(runStyleId), effective, this.documentDefaultRPr);
      }
    }
    applyRPr<wml.RPr>(mark, effective);
  }

  /** Whether the run states any formatting of its own (docx4j's deprecated `hasDirectRPrFormatting`). */
  hasDirectRPrFormatting(rPr: wml.RPr | undefined): boolean {
    return hasDirectFormattingRPr(rPr);
  }

  // ------------------------------------------------------------------ tables

  /**
   * The table style which applies, merged root-first down its `w:basedOn` chain, then the
   * table's own `w:tblPr` over it.
   *
   * Word goes by the style's **name** (measured, docx4j CR-030 probes T1, T2 and T7). A style
   * named "Normal Table" which isn't `w:customStyle` is Word's built-in Normal Table (`w:tblInd` 0; cell margins 108 twips
   * left and right, 0 top and bottom), whatever its own definition says and whether or not it is
   * the document's default: the built-in stands in for it, and the walk up the chain ends there.
   * Every other style applies as written, with nothing beneath it: a chain which reaches no style
   * so named starts from nothing, and the document's default table style, where it is named
   * otherwise, applies as written to a table naming no style. The built-in also stands in for a
   * style which is missing, and where the document has no default table style; but where the package has
   * no built-in Normal Table either, or no styles part, the left and right cell margins are 10 twips and not
   * its 108, as Word's save writes them (docx4j CR-085; CR-039). (Until CR-007 the
   * built-in was decided by the default table style's *id*, as docx4j did until 17.3.1.)
   *
   * A new `Style` each call, with a non-null `w:tblPr`.
   */
  getEffectiveTableStyle(tblPr: wml.CTTblPrBase | undefined): wml.Style {
    const styleId = this.getTableStyleIdOf(tblPr);
    const result = !this.builtInTableNormalUnderlies(styleId) ? emptyTableStyle()
      : this.builtInTableNormal(this.packageHasNoBuiltInNormalTable() ? WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS : WORD_DEFAULT_CELL_MARGIN_TWIPS);
    const chain = this.getTableStyleChain(styleId);
    if (chain !== NO_TABLE_STYLE) applyStyle(deepCopy(chain), result);
    if (tblPr !== undefined) {
      result.tblPr = applyTblPr(tblPr, result.tblPr);
    }
    result.tblPr ??= { TYPE_NAME: 'org_docx4j_wml.CTTblPrBase' };
    return result;
  }

  /**
   * Whether Word's built-in Normal Table underlies a table - the flag
   * {@link getEffectiveTableStyle} decides by: the table's style chain (its own `w:tblStyle`,
   * else the default table style) reaches a style *named* "Normal Table" which isn't custom, or the style is
   * missing, or there is none. Decided by name since CR-007; the method keeps docx4j's name
   * from when it was decided by the default style's id.
   */
  reachesDefaultTableStyle(tblPr: wml.CTTblPrBase | undefined): boolean {
    return this.builtInTableNormalUnderlies(this.getTableStyleIdOf(tblPr));
  }

  private builtInTableNormalUnderlies(styleId: string | undefined): boolean {
    if (styleId === undefined) return true;
    const chain = this.ancestry(styleId);
    return chain.length === 0 || chain.some(PropertyResolver.isBuiltInNormalTable);
  }

  /**
   * Whether Word reads this style as its built-in Normal Table, which stands in for whatever the style states: it is named
   * "Normal Table" and isn't `w:customStyle="1"`. A custom style of that name applies as written, like any other (docx4j's
   * round style-fallbacks, wcs01 to wcs07; its `PropertyResolver.isBuiltInNormalTable`, 17.3.9; CR-039 section 1.1).
   */
  static isBuiltInNormalTable(style: wml.Style | undefined): boolean {
    // Google Docs (Nov 2014) writes table styles without a w:name
    return style?.name?.val === 'Normal Table' && style.customStyle !== true;
  }

  /** Whether the package has no built-in Normal Table, or no styles part. A style added since the last scan is seen. */
  private packageHasNoBuiltInNormalTable(): boolean {
    const list = this.source.styles?.style;
    if (list === undefined) return true;
    if (list.length !== this.scannedStyleCount) this.scanStyles();
    return !this.builtInNormalTableSeen;
  }

  // ------------------------------------------------------------------ the table context (CR-007)

  /**
   * Whether [MS-DOCX]'s `overrideTableStyleFontSizeAndJustification` exception applies to this
   * document: a default paragraph style's 12pt does not override the table style's size, nor its
   * left justification the table style's, for paragraphs in tables. Measured with Word 365
   * (docx4j CR-030 probes T5 and T6): it applies below compatibility mode 15 (a document stating
   * no `compatibilityMode` is mode 12) where the setting is not on, and never in mode 15.
   */
  appliesTableStyleSizeJcException(): boolean {
    return this.tableStyleSizeJcException;
  }

  /**
   * The id of the table style a table resolves to: its own `w:tblStyle`, else the document's
   * `w:default` table style, whatever its name; undefined where the table names none and the
   * document has no default. (Whether that style contributes anything is
   * {@link getTableStyleChain}'s question.)
   */
  getTableStyleIdOf(tblPr: wml.CTTblPrBase | undefined): string | undefined {
    return tblPr?.tblStyle !== undefined ? tblPr.tblStyle.val : this.defaultTableStyleId;
  }

  /**
   * A table style's `w:basedOn` chain merged root-first, conditional formats merged per
   * condition, as it gives the paragraphs of its tables their text formatting. Word goes by the
   * style's *name*: a style named "Normal Table" which isn't custom is Word's built-in, which gives text nothing
   * whatever its own definition says, so the walk up the chain ends below it; every other style
   * applies as written, the default table style included.
   *
   * Cached per id, and shared: read it, do not change it. An empty style for undefined, for a
   * missing style, and for a chain which is "Normal Table" all the way down.
   */
  getTableStyleChain(styleId: string | undefined): wml.Style {
    if (styleId === undefined) return NO_TABLE_STYLE;
    const cached = this.tableStyleChains.get(styleId);
    if (cached !== undefined) return cached;
    const chain = this.ancestry(styleId);
    let start = 0;
    for (let i = chain.length - 1; i >= 0; i--) {
      if (PropertyResolver.isBuiltInNormalTable(chain[i])) {
        start = i + 1;
        break;
      }
    }
    let merged: wml.Style | undefined;
    for (let i = start; i < chain.length; i++) {
      const layer = chain[i]!;
      // docx4j apply(Style, null): an empty layer leaves the destination as it is, null included
      if (isEmptyStyle(layer)) continue;
      merged = applyStyle(layer, merged ?? { TYPE_NAME: 'org_docx4j_wml.Style' });
    }
    const result = merged ?? NO_TABLE_STYLE;
    this.tableStyleChains.set(styleId, result);
    return result;
  }

  /**
   * The context of a table, for the paragraphs in it: build one per table and hold it while
   * walking the table (the resolver keeps none, since it reads the table's content).
   */
  tableContext(tbl: wml.Tbl): TableContext {
    return new TableContext(tbl, this);
  }

  /**
   * The context of a table Word joins from several touching `w:tbl` elements (CR-038 D7), for the content API, which reads
   * such a run as one table: the first part's style and band sizes, the rows indexed and counted across the parts, each
   * under its own part's `w:tblLook`. The text model and docx4j's model keep one context per `w:tbl`.
   */
  tableContextOver(parts: readonly wml.Tbl[]): TableContext {
    return parts.length === 1 ? new TableContext(parts[0]!, this) : new TableContext(parts, this);
  }

  /**
   * The table context of one paragraph, found through its `PARENT` pointers: the nearest
   * enclosing cell, its row and its table, through whatever lies between (`w:sdt`,
   * `w:customXml`, `w:smartTag`). Undefined where the paragraph is in no table, where a story
   * begins before a cell is reached (a text box, a footnote, endnote or comment, a header, a
   * footer, the body), or where the pointers are not there (unmarshalled content, and content
   * the content API inserted, has them: `linkParents`).
   *
   * Each call builds a {@link TableContext}, a walk of the table's rows. That is right for "what
   * formatting does this paragraph have"; code resolving every paragraph of a document walks it
   * with a `TableContextTracker` instead, since calling this for each paragraph of a large table
   * is quadratic.
   */
  cellContextOf(p: wml.P): CellContext | undefined {
    const found = enclosingCellOf(p);
    return found === undefined ? undefined : this.tableContext(found.tbl).forParagraph(found.tr, found.tc, p.pPr);
  }

  /**
   * Whether a paragraph in this context is composed over its table level: where the table style
   * gives it text formatting, or, under [MS-DOCX]'s size exception, where the style formats text
   * anywhere ({@link CellContext.styleFormatsText}). docx4j `composes` (900b6a212, 17.3.2).
   */
  private composes(cellContext: CellContext | undefined): cellContext is CellContext {
    return cellContext !== undefined && (cellContext.formatsText
      || (this.tableStyleSizeJcException && cellContext.styleFormatsText));
  }

  private clearTableCaches(): void {
    this.tableStyleChains.clear();
    this.tableStyleVanish.clear();
    this.composedPPrCache.clear();
    this.composedRPrCache.clear();
  }

  /** The table level's `w:pPr`: the style's own, then its conditional formats'; undefined if none. */
  private tableLevelPPr(ctx: CellContext): wml.PPr | undefined {
    let out = applyPPr(ctx.tableStyle.pPr, undefined);
    for (const pr of ctx.textConditions) out = applyPPr(pr.pPr, out);
    return out;
  }

  /** The table level's `w:rPr`: the style's own, then its conditional formats'; undefined if none. */
  private tableLevelRPr(ctx: CellContext): wml.RPr | undefined {
    let out = applyRPr<wml.RPr>(ctx.tableStyle.rPr, undefined);
    for (const pr of ctx.textConditions) out = applyRPr<wml.RPr>(pr.rPr, out);
    return out;
  }

  /*
   * The composition: document defaults, the table level over them, the paragraph style's chain
   * over that (for the run properties a level of its own, the toggles combined), then the
   * [MS-DOCX] exception. Cached per (paragraph style, table level).
   */
  private composedPPr(styleId: string | undefined, ctx: CellContext): wml.PPr {
    const cached = this.composedPPrCache.get(styleId, ctx.key);
    if (cached !== undefined) return cached;

    const tableLevel = this.tableLevelPPr(ctx);
    const composed = deepCopy(this.documentDefaultPPr);
    if (tableLevel !== undefined) applyPPr(tableLevel, composed);
    this.applyPPrLayer(this.getChainPPr(styleId), composed);
    if (this.tableStyleSizeJcException && tableLevel?.jc !== undefined
      && this.paragraphStyleGivesWay(styleId, false)) {
      composed.jc = deepCopy(tableLevel.jc);
    }
    this.composedPPrCache.set(styleId, ctx.key, composed);
    return composed;
  }

  private composedRPr(styleId: string | undefined, ctx: CellContext): wml.RPr {
    const cached = this.composedRPrCache.get(styleId, ctx.key);
    if (cached !== undefined) return cached;

    const tableOnly = this.tableLevelRPr(ctx);
    const tableLevel = deepCopy(this.documentDefaultRPr);
    if (tableOnly !== undefined) applyRPr<wml.RPr>(tableOnly, tableLevel);
    const paragraphLevel = this.getChainRPr(styleId);
    const composed = deepCopy(tableLevel);
    applyRPr<wml.RPr>(paragraphLevel, composed);
    // the table and the paragraph style are two levels of the hierarchy: the twelve toggles
    // combine across them rather than the paragraph's overriding (17.7.3)
    applyToggles(paragraphLevel, tableLevel, this.documentDefaultRPr, composed);
    // The size the table level gives is its own where the table style states one, else the
    // document defaults' where they state one: Word applies the exception wherever the table
    // style formats text at all, not only where it states a size (docx4j 900b6a212, measured on
    // its table-style-size-trigger probes: in mode 12, with docDefaults 11pt and Normal 12pt, a
    // table style with only a w:pPr, only an rPr colour, or only a firstRow format sets its
    // table's paragraphs at 11pt; with none of these, at Normal's 12pt).  But where neither the
    // table style nor the docDefaults state a size, Normal keeps its 12pt, not the 10pt Word
    // falls back to (docx4j's corpus documents 10244 and 12723).
    const tableStatesSize = tableOnly?.sz !== undefined;
    if (this.tableStyleSizeJcException && ctx.styleFormatsText && tableLevel.sz !== undefined
      && (tableStatesSize || this.docDefaultsStateSize)
      && this.paragraphStyleGivesWay(styleId, true)) {
      composed.sz = deepCopy(tableLevel.sz);
    }
    this.composedRPrCache.set(styleId, ctx.key, composed);
    return composed;
  }

  /**
   * [MS-DOCX]'s exception, for a paragraph in a table whose style formats text (for the size: the
   * style need not state one, since docx4j 17.3.2) or states a justification: the paragraph's
   * style gives way to it if the style is the default paragraph style, or states no size
   * (justification) of its own, and resolves to 12pt (left). A style of the paragraph's own which
   * states one keeps it.
   */
  private paragraphStyleGivesWay(styleId: string | undefined, size: boolean): boolean {
    const isDefault = styleId === undefined || styleId === this.defaultParagraphStyleId;
    const express = this.getLiveStyle(styleId);
    if (!isDefault && express !== undefined) {
      if (size && express.rPr?.sz !== undefined) return false;
      if (!size && express.pPr?.jc !== undefined) return false;
    }
    if (size) {
      // no style at all (no w:pStyle, and no default paragraph style): what the paragraph resolves to is
      // the document defaults (docx4j 77d96dad5)
      const effective = styleId === undefined ? this.documentDefaultRPr : this.effectiveRPrOfStyle(styleId);
      return effective?.sz?.val === 24;
    }
    return this.effectivePPrOfStyle(styleId).jc?.val === 'left';
  }

  /** Word's built-in Normal Table, as a style, with these side margins: what it applies whatever the document's own definition says. */
  private builtInTableNormal(sideMargin: number): wml.Style {
    const style = emptyTableStyle();
    style.styleId = this.defaultTableStyleId ?? 'TableNormal';
    style.name = { TYPE_NAME: 'org_docx4j_wml.Style.Name', val: 'Normal Table' };
    const tblPr = style.tblPr!;
    tblPr.tblInd = twips(0);
    tblPr.tblCellMar = {
      TYPE_NAME: 'org_docx4j_wml.CTTblCellMar',
      top: twips(0),
      left: twips(sideMargin),
      bottom: twips(0),
      right: twips(sideMargin),
    };
    return style;
  }

  // ------------------------------------------------------------------ headings and known styles

  /**
   * The level of a heading style from its **id** ("Heading2" -> 2), or -1. docx4j keeps this
   * because callers pass a style id; {@link headingLevelByName} is the rule Word applies, and
   * is what resolution uses.
   */
  getLvlFromHeadingStyle(styleId: string): number {
    if (!styleId.startsWith(HEADING_STYLE)) return -1;
    const rest = styleId.slice(HEADING_STYLE.length).trim();
    if (!/^\d+$/.test(rest)) return -1;
    return Number(rest);
  }

  /**
   * Make a style available for use in the document, adding it to the styles part - and,
   * recursively, whatever it is `w:basedOn` and whatever it is linked to. Given a style id,
   * the style must be one this package knows (there is no KnownStyles.xml here yet; a style id
   * that is not already live and not supplied as an object returns false).
   */
  activateStyle(style: wml.Style | string): boolean {
    if (typeof style !== 'string' && this.stylesArePrivate()) {
      throw new Docx4JException('activateStyle writes into the styles part: await styleDefinitionsPart.getContents() and refresh() the resolver first');
    }
    if (typeof style === 'string') {
      if (this.getLiveStyle(style) !== undefined) return true;
      log.warn(`Unknown style: ${style}`);
      return false;
    }
    return this.activate(style, true);
  }

  private activate(style: wml.Style, replace: boolean): boolean {
    if (style.styleId === undefined) return false;
    const styles = this.source.styles;
    if (styles === undefined) return false;
    const list = (styles.style ??= []);
    const existing = this.getLiveStyle(style.styleId);
    if (existing !== undefined) {
      if (!replace) return false;
      const index = list.indexOf(existing);
      if (index >= 0) list.splice(index, 1);
    }
    list.push(style);
    this.liveStyles.set(style.styleId, style);
    this.scannedStyleCount = list.length;
    // resolution of this style (and of anything based on it) has to be recomputed
    this.chainPPrCache.clear();
    this.chainRPrCache.clear();
    this.characterLevelCache.clear();
    this.effectivePPrByStyle.clear();
    this.effectiveRPrByStyle.clear();
    this.clearTableCaches();

    let ok = true;
    const basedOn = style.basedOn?.val;
    if (basedOn !== undefined) ok = this.activateStyle(basedOn);
    const link = style.link?.val;
    if (link !== undefined) ok = this.activateStyle(link) && ok;
    return ok;
  }
}

function twips(w: number): wml.TblWidth {
  return { TYPE_NAME: 'org_docx4j_wml.TblWidth', type: 'dxa', w };
}

function emptyTableStyle(): wml.Style {
  return {
    TYPE_NAME: 'org_docx4j_wml.Style',
    type: 'table',
    tblPr: { TYPE_NAME: 'org_docx4j_wml.CTTblPrBase' },
  };
}
