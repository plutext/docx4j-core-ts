// The document defaults in effect: docx4j `org.docx4j.model.styles.DocumentDefaults` (its CR-085; CR-039 here).
//
// What `w:docDefaults` states, and Word's own defaults where the package states none. This is the one place that rule
// lives: `PropertyResolver` and `MainDocumentPart.fontsInUse()` read the defaults through it.
//
// The rule, measured by docx4j on Word 365 for Windows and for Mac (its rounds word-defaults, word-defaults-modes and
// word-defaults-2), works per element:
//
// - an **absent** `w:rPrDefault` takes Word's run defaults: the minor theme fonts, `w:kern` 2, 12 pt, no `w:lang`;
// - an **absent** `w:pPrDefault` takes Word's paragraph defaults: 8 pt after, line 278 auto;
// - no styles part, an empty `w:styles`, one with no `w:docDefaults` and an empty `<w:docDefaults/>` all leave both
//   absent;
// - an element that is **present** is taken as it stands, whatever it holds. `<w:rPrDefault/>`, `<w:pPrDefault/>` (which
//   Word itself writes), an empty `w:rPr` or `w:pPr` and one stating only `w:lang` state no size, font or spacing, and
//   the readers then keep the standard's defaults: 10 pt, Times New Roman, single spacing with nothing after.
//
// With no theme part the minor theme font is the 2023 Office theme's, Aptos (`RunFontSelector.themeFont`,
// `pkg.fonts.defaultTheme`), for Word's defaults as for stated ones.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { deepCopy } from '@docx4j/generated-objects-ts';

const hps = (val: number): wml.HpsMeasure => ({ TYPE_NAME: 'org_docx4j_wml.HpsMeasure', val });

/** The document defaults in effect. A snapshot: what it hands out are copies, so nothing a caller does reaches the styles part. */
export class DocumentDefaults {
  /** Word's default `w:sz` and `w:szCs`, in half-points (12 pt). */
  static readonly WORD_SZ = 24;
  /** Word's default `w:kern`. */
  static readonly WORD_KERN = 2;
  /** Word's default `w:spacing/@w:after`, in twips (8 pt). */
  static readonly WORD_SPACING_AFTER = 160;
  /** Word's default `w:spacing/@w:line`, with `w:lineRule` auto (278/240, about 1.16). */
  static readonly WORD_SPACING_LINE = 278;

  private constructor(
    private readonly run: wml.RPr | undefined,
    private readonly paragraph: wml.PPr | undefined,
  ) {}

  /** The defaults of a styles part's contents, or of a `w:docDefaults`; undefined where the package has neither. */
  static of(source: wml.Styles | wml.DocDefaults | undefined): DocumentDefaults {
    const docDefaults = source === undefined || source === null ? undefined
      : 'rPrDefault' in source || 'pPrDefault' in source ? source as wml.DocDefaults : (source as wml.Styles).docDefaults;
    const rPrDefault = docDefaults?.rPrDefault ?? undefined;
    const pPrDefault = docDefaults?.pPrDefault ?? undefined;
    return new DocumentDefaults(
      // present with no child is an empty w:rPr or w:pPr
      rPrDefault === undefined ? undefined : rPrDefault.rPr === undefined ? { TYPE_NAME: 'org_docx4j_wml.RPr' } : deepCopy(rPrDefault.rPr),
      pPrDefault === undefined ? undefined : pPrDefault.pPr === undefined ? { TYPE_NAME: 'org_docx4j_wml.PPr' } : deepCopy(pPrDefault.pPr),
    );
  }

  /** Whether the package has a `w:rPrDefault`, whatever it holds. Where it has none, {@link rPr} gives Word's run defaults. */
  get statesRunDefaults(): boolean {
    return this.run !== undefined;
  }

  /** Whether the package has a `w:pPrDefault`, whatever it holds. Where it has none, {@link pPr} gives Word's paragraph defaults. */
  get statesParagraphDefaults(): boolean {
    return this.paragraph !== undefined;
  }

  /**
   * The default run properties: the `w:rPrDefault`'s as stated, or Word's where the element is absent. Nothing is made
   * explicit here: a stated `w:rPr` with no size has none. A new object each call.
   */
  rPr(): wml.RPr {
    return this.run === undefined ? DocumentDefaults.wordRunDefaults() : deepCopy(this.run);
  }

  /** The default paragraph properties: the `w:pPrDefault`'s as stated, or Word's where the element is absent. A new object each call. */
  pPr(): wml.PPr {
    return this.paragraph === undefined ? DocumentDefaults.wordParagraphDefaults() : deepCopy(this.paragraph);
  }

  /**
   * Word 365's run defaults, as its save writes them for a package that states none, without the installation's `w:lang`
   * (CR-039 D4) and `w14:ligatures` (the control stating these without it is drawn the same). A new object each call.
   */
  static wordRunDefaults(): wml.RPr {
    return {
      TYPE_NAME: 'org_docx4j_wml.RPr',
      rFonts: {
        TYPE_NAME: 'org_docx4j_wml.RFonts',
        asciiTheme: 'minorHAnsi', hAnsiTheme: 'minorHAnsi', eastAsiaTheme: 'minorEastAsia', cstheme: 'minorBidi',
      },
      kern: hps(DocumentDefaults.WORD_KERN),
      sz: hps(DocumentDefaults.WORD_SZ),
      szCs: hps(DocumentDefaults.WORD_SZ),
    };
  }

  /** Word 365's paragraph defaults: 8 pt after, lines at 278/240 of single. A new object each call. */
  static wordParagraphDefaults(): wml.PPr {
    return {
      TYPE_NAME: 'org_docx4j_wml.PPr',
      spacing: {
        TYPE_NAME: 'org_docx4j_wml.PPrBase.Spacing',
        after: DocumentDefaults.WORD_SPACING_AFTER, line: DocumentDefaults.WORD_SPACING_LINE, lineRule: 'auto',
      },
    };
  }
}

/** The ids of a styles part's default styles. */
export interface DefaultStyleIds {
  paragraph?: string;
  character?: string;
  table?: string;
}

/**
 * The default style of each type: the first marked `w:default="1"`. Where no paragraph style is marked, Word's default is
 * the paragraph style **named** "Normal", whatever its id, unless it is `w:customStyle="1"`; else there is none (docx4j's
 * round normal-default, its CR-085 phase 1b). A style whose id is Normal and whose name is another isn't it. docx4j
 * `StyleDefinitionsPart.defaultParagraphStyleOf`; not its two names from old OpenOffice conversions, "Default" and the id
 * `style0`, which nobody has measured.
 */
export function defaultStyleIdsOf(styles: wml.Styles | undefined): DefaultStyleIds {
  const ids: DefaultStyleIds = {};
  let named: string | undefined;
  for (const style of styles?.style ?? []) {
    if (style.styleId === undefined) continue;
    if (style._default === true) {
      if (style.type === 'paragraph') ids.paragraph ??= style.styleId;
      else if (style.type === 'character') ids.character ??= style.styleId;
      else if (style.type === 'table') ids.table ??= style.styleId;
    } else if (style.type === 'paragraph' && style.customStyle !== true && style.name?.val === 'Normal') {
      named ??= style.styleId;
    }
  }
  ids.paragraph ??= named;
  if (ids.paragraph === undefined) delete ids.paragraph;
  return ids;
}
