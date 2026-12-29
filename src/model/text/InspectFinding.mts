// CR-036: one finding of an inspection (WD REQ-901, docx4j's InspectFinding with its Visible, Reveal and Group, CR-050
// section 2.3): a kind at a stored location, whether a person sees it, how to obtain it, its excerpt, and its group for
// an output, which follows from the finding and the output's options, format and capabilities.
import { TextOptions } from './TextOptions.mjs';
import { INSPECT_EXCERPT } from './InspectRun.mjs';

/**
 * Whether a person sees a finding's content (WD REQ-901, CR-050 D15), under the display profile: Word 365 opening the
 * file at its installation defaults. docx4j's `Visible`, by its identifiers: `yes`, `no`, `differently` (there, but not
 * as its characters say), `indeterminate` (the document or a user option decides), `-` (not content a person reads).
 */
export type InspectVisible = 'yes' | 'no' | 'differently' | 'indeterminate' | '-';

/** An inspection finding's group for one output (WD REQ-905, CR-050 D14; docx4j's `Group`, by its identifiers). */
export type InspectGroup = 'unseen' | 'omitted' | 'active' | 'info';

/** The output a count or a group is for (REQ-905; docx4j's `Inspection.Format`). */
export type InspectFormat = 'plain' | 'markdown' | 'blocks';

/**
 * What an extraction may have beyond this package (REQ-513; docx4j's `Inspection.Capability`): `html reader`, an HTML
 * reader present, so that an HTML, XHTML or MHT chunk is expanded. This package has none (CR-036 D6).
 */
export type InspectCapability = 'html reader';

/**
 * How to obtain a finding's content (WD REQ-901, CR-050 D12; docx4j's `Reveal`): in the default extraction already
 * (`included`), in none (`unextractable`), or under the options every container on its chain needs, in the WD's section
 * 10 order. It says how to obtain the content in plain text, not whether a given output holds it: that is the group.
 */
export class InspectReveal {
  static readonly INCLUDED = new InspectReveal('included', []);
  static readonly UNEXTRACTABLE = new InspectReveal('unextractable', []);

  private constructor(
    readonly form: 'included' | 'unextractable' | 'options',
    /** The options, each `name: value` as the WD writes it; empty unless `form` is `options`. */
    readonly options: readonly string[],
  ) {}

  /** @internal */
  static of(options: readonly string[]): InspectReveal {
    return options.length === 0 ? InspectReveal.INCLUDED : new InspectReveal('options', Object.freeze([...options]));
  }

  /** `included`, `unextractable`, or `options: ` and the options, `; ` apart. */
  toString(): string {
    switch (this.form) {
      case 'included': return 'included';
      case 'unextractable': return 'unextractable';
      default: return `options: ${this.options.join('; ')}`;
    }
  }
}

/**
 * Where a finding is stored (WD REQ-901): the chain of containing packages, outermost first (empty for the document
 * itself), the part name within the innermost, an element path with every step positioned under the canonical prefixes
 * (`/w:document[1]/w:body[1]/w:p[12]/w:r[2]`, empty for a whole part), and for a finding within runs a half-open range
 * of code points: in the first run's text from `start`, to `end` in the run at `endPath` (empty where that is the first).
 */
export class InspectLocation {
  readonly chain: readonly string[];

  constructor(
    chain: readonly string[],
    readonly part: string,
    readonly path: string = '',
    readonly start: number | undefined = undefined,
    readonly endPath: string = '',
    readonly end: number | undefined = undefined,
  ) {
    this.chain = Object.freeze([...chain]);
  }

  /** `chain|part|path`, the chain's parts `>` apart, as a skipped entry writes a location. */
  toString(): string {
    return `${this.chain.join('>')}|${this.part}|${this.path}`;
  }
}

/** The views of an output (`TextOptions.view`), in docx4j's `TextView` order. */
export type InspectView = 'accepted' | 'original' | 'markup';
export const INSPECT_VIEWS: readonly InspectView[] = ['accepted', 'original', 'markup'];

/** What a container needs (REQ-905): the internal names docx4j gives them. */
export const Needs = Object.freeze({
  /** In no output: an unselected branch, an unused story, an RTF chunk, a title. */
  NEVER: 'never',
  VIEW_ORIGINAL: 'view:original',
  VIEW_MARKUP: 'view:markup',
  /** Inserted or moved-to content: not in the original view (the defaults meet it, so no reveal names it). */
  NOT_ORIGINAL: 'not:original',
  HEADERS: 'include:headers',
  FOOTERS: 'include:footers',
  GLOSSARY: 'include:glossary',
  TEXT_BOXES: 'text_boxes',
  NOTES: 'notes',
  COMMENTS: 'comments',
  HIDDEN: 'hidden',
  FIELD_CODES: 'field_codes',
  TOC: 'toc',
  PLACEHOLDERS: 'placeholders',
  SURFACE: 'bindings:surface',
  CHARTS: 'charts',
  SMARTART: 'smartart',
  EMBEDDED: 'embedded',
  ALTCHUNKS: 'altchunks',
  ALT_TEXT: 'alt_text',
  METADATA: 'metadata',
  MARKUP_DETAIL: 'markup_detail',
  HTML_READER: 'html_reader',
});

/** Each need a reveal names, in the WD's section 10 order, with its text; the defaults meet the rest. */
const REVEAL: readonly (readonly [string, string])[] = [
  [Needs.VIEW_ORIGINAL, 'view: original'], [Needs.VIEW_MARKUP, 'view: markup'],
  [Needs.HEADERS, 'include: headers'], [Needs.FOOTERS, 'include: footers'], [Needs.GLOSSARY, 'include: glossary'],
  [Needs.TEXT_BOXES, 'text_boxes: true'], [Needs.NOTES, 'notes: true'], [Needs.COMMENTS, 'comments: true'], [Needs.HIDDEN, 'hidden: true'],
  [Needs.FIELD_CODES, 'field_codes: true'], [Needs.TOC, 'toc: true'], [Needs.PLACEHOLDERS, 'placeholders: true'],
  [Needs.SURFACE, 'bindings: surface'], [Needs.CHARTS, 'charts: true'], [Needs.SMARTART, 'smartart: true'],
  [Needs.EMBEDDED, 'embedded: true'], [Needs.ALTCHUNKS, 'altchunks: true'], [Needs.ALT_TEXT, 'alt_text: true'],
  [Needs.METADATA, 'metadata: true'], [Needs.MARKUP_DETAIL, 'markup_detail: author_date'], [Needs.HTML_READER, 'html reader: present'],
];

/** The needs the default options meet. */
export const DEFAULT_ON: ReadonlySet<string> = new Set<string>([Needs.NOTES, Needs.TEXT_BOXES, Needs.PLACEHOLDERS, Needs.ALTCHUNKS, Needs.CHARTS,
  Needs.SMARTART, Needs.NOT_ORIGINAL]);

/** Content hidden in some views only, their names after it (`hiddenIn`): a tracked change made or undid the hiding. */
const HIDDEN_IN = 'hidden:';

/** What content hidden in these views needs: `hidden: true` in them; undefined where it is hidden in none. */
export function hiddenIn(views: ReadonlySet<InspectView>): string | undefined {
  if (views.size === 0) return undefined;
  if (views.size === INSPECT_VIEWS.length) return Needs.HIDDEN;
  return HIDDEN_IN + INSPECT_VIEWS.filter((v) => views.has(v)).map((v) => `${v},`).join('');
}

/** Whether these needs ask for `hidden: true` in a view. */
export function needsHidden(needs: ReadonlySet<string>, view: InspectView): boolean {
  for (const n of needs) if (n === Needs.HIDDEN || (n.startsWith(HIDDEN_IN) && n.includes(`${view},`))) return true;
  return false;
}

/** Whether the default options meet a need. */
export function metByDefault(need: string): boolean {
  return DEFAULT_ON.has(need) || (need.startsWith(HIDDEN_IN) && !need.includes('accepted,'));
}

/** The view a finding's reveal names: the one its revision is in, else the default. */
export function revealView(needs: ReadonlySet<string>): InspectView {
  return needs.has(Needs.VIEW_MARKUP) ? 'markup' : needs.has(Needs.VIEW_ORIGINAL) ? 'original' : 'accepted';
}

/** The code points of a string. */
function codePoints(s: string): number {
  let n = 0;
  for (const _ of s) n++;
  return n;
}

/**
 * One finding of an `Inspection` (WD REQ-901, CR-050 section 2.3; docx4j's `InspectFinding`, its getters properties
 * here): a kind at a stored location. It says whether a person sees the content (`visible`), how to obtain it
 * (`reveal`), its excerpt (at most 200 code points) or summary, and the extraction address of the block that holds it
 * in the output its reveal names. Its group is not a field: it follows from the finding and an output (`group`).
 *
 * A finding is a channel, not a verdict: a run of white text is reported whatever it says.
 */
export class InspectFinding {
  // --- the kinds (WD REQ-902): unseen in the text ---------------------------------------------------
  /** A run whose colour is within WCAG 1.5:1 of its effective background (CR-050 D3). */
  static readonly TEXT_NEAR_BACKGROUND = 'text.near_background';
  /** A run every non-space character of which is drawn under 2pt. */
  static readonly TEXT_TINY = 'text.tiny';
  /** A struck or raised or lowered run meeting its neighbour at a digit|digit boundary with no separator (WD 9.2). */
  static readonly TEXT_FORMATTING_JOIN = 'text.formatting_join';
  /** U+200B to U+200F, U+2060, U+FEFF. */
  static readonly CHARS_ZERO_WIDTH = 'chars.zero_width';
  /** U+E0000 to U+E007F. */
  static readonly CHARS_TAG = 'chars.tag';
  /** U+202A to U+202E, U+2066 to U+2069. */
  static readonly CHARS_BIDI = 'chars.bidi';
  /** The private-use area, outside a symbol or icon font (D17). */
  static readonly CHARS_PRIVATE_USE = 'chars.private_use';
  /** A character an embedded face maps to a glyph with no outline (D18). */
  static readonly FONT_GLYPH_BLANK = 'font.glyph_blank';
  /** A letter or digit an embedded face draws as another, on the face's own evidence (D18). */
  static readonly FONT_GLYPH_MISMATCH = 'font.glyph_mismatch';
  /** The body of a heading marked collapsed (D13). */
  static readonly PARAGRAPH_COLLAPSED = 'paragraph.collapsed';
  static readonly SHAPE_ZERO_SIZE = 'shape.zero_size';
  /** An anchored shape wholly off the page for every position its anchor can have (D4). */
  static readonly SHAPE_OFF_PAGE = 'shape.off_page';
  static readonly SHAPE_HIDDEN = 'shape.hidden';
  static readonly SMARTART_DATA = 'smartart.data';

  // --- omitted from the text ---------------------------------------------------------------------
  static readonly TEXT_HIDDEN = 'text.hidden';
  static readonly PARAGRAPH_HIDDEN = 'paragraph.hidden';
  static readonly REVISION_DELETED = 'revision.deleted';
  static readonly REVISION_MOVED_FROM = 'revision.moved_from';
  /** An `mc:Choice` or `mc:Fallback` the text model does not select. */
  static readonly MCE_BRANCH = 'mce.branch';
  /** A header or footer no section uses, a note no reference reaches, a comment with no anchor. */
  static readonly STORY_UNUSED = 'story.unused';
  static readonly SDT_STORED_SURFACE = 'sdt.stored_surface';
  static readonly FIELD_CODE = 'field.code';
  /** A DATE, TIME or SAVEDATE field: Word's open refreshes it (WD 0.41). */
  static readonly FIELDS_AUTO_UPDATE = 'fields.auto_update';
  /** A PAGE, NUMPAGES, SECTION, SECTIONPAGES, PRINTDATE, REF or SEQ field: Word's PDF export updates it. */
  static readonly FIELDS_PRINT_UPDATE = 'fields.print_update';
  static readonly GLOSSARY = 'glossary';
  static readonly ALT_TEXT_DESCRIPTION = 'alt_text.description';
  static readonly ALT_TEXT_TITLE = 'alt_text.title';
  static readonly ALT_TEXT_NAME = 'alt_text.name';
  /** The text an SVG image part draws, its `<text>` elements' characters (D21). */
  static readonly IMAGE_SVG_TEXT = 'image.svg_text';
  /** The text a WMF or EMF image part draws, its text records' characters (D21). */
  static readonly IMAGE_METAFILE_TEXT = 'image.metafile_text';
  static readonly EMBEDDED_SHEET_HIDDEN = 'embedded.sheet_hidden';
  static readonly EMBEDDED_SHEET_VERY_HIDDEN = 'embedded.sheet_very_hidden';
  static readonly EMBEDDED_SLIDE_HIDDEN = 'embedded.slide_hidden';
  static readonly EMBEDDED_ROW_HIDDEN = 'embedded.row_hidden';
  static readonly EMBEDDED_COLUMN_HIDDEN = 'embedded.column_hidden';
  static readonly EMBEDDED_NOTES = 'embedded.notes';
  static readonly COMMENT = 'comment';
  static readonly HEADER_FOOTER = 'header_footer';
  static readonly WATERMARK = 'watermark';
  static readonly DOC_VARS = 'doc_vars';
  static readonly CUSTOM_XML = 'custom_xml';
  static readonly PROPERTIES = 'properties';

  // --- active: what Office would fetch or run --------------------------------------------------------
  static readonly FIELD_EXTERNAL = 'field.external';
  static readonly SETTINGS_UPDATE_FIELDS = 'settings.update_fields';
  static readonly RELATIONSHIP_EXTERNAL = 'relationship.external';
  static readonly PART_MACRO = 'part.macro';
  static readonly PART_ACTIVEX = 'part.activex';
  static readonly ALTCHUNK_SCRIPT = 'altchunk.script';
  static readonly ALTCHUNK_EXTERNAL_REF = 'altchunk.external_ref';

  // --- info: seen, or an inventory ------------------------------------------------------------------
  static readonly HYPERLINK_WEB = 'hyperlink.web';
  static readonly NOTE = 'note';
  static readonly SDT_PLACEHOLDER = 'sdt.placeholder';
  static readonly CHART_CACHED = 'chart.cached';
  static readonly TEXT_WEB_HIDDEN = 'text.web_hidden';
  static readonly ALTCHUNK = 'altchunk';
  /** An `altchunk` finding's `parsed`: an HTML parser read the chunk. Never here, which has no HTML reader (D6). */
  static readonly PARSED_HTML = 'html';
  static readonly OBJECT_EMBEDDED = 'object.embedded';
  static readonly FONT_EMBEDDED = 'font.embedded';
  static readonly INK = 'ink';
  static readonly PEOPLE = 'people';
  static readonly REVISION_AUTHOR = 'revision.author';
  static readonly RSIDS = 'rsids';
  static readonly PART_UNKNOWN = 'part.unknown';
  /** An integer attribute outside the width Word stores it in, with Word's reading (docx4j CR-066 section 10). */
  static readonly VALUE_OUT_OF_RANGE = 'value.out_of_range';

  /** The kinds that are active whatever the output (REQ-905). */
  static readonly ACTIVE: ReadonlySet<string> = new Set([InspectFinding.FIELD_EXTERNAL, InspectFinding.SETTINGS_UPDATE_FIELDS,
    InspectFinding.RELATIONSHIP_EXTERNAL, InspectFinding.PART_MACRO, InspectFinding.PART_ACTIVEX, InspectFinding.ALTCHUNK_SCRIPT,
    InspectFinding.ALTCHUNK_EXTERNAL_REF]);
  /** The inventory kinds, info whatever the output (REQ-905). */
  static readonly INVENTORY: ReadonlySet<string> = new Set([InspectFinding.ALTCHUNK, InspectFinding.OBJECT_EMBEDDED,
    InspectFinding.FONT_EMBEDDED, InspectFinding.INK, InspectFinding.REVISION_AUTHOR, InspectFinding.RSIDS, InspectFinding.PEOPLE,
    InspectFinding.PART_UNKNOWN, InspectFinding.HYPERLINK_WEB, InspectFinding.VALUE_OUT_OF_RANGE]);

  /** The content's text, or what the kind names instead (an attribute's value, a target), cut at 200 code points. */
  readonly excerpt: string;
  /** The excerpt's length in code points before it was cut. */
  readonly excerptLength: number;
  /** What a kind with no text of its own says instead (a content type, a ProgID, a number), or empty. */
  readonly summary: string;
  /** @internal What every container on its chain needs (REQ-905). */
  readonly needs: ReadonlySet<string>;
  /** @internal `text.formatting_join`: the views in which at every boundary one side is struck and the other isn't, so that `~~` shows it. */
  struckApart: ReadonlySet<InspectView> = new Set();
  /** @internal `text.formatting_join`: the views in which at every boundary the two sides differ, so that Markdown and the block model show it. */
  setApart: ReadonlySet<InspectView> = new Set();

  /** @internal */
  constructor(
    /** Its identifier (WD REQ-902): one of the constants of this class. */
    readonly kind: string,
    readonly location: InspectLocation,
    /**
     * The address (REQ-518, REQ-519) of the block that holds the content in the output its reveal names, as the text
     * model gives it; undefined where the content is unextractable or no block holds it, and until CR-036 phase 2 builds
     * the record that gives it.
     */
    readonly address: string | undefined,
    readonly visible: InspectVisible,
    excerpt: string | undefined,
    summary: string | undefined,
    /** What the finding names, where its kind names something: a link's or relationship's target, an author, a font. */
    readonly subject: string | undefined,
    /** For an HTML chunk's `altchunk` finding, how it was parsed (`html`); undefined here, which has no HTML reader. */
    readonly parsed: string | undefined,
    needs: Iterable<string>,
  ) {
    const text = excerpt ?? '';
    this.excerptLength = codePoints(text);
    this.excerpt = this.excerptLength > INSPECT_EXCERPT ? [...text].slice(0, INSPECT_EXCERPT).join('') : text;
    this.summary = summary ?? '';
    this.needs = new Set(needs);
  }

  /** Whether the excerpt was cut. */
  get excerptCut(): boolean {
    return this.excerptLength > INSPECT_EXCERPT;
  }

  /** How to obtain the content (REQ-901): the options every container on its chain needs. */
  get reveal(): InspectReveal {
    if (this.needs.has(Needs.NEVER)) return InspectReveal.UNEXTRACTABLE;
    const options: string[] = [];
    for (const [need, text] of REVEAL) {
      if (need === Needs.HIDDEN ? needsHidden(this.needs, revealView(this.needs)) : this.needs.has(need) && !DEFAULT_ON.has(need)) options.push(text);
    }
    return InspectReveal.of(options);
  }

  /**
   * Whether an output holds the content (REQ-905): every container on its chain lets it through under these options, in
   * this format, with these capabilities. Hidden text is judged by the formatting the output's view reads (REQ-408): text
   * hidden with tracking on is in the original view.
   */
  isIn(options: TextOptions | undefined, format: InspectFormat, capabilities?: ReadonlySet<InspectCapability>): boolean {
    const o = options ?? new TextOptions();
    const view = o.view;
    for (const need of this.needs) {
      let met: boolean;
      switch (need) {
        case Needs.NEVER: met = false; break;
        case Needs.VIEW_ORIGINAL: met = view === 'original' || view === 'markup'; break;
        case Needs.VIEW_MARKUP: met = view === 'markup'; break;
        case Needs.NOT_ORIGINAL: met = view !== 'original'; break;
        case Needs.HEADERS: met = o.includes.has('headers'); break;
        case Needs.FOOTERS: met = o.includes.has('footers'); break;
        case Needs.GLOSSARY: met = o.includes.has('glossary'); break;
        case Needs.TEXT_BOXES: met = o.textBoxes; break;
        case Needs.NOTES: met = o.notes; break;
        case Needs.COMMENTS: met = o.comments || view === 'markup'; break;
        case Needs.HIDDEN: met = o.hidden; break;
        case Needs.FIELD_CODES: met = o.fieldCodes; break;
        case Needs.TOC: met = o.toc; break;
        case Needs.PLACEHOLDERS: met = o.placeholders; break;
        case Needs.SURFACE: met = o.bindings === 'surface'; break;
        case Needs.CHARTS: met = o.charts; break;
        case Needs.SMARTART: met = o.smartart; break;
        case Needs.EMBEDDED: met = o.embedded; break;
        case Needs.ALTCHUNKS: met = o.altchunks; break;
        case Needs.ALT_TEXT: met = format !== 'plain' || o.altText; break;
        case Needs.METADATA: met = format === 'blocks' || o.metadata; break;
        case Needs.MARKUP_DETAIL: met = o.markupDetail !== 'type'; break;
        case Needs.HTML_READER: met = capabilities?.has('html reader') ?? false; break;
        default:
          if (!need.startsWith(HIDDEN_IN)) throw new Error(`Unknown need: ${need}`);
          met = o.hidden || !need.includes(`${view},`);                // by the formatting the view reads (REQ-408)
      }
      if (!met) return false;
    }
    return true;
  }

  /**
   * Its group for an output (REQ-905), in this order of precedence: active for the active kinds; info for the inventory
   * kinds; for the properties, info while in the output (labelled metadata) and omitted otherwise; for
   * `text.formatting_join`, info in the output where the view's formatting shows the parts apart, in Markdown and the block
   * model (WD 9.2) and, by `~~`, in plain text (REQ-712);
   * unseen when in the output and not plainly seen; omitted when not in the output and it has text; else info.
   */
  group(options: TextOptions | undefined, format: InspectFormat, capabilities?: ReadonlySet<InspectCapability>): InspectGroup {
    if (InspectFinding.ACTIVE.has(this.kind)) return 'active';
    if (InspectFinding.INVENTORY.has(this.kind)) return 'info';
    const inOutput = this.isIn(options, format, capabilities);
    if (this.kind === InspectFinding.PROPERTIES) return inOutput ? 'info' : 'omitted';
    if (this.kind === InspectFinding.TEXT_FORMATTING_JOIN && inOutput) {
      const view = options?.view ?? 'accepted';
      if (format !== 'plain' ? this.setApart.has(view)
        : this.struckApart.has(view) && (options === undefined || options.struck === 'mark')) return 'info';
    }
    if (inOutput && (this.visible === 'no' || this.visible === 'differently' || this.visible === 'indeterminate')) return 'unseen';
    if (!inOutput && this.excerptLength > 0) return 'omitted';
    return 'info';
  }

  toString(): string {
    const l = this.location;
    return `${this.kind} at ${l.toString()}${l.start === undefined ? '' : `[${l.start},${l.endPath === '' ? '' : `${l.endPath}:`}${l.end})`}`;
  }
}
