// CR-002 section 69: Office JS's `Word.Section`, over the document's `w:sectPr`s, and `getHeader` and `getFooter`.
//
// Views like the rest of the content API. Reading a header is asynchronous here, since its part has to be unmarshalled,
// where Office JS's `getHeader` gives its `Body` at once: so `await pkg.getSections()` reads them all, and what a
// `Section` gives after that is synchronous, as Office JS code expects. `Word.run` does it before the callback.
//
// What each member does was measured in Word 365, the round core-ts-headers (section 69.5): the rules are Word's but
// where a comment says otherwise.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type { Body } from './Body.mjs';
import type { Paragraph } from './Paragraph.mjs';
import { InvalidArgument, ItemNotFound } from './generalException.mjs';
import { nullObject } from './List.mjs';

/** Office JS `Word.HeaderFooterType`: the header of every page, of a section's first, or of the even ones. */
export type HeaderFooterType = 'Primary' | 'FirstPage' | 'EvenPages';

/** What a `Section` asks of its package (`packages/sections.mts`), which finds and makes the parts. */
export interface SectionHost {
  /** The main document's body, whole. */
  readonly body: Body;
  /** Every section's `w:sectPr` in document order; the last is the body's own, undefined where the body has none. */
  readonly sectPrs: readonly (wml.SectPr | undefined)[];
  /** The body's own `w:sectPr`, made where it has none. */
  lastSectPr(): wml.SectPr;
  /** The header or footer a section shows: its own, else the nearest earlier section's, else one made in the first. */
  headerFooter(kind: 'header' | 'footer', index: number, type: wml.HdrFtrRef): Body;
  /** Whether a section after the first has no header or footer of its own. */
  isLinked(kind: 'header' | 'footer', index: number, type: wml.HdrFtrRef): boolean;
  /** Gives a linked section a copy of the header or footer it shows. */
  unlink(kind: 'header' | 'footer', index: number, type: wml.HdrFtrRef): void;
  /** `w:evenAndOddHeaders` in the settings part. */
  oddAndEvenPages: boolean;
}

/** `Word.HeaderFooterType` as `w:headerReference`'s `w:type`. */
const REFERENCE_TYPES: Readonly<Record<string, wml.HdrFtrRef>> = { primary: 'default', firstpage: 'first', evenpages: 'even' };

/** Word takes the type in any case, and '' or null as Primary; anything else is refused (`Default`, `First`: h16). */
function referenceType(type: string | null | undefined): wml.HdrFtrRef {
  const found = REFERENCE_TYPES[(type || 'Primary').toLowerCase()];
  if (found === undefined) throw new InvalidArgument(`${String(type)} is not a header or footer type: Primary, FirstPage or EvenPages`);
  return found;
}

/**
 * A subset of Office JS `Word.Section`: a view over one `w:sectPr`. From `await pkg.getSections()`, or `document.sections`
 * in `Word.run`.
 */
export class Section {
  constructor(
    private readonly host: SectionHost,
    /** The section's `w:sectPr`; undefined for the last section of a body that has none, until something is written to it. */
    private own: wml.SectPr | undefined,
  ) {}

  /** The section's `w:sectPr`, undefined where the body states none (extension: docx4j's tree beneath the view). */
  get sectPr(): wml.SectPr | undefined {
    return (this.own ??= this.host.sectPrs[this.host.sectPrs.length - 1]);
  }

  /** Where the section comes in the document now, 0 for the first. */
  private get index(): number {
    const index = this.host.sectPrs.indexOf(this.sectPr);
    if (index < 0) throw new ItemNotFound('This section is no longer in the document');
    return index;
  }

  /**
   * The section's header, as a `Body` to read and write. `type` is `Primary` (every page), `FirstPage` or `EvenPages`.
   *
   * A section with none of its own shows the one before it, so that is what this gives, and **a write to it changes the
   * header of every section showing it**, as in Word. {@link isHeaderLinked} says whether it is that, and
   * {@link unlinkHeader} gives the section its own first. Where no section up to this one has any, one is made in the
   * document's first section, holding an empty paragraph in Word's `Header` style, and it is what every later section
   * then shows. One made and never written to isn't saved: asking for a header leaves the document as it was (Word
   * saves it, and the first section's five others with it).
   *
   * A `FirstPage` or `EvenPages` header is given, and written, whether or not the document shows it: Word doesn't turn
   * the setting on, and nor does this. {@link PageSetup} has the two settings.
   */
  getHeader(type?: HeaderFooterType): Body {
    return this.host.headerFooter('header', this.index, referenceType(type));
  }

  /** The section's footer, as {@link getHeader} gives its header; one made is in Word's `Footer` style. */
  getFooter(type?: HeaderFooterType): Body {
    return this.host.headerFooter('footer', this.index, referenceType(type));
  }

  /**
   * Whether the section's header is linked to the section before: it has none of its own, so {@link getHeader} gives an
   * earlier section's, and a write there changes that one. True also where no section has any yet; never of the first section.
   * Word's `LinkToPrevious`, which Office JS has no counterpart of (extension).
   */
  isHeaderLinked(type?: HeaderFooterType): boolean {
    return this.host.isLinked('header', this.index, referenceType(type));
  }

  /** {@link isHeaderLinked}, of the section's footer. */
  isFooterLinked(type?: HeaderFooterType): boolean {
    return this.host.isLinked('footer', this.index, referenceType(type));
  }

  /**
   * Gives the section a header of its own, as turning off Word's Link to Previous does: it starts as a copy of the one it
   * was showing, or empty where there was none, and a write to it changes no earlier section. A later section that has none
   * then shows this one. Nothing changes where the section has its own already, or is the first. Not a tracked change, as in
   * Word. Take the header after this, not before: a `Body` from {@link getHeader} earlier is still the shared one
   * (extension).
   */
  unlinkHeader(type?: HeaderFooterType): void {
    this.host.unlink('header', this.index, referenceType(type));
  }

  /** {@link unlinkHeader}, for the section's footer. */
  unlinkFooter(type?: HeaderFooterType): void {
    this.host.unlink('footer', this.index, referenceType(type));
  }

  /**
   * The section's own content, without its headers and footers: the document's `Body` where it has one section, as Word
   * gives it (its `type` is `MainDoc`). Where there are several, a {@link SectionBody}, to read; its paragraphs can be written.
   */
  get body(): Body | SectionBody {
    const all = this.host.sectPrs;
    return all.length === 1 ? this.host.body : new SectionBody(this.host, this.index);
  }

  /** The section's first-page and even-page settings, a subset of Office JS `Word.PageSetup`. */
  get pageSetup(): PageSetup {
    return new PageSetup(this.host, () => this.sectPr, () => (this.own ??= this.host.lastSectPr()));
  }

  /** The next section; throws `ItemNotFound` after the last. */
  getNext(): Section {
    const next = this.next();
    if (!next) throw new ItemNotFound('This is the last section (getNextOrNullObject does not throw)');
    return next;
  }

  /** The next section, or a null object (`isNullObject` true) after the last. */
  getNextOrNullObject(): Section {
    return this.next() ?? nullObject<Section>('Section', 'there is no section after this one');
  }

  private next(): Section | undefined {
    const index = this.index + 1;
    const all = this.host.sectPrs;
    return index < all.length ? new Section(this.host, all[index]) : undefined;
  }
}

/** One section's content where the document has several: Office JS's `Section.body`, to read (CR-002 section 69). */
export class SectionBody {
  constructor(private readonly host: SectionHost, private readonly index: number) {}

  /** Office JS `Word.BodyType`: Word gives `Section` where there are several. */
  readonly type = 'Section';

  /** The section's paragraphs in document order, in tables and content controls too, the one ending it the last. */
  get paragraphs(): Paragraph[] {
    let index = 0;
    const out: Paragraph[] = [];
    for (const paragraph of this.host.body.paragraphs) {
      if (index === this.index) out.push(paragraph);
      if (paragraph.p.pPr?.sectPr) index++;
    }
    return out;
  }

  /** The section's text, its paragraphs apart by `\r`, the last one's mark left out. */
  get text(): string {
    const paragraphs = this.paragraphs;
    const first = paragraphs[0];
    const last = paragraphs[paragraphs.length - 1];
    return first && last ? first.getRange('Content').expandTo(last.getRange('Content')).text : '';
  }

  /** The style its paragraphs share, or '' where they differ. */
  get style(): string {
    return sharedStyle(this.paragraphs);
  }
}

/** The style name every paragraph has, or '' where they differ, as Office JS gives a body's `style`. */
export function sharedStyle(paragraphs: readonly Paragraph[]): string {
  const style = paragraphs[0]?.style ?? '';
  return paragraphs.every((p) => p.style === style) ? style : '';
}

/**
 * The two settings of Office JS `Word.PageSetup` (WordApiDesktop 1.3) that decide which headers and footers are shown.
 * Neither is a tracked change here.
 */
export class PageSetup {
  constructor(
    private readonly host: SectionHost,
    private readonly read: () => wml.SectPr | undefined,
    private readonly write: () => wml.SectPr,
  ) {}

  /** Whether the section's first page shows the `FirstPage` header and footer: `w:titlePg`. */
  get differentFirstPageHeaderFooter(): boolean {
    const titlePg = this.read()?.titlePg;
    return titlePg !== undefined && titlePg.val !== false;
  }
  set differentFirstPageHeaderFooter(on: boolean) {
    const sectPr = this.write();
    if (on) sectPr.titlePg = {}; else delete sectPr.titlePg;
  }

  /** Whether even pages show the `EvenPages` header and footer: `w:evenAndOddHeaders`, one setting for the whole document. */
  get oddAndEvenPagesHeaderFooter(): boolean {
    return this.host.oddAndEvenPages;
  }
  set oddAndEvenPagesHeaderFooter(on: boolean) {
    this.host.oddAndEvenPages = on;
  }
}
