// CR-002 section 69: the package's half of `Section`: which header or footer a section shows, one made where there is
// none, and `w:evenAndOddHeaders`. The view is `model/content/Section.mts`, which can't import a part.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import * as f from '@docx4j/generated-objects-ts/factory/org_docx4j_wml';
import type { WordprocessingMLPackage } from './WordprocessingMLPackage.mjs';
import type { DocumentSettingsPart, MainDocumentPart } from '../parts/wml/index.mjs';
import { HeaderPart, FooterPart } from '../parts/wml/index.mjs';
import { Docx4JException } from '../opc/exceptions.mjs';
import type { Body } from '../model/content/Body.mjs';
import { Section, type SectionHost } from '../model/content/Section.mjs';
import { assignParaIds } from '../model/content/paraIds.mjs';
import { linkParents, paragraphOf } from '../model/content/tree.mjs';

type Kind = 'header' | 'footer';
type HeaderFooterPart = HeaderPart | FooterPart;
type Reference = wml.HeaderReference | wml.FooterReference;

/** A header or footer made here, until something is written to it. */
interface Made {
  kind: Kind;
  sectPr: wml.SectPr;
  reference: Reference;
  /** The one paragraph it was made with, and that paragraph's properties as made. */
  paragraph: wml.P;
}

/** The style Word gives the paragraph of a header or a footer it makes. */
const STYLE: Readonly<Record<Kind, string>> = { header: 'Header', footer: 'Footer' };

const isOn = (value: wml.BooleanDefaultTrue | undefined): boolean => value !== undefined && value.val !== false;

/** The `SectionHost` of one package. */
export class PackageSections implements SectionHost {
  private wasRead = false;
  /** Why the document itself couldn't be read, so that `sections` says that and not that nobody asked. */
  private failure: unknown;
  private readonly made = new Map<HeaderFooterPart, Made>();
  /** Why a header or footer part couldn't be read: said when it is asked for, so that the others can be. */
  private readonly unread = new Map<HeaderFooterPart, unknown>();
  /** `w:evenAndOddHeaders`, where the settings part isn't unmarshalled: as read, then as set (`pending`, written on save). */
  private oddAndEven: boolean | undefined;
  private pending = false;

  constructor(private readonly pkg: WordprocessingMLPackage, private readonly settingsPart: () => DocumentSettingsPart) {}

  private get main(): MainDocumentPart {
    return this.pkg.getMainDocumentPart();
  }

  /**
   * Reads what the views then give synchronously: the main document part, every header and footer part, and, privately,
   * the settings part. A header or footer part this unmarshals is copied from its source on save where nothing has
   * changed it (`XmlPart.openedToRead`), so listing a document's sections doesn't rewrite its headers.
   */
  async read(): Promise<void> {
    const main = this.main;
    try {
      await main.getBody();
      this.failure = undefined;
    } catch (error) {
      this.failure = error;
      throw error;
    }
    for (const part of [...main.headerParts, ...main.footerParts]) {
      try {
        if (!part.isUnmarshalled) {
          await part.getBody();
          part.openedToRead = true;
        }
        this.unread.delete(part);
      } catch (error) {
        this.unread.set(part, error);
      }
    }
    const settings = main.documentSettingsPart;
    if (settings && !settings.isUnmarshalled && !this.pending) {
      // one that can't be read is said when the setting is asked for, as a header part is
      this.oddAndEven = await settings.readContents().then((s) => isOn(s.evenAndOddHeaders), () => undefined);
    }
    this.wasRead = true;
  }

  get sections(): Section[] {
    if (this.failure !== undefined) throw this.failure;
    if (!this.wasRead) throw new Docx4JException('The document\'s sections have not been read; await pkg.getSections() first (Word.run does that unless unmarshalSideParts is false)');
    return this.sectPrs.map((sectPr) => new Section(this, sectPr));
  }

  get body(): Body {
    return this.main.body;
  }

  get sectPrs(): (wml.SectPr | undefined)[] {
    const out: (wml.SectPr | undefined)[] = [];
    for (const paragraph of this.body.paragraphs) if (paragraph.p.pPr?.sectPr) out.push(paragraph.p.pPr.sectPr);
    out.push((this.body.container as wml.Body).sectPr);
    return out;
  }

  lastSectPr(): wml.SectPr {
    const body = this.body.container as wml.Body;
    if (!body.sectPr) {
      body.sectPr = f.createSectPr();
      linkParents(body.sectPr, body);
    }
    return body.sectPr;
  }

  /**
   * Word's rule (section 69.5): the section's own, else the nearest one before it that has one; where none has, one made
   * in the first section, which the others then show.
   */
  headerFooter(kind: Kind, index: number, type: wml.HdrFtrRef): Body {
    const sectPrs = this.sectPrs;
    for (let i = index; i >= 0; i--) {
      const part = this.partOf(sectPrs[i], kind, type);
      if (part === undefined) continue;
      if (this.unread.has(part) && !part.isUnmarshalled) throw this.unread.get(part);
      return part.body;
    }
    return this.make(kind, sectPrs[0] ?? this.lastSectPr(), type).body;
  }

  /** The part a section's own reference of this kind and type names; undefined where it has none, or names nothing here. */
  private partOf(sectPr: wml.SectPr | undefined, kind: Kind, type: wml.HdrFtrRef): HeaderFooterPart | undefined {
    const reference = sectPr?.egHdrFtrReferences?.find((r) => kindOf(r) === kind && (r.type ?? 'default') === type);
    const part = reference && this.main.relationshipsPart?.getPart(reference.id);
    return part instanceof HeaderPart || part instanceof FooterPart ? part : undefined;
  }

  /** A new header or footer, one empty paragraph in Word's style for it, which a `w:sectPr` then refers to. */
  private make(kind: Kind, sectPr: wml.SectPr, type: wml.HdrFtrRef): HeaderFooterPart {
    let n = 1;
    while (this.pkg.getPart(`/word/${kind}${n}.xml`)) n++;
    const element = paragraphOf([], f.createPPr({ pStyle: f.createPPrBasePStyle({ val: STYLE[kind] }) }));
    let part: HeaderFooterPart;
    let contents: wml.Hdr | wml.Ftr;
    if (kind === 'header') (part = new HeaderPart(`/word/header${n}.xml`)).setContents(contents = f.createHdr({ content: [element] }));
    else (part = new FooterPart(`/word/footer${n}.xml`)).setContents(contents = f.createFtr({ content: [element] }));
    linkParents(element, contents);
    assignParaIds(this.body.container, [element]);   // an id where the document's own paragraphs have them
    const { id } = this.main.addTargetPart(part);
    const reference = kind === 'header' ? f.createHeaderReference({ type, id }) : f.createFooterReference({ type, id });
    (sectPr.egHdrFtrReferences ??= []).push(reference);
    linkParents(reference, sectPr);
    this.made.set(part, { kind, sectPr, reference, paragraph: element.value });
    return part;
  }

  get oddAndEvenPages(): boolean {
    const settings = this.main.documentSettingsPart;
    if (settings?.isUnmarshalled) return isOn(settings.contents.evenAndOddHeaders);
    if (settings && this.oddAndEven === undefined) throw new Docx4JException(`${settings.partName} could not be read, or has not been: await its getContents()`);
    return this.oddAndEven ?? false;
  }

  /** Written to the settings part at once where it is unmarshalled, else on save, as `changeTrackingMode` is. */
  set oddAndEvenPages(on: boolean) {
    this.oddAndEven = on;
    const settings = this.settingsPart();
    this.pending = !settings.isUnmarshalled;
    if (settings.isUnmarshalled) writeOddAndEven(settings.contents, on);
  }

  /**
   * Before a save: `w:evenAndOddHeaders` written where it is waiting, and each header and footer made here and never
   * written to taken out of the package, so that asking for one leaves the file as it was. Returns the call that puts
   * those back, since the caller's `Body` of one is still theirs to write to. A made one that was written to is the
   * document's from now on, and the document is to have its style.
   */
  async beforeSave(): Promise<() => void> {
    if (this.pending) {
      writeOddAndEven(await this.settingsPart().getContents(), this.oddAndEven === true);
      this.pending = false;
    }
    const aside: [HeaderFooterPart, Made][] = [];
    for (const [part, made] of this.made) {
      const references = made.sectPr.egHdrFtrReferences ?? [];
      if (!references.includes(made.reference) || this.pkg.getPart(part.partName) !== part) this.made.delete(part);   // taken away since
      else if (isUntouched(part, made)) {
        references.splice(references.indexOf(made.reference), 1);
        this.main.relationshipsPart?.removePart(part.partName);
        this.pkg.contentTypeManager.removeOverrideContentType(part.partName);
        aside.push([part, made]);
      } else {
        this.made.delete(part);
        this.pkg.requireStyles([STYLE[made.kind]]);
      }
    }
    return () => {
      for (const [part, made] of aside) {
        this.main.addTargetPart(part, undefined, made.reference.id);
        (made.sectPr.egHdrFtrReferences ??= []).push(made.reference);
      }
    };
  }
}

function kindOf(reference: Reference): Kind {
  return reference.TYPE_NAME === 'org_docx4j_wml.FooterReference' ? 'footer' : 'header';
}

function writeOddAndEven(settings: wml.CTSettings, on: boolean): void {
  if (on) settings.evenAndOddHeaders = {}; else delete settings.evenAndOddHeaders;
}

/** Whether a header or footer made here still holds the one empty paragraph it was made with, and nothing else. */
function isUntouched(part: HeaderFooterPart, made: Made): boolean {
  const content = part.contents.content ?? [];
  const { paragraph } = made;
  const { pPr } = paragraph;
  return content.length === 1 && content[0]!.value === paragraph && (paragraph.content?.length ?? 0) === 0
    && Object.keys(pPr ?? {}).every((key) => key === 'TYPE_NAME' || key === 'PARENT' || key === 'pStyle' || pPr![key as keyof wml.PPr] === undefined)
    && pPr?.pStyle?.val === STYLE[made.kind];
}
