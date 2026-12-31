// CR-002 section 22.2: `pkg.styles.ensure(ids)`, splicing a style definition a document lacks out
// of the same defaults `createPackage()` writes, with what it is based on and linked to.
//
// The need is an editor's: inserting a footnote needs `FootnoteText` and `FootnoteReference` and
// their linked character styles, and a document that has neither shows the note in Normal. Doing it
// in a consumer means carrying a table of Word's definitions, which is what this replaces.
//
// Which definitions there are, and which of the document's own styles each one is, is
// `builtInStyles.mts` (section 72).
import { linkParents } from './tree.mjs';
import { ownVersionOf, planStyles, styleSources } from './builtInStyles.mjs';
import { addKnownLists, requireListIdForms, type ChosenListIds } from './List.mjs';
import { Docx4JException } from '../../opc/exceptions.mjs';
import type { StyleDefinitionsPart, MainDocumentPart } from '../../parts/wml/index.mjs';

/** What the facade needs of its package; `WordprocessingMLPackage` satisfies it. */
export interface StylePackageLike {
  getMainDocumentPart(): MainDocumentPart;
  refreshPropertyResolver(): void;
  /** Rebuilds the resolver over the parts there are now: a list style can add the numbering part. */
  refresh(): Promise<unknown>;
  /** Creates the styles part, empty, when the document has none. */
  ensureStyleDefinitionsPart(): StyleDefinitionsPart;
}

/** What {@link StylesFacade.ensure} takes beside the ids. */
export interface EnsureStylesOptions {
  /**
   * The ids for the list a built-in list style brings, by the list style's id: `{ ListBullet: { numId, abstractNumId } }`.
   * Either may be left out, and the next free one is taken (section 72.4). For documents that are edited in several places
   * at once and merged by `w:numId` and `w:abstractNumId`, where each place has to choose ids of its own.
   */
  lists?: Readonly<Record<string, ChosenListIds>>;
}

/**
 * The document's style definitions as verbs that need no `Body`: `pkg.styles`.
 *
 * `ensure` is the one verb, and the point of it is the closure: a style is useless without what it
 * is `w:basedOn` and `w:link`ed to, and a caller asking for `FootnoteText` means the four styles
 * that make a footnote look like a footnote, not one.
 */
export class StylesFacade {
  constructor(private readonly pkg: StylePackageLike) {}

  /**
   * Adds each style the document lacks, from the same defaults `createPackage()` writes, together
   * with the styles it is `w:basedOn` and `w:link`ed to, recursively (but for Normal Table, which would change the document's
   * other tables; ask for it by name). Returns the ids actually
   * added, in the order they were written, so a caller can tell whether it changed anything.
   *
   * A style already in the document is left exactly as it is - the document's own definition wins
   * over the default, always, since a consumer must not silently restyle a document it was asked to
   * add a footnote to. That goes for a document written by Word in another language, which has the
   * built-in styles under other ids (section 72): a style is added based on the document's own
   * Normal, whatever its id, and where the document has the style asked for under another id
   * (`berschrift2` for `Heading2`), a copy of **the document's own definition** is added under the id asked
   * for, so that the id can be used. Word reads the two as one style. To use the document's id and
   * add nothing, ask {@link idFor} first.
   *
   * An id none of the sources carry - the defaults, the nine spliceable styles,
   * the comment and placeholder styles, and Word's built-ins from docx4j's `KnownStyles.xml`
   * (section 41) - throws a `Docx4JException` naming it: the caller asked for a definition nothing
   * here has, and inventing one would be worse than saying so.
   * The whole closure is worked out before anything is written, so a call that throws has changed
   * nothing (CR-002 section 31).
   *
   * A built-in list style - `ListBullet` to `ListBullet5`, `ListNumber` to `ListNumber5`, and the
   * list styles `111111`, `1ai` and `ArticleSection` - brings its list too, as Word does when one
   * is first used: Word's definition is added to the numbering part, which is made where the
   * document has none, always at ids the document doesn't use, so the style never joins one of the
   * document's own lists (section 70). `options.lists` chooses those ids (section 72.4): each must be free, and a
   * clash, or an entry for a style that brings no list, throws. An entry for a style this call
   * doesn't add is not used.
   *
   * A document with no styles part gets one holding the styles added, with what they are based on and linked to, and nothing
   * else: no `w:docDefaults`, no latent styles and no language, any of which would restyle the text that is there already
   * (CR-042 section 3.2).
   *
   * A document that already has every id keeps its styles part **byte for byte**: the part is not
   * unmarshalled at all when its XML names them, and when that
   * text check misses (another prefix, single quotes) it is read privately rather than unmarshalled,
   * so the part is still written back from its source unless something is added.
   */
  async ensure(ids: string | readonly string[], options: EnsureStylesOptions = {}): Promise<string[]> {
    const wanted = typeof ids === 'string' ? [ids] : [...ids];
    for (const id of wanted) {
      if (typeof id !== 'string' || id === '') throw new Docx4JException(`Not a styleId: ${String(id)}`);
    }
    const chosen = new Map(Object.entries(options.lists ?? {}));
    if (chosen.size > 0) {
      const { lists } = await styleSources();
      for (const [id, listIds] of chosen) {
        if (!lists.has(id)) throw new Docx4JException(`The style ${id} brings no list, so no ids can be chosen for one: the list styles are ${[...lists.keys()].join(', ')}`);
        requireListIdForms(listIds);
      }
    }
    if (wanted.length === 0) return [];
    const existing = this.pkg.getMainDocumentPart().styleDefinitionsPart;

    // The cheap path: an untouched part whose XML names them all is left alone, so a document that
    // has them keeps its styles part byte for byte. The comments must go first - docx4j's own
    // default styles carry nine definitions COMMENTED OUT, so a plain `includes` finds
    // `w:styleId="FootnoteText"` in a document that does not have the style and this would answer
    // "nothing to do" for exactly the documents the facade exists for.
    if (existing !== undefined && !existing.isUnmarshalled) {
      const xml = (await existing.getXml()).replace(/<!--[\s\S]*?-->/g, '');
      if (wanted.every((id) => xml.includes(`w:styleId="${id}"`))) return [];
    }

    // What the document holds now, read without unmarshalling; a part created below holds nothing yet.
    const source = await styleSources();
    const present = existing === undefined ? [] : ((await existing.readContents()).style ?? []);
    const plan = planStyles(wanted, present, source.byId);

    // the lists first: a numbering part that can't be read, or a chosen id in use, throws, and then nothing has changed
    const listed = plan.flatMap(({ style, known }) => {
      const list = known === undefined ? undefined : source.lists.get(known.styleId as string);
      const numId = style.pPr?.numPr?.numId;
      return list === undefined || numId === undefined ? [] : [{ numId, list, ids: chosen.get(known!.styleId as string) }];
    });
    if (listed.length > 0) (await addKnownLists(this.pkg, listed)).forEach((numId, i) => { listed[i]!.numId.val = numId; });

    if (plan.length === 0) return [];
    const part = existing ?? this.pkg.ensureStyleDefinitionsPart();
    const styles = await part.getContents();
    const list = (styles.style ??= []);
    for (const { style } of plan) {
      list.push(style);
      linkParents(style, styles);
    }
    if (existing === undefined) await this.pkg.refresh();               // a resolver built without a styles part can't find the new one
    else this.pkg.refreshPropertyResolver();
    return plan.map(({ style }) => style.styleId as string);
  }

  /**
   * The id of the document's own version of a built-in style, for a caller to name it by: `berschrift2` for `Heading2`
   * in a document German Word wrote, `Heading2` in an English one. Undefined where the document has no such style,
   * which includes one where the id belongs to a style of another name. Nothing is added or changed, and the
   * styles part is read privately (section 72.3).
   *
   * An id that is no built-in's is answered as it is where the document has it.
   *
   * ```ts
   * const id = (await pkg.styles.idFor('Heading2')) ?? 'Heading2';
   * await pkg.styles.ensure(id);        // adds it only where the document has no heading 2
   * paragraph.styleId = id;
   * ```
   */
  async idFor(id: string): Promise<string | undefined> {
    const part = this.pkg.getMainDocumentPart().styleDefinitionsPart;
    if (part === undefined) return undefined;
    const present = (await part.readContents()).style ?? [];
    const { byId } = await styleSources();
    const known = byId.get(id);
    return known === undefined ? present.find((s) => s.styleId === id)?.styleId : ownVersionOf(known, present, byId)?.styleId;
  }
}
