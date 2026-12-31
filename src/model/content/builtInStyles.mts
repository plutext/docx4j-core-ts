// Word's built-in styles as definitions to add to a document, and which of a document's own styles each of them is
// (CR-002 sections 22.2, 41, 70 and 72). A document written by Word in another language has the built-ins under other
// ids (in German, heading 2 is `berschrift2` and Normal `Standard`), with the names Word stores in every language, and
// Word goes by the name: it reads two styles of one built-in name as one, taking the later definition for both. So a
// second Normal added beside the document's own restyles the whole document (docx4j's round styleids-w1).
//
// Imports no part and no view, so that `pkg.styles` and the comment parts can both use it.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { deepCopy, unmarshalNode, type Jsonix } from '@docx4j/generated-objects-ts';
import { parseXml } from '../../xml/dom.mjs';
import { Docx4JException } from '../../opc/exceptions.mjs';
import { DEFAULT_STYLES_XML } from '../../parts/wml/defaultStyles.mjs';
import { SPLICEABLE_STYLES_XML } from '../../parts/wml/spliceableStyles.mjs';
import { commentStyles } from '../../parts/wml/commentStyles.mjs';
import { placeholderStyle } from '../../parts/wml/placeholderStyle.mjs';
import { KNOWN_STYLES_XML } from '../../parts/wml/knownStyles.mjs';
import { KNOWN_NUMBERING_XML } from '../../parts/wml/knownNumbering.mjs';

/** The definitions there are to add, unmarshalled once and never handed out (what is added is a copy). */
export interface StyleSources {
  /** Those `createPackage()` writes. */
  defaults: wml.Style[];
  /**
   * All of them, by styleId: the defaults `createPackage()` writes; the nine styles docx4j's own `styles.xml` carries
   * **commented out** - which is why a created document has no `FootnoteText` although the file appears to contain one
   * (CR-002 section 22.2); Word's two comment styles (section 37) and its `PlaceholderText` (section 40); and last
   * Word's 164 built-ins as docx4j's `KnownStyles.xml` carries them (section 41: `Heading5`, `Quote`, `HTMLCode`, ...).
   */
  byId: ReadonlyMap<string, wml.Style>;
  /** The list each built-in list style brings, by its styleId, from docx4j's `KnownNumbering.xml` (section 70). */
  lists: ReadonlyMap<string, wml.Numbering.AbstractNum>;
}

let sources: Promise<StyleSources> | undefined;

export function styleSources(): Promise<StyleSources> {
  return (sources ??= (async () => {
    const read = async (xml: string): Promise<wml.Style[]> =>
      (await unmarshalNode<Jsonix.TypedNamedValue<wml.Styles>>(parseXml(xml))).value.style ?? [];
    const defaults = await read(DEFAULT_STYLES_XML);
    const lists = await knownLists();
    const known = await read(KNOWN_STYLES_XML);
    for (const style of known) {
      // The headings name numId 3, a list of the document the file was taken from: a heading spliced with it
      // would join whatever list the document has there, so it goes. A list style's is given a list of its own as
      // it is spliced. A numId of 0 stays: it is TOC Heading's "not numbered", without which it takes the number
      // of a numbered Heading 1. So does a level alone, Subtitle's, which names no list.
      const numId = style.pPr?.numPr?.numId?.val;
      if (numId !== undefined && numId !== 0 && !lists.has(style.styleId ?? '')) delete style.pPr?.numPr;
    }
    const byId = new Map<string, wml.Style>();
    for (const style of [...defaults, ...(await read(SPLICEABLE_STYLES_XML)), ...commentStyles(), placeholderStyle(), ...known]) {
      if (style.styleId !== undefined && !byId.has(style.styleId)) byId.set(style.styleId, style);
    }
    return { defaults, byId, lists };
  })());
}

/** docx4j's `KnownNumbering.xml` by the style each definition is for: the one its level names, or that it is linked to. */
async function knownLists(): Promise<Map<string, wml.Numbering.AbstractNum>> {
  const numbering = (await unmarshalNode<Jsonix.TypedNamedValue<wml.Numbering>>(parseXml(KNOWN_NUMBERING_XML))).value;
  const lists = new Map<string, wml.Numbering.AbstractNum>();
  for (const abstract of numbering.abstractNum ?? []) {
    const styleId = abstract.styleLink?.val ?? abstract.lvl?.find((lvl) => lvl.pStyle?.val !== undefined)?.pStyle?.val;
    if (styleId !== undefined) lists.set(styleId, abstract);
  }
  return lists;
}

const typeOf = (style: wml.Style): string => style.type ?? 'paragraph';
const nameOf = (style: wml.Style): string => (style.name?.val ?? '').trim().toLowerCase();
/** Word's Normal Table, a document's default table style. */
export const isNormalTable = (style: wml.Style): boolean => typeOf(style) === 'table' && nameOf(style) === 'normal table';
/** The name without the aliases a comma starts ("heading 2,h2"). */
const nameBeforeAliases = (style: wml.Style): string => nameOf(style).split(',')[0]!.trim();

/**
 * The document's own version of a built-in style, or undefined where it has none (section 72; the rule is docx4j's and
 * docx4j-python's too): the style of its `w:type` and its `w:name`, in any case, whatever its id. Of two, the later,
 * whose definition is the one Word uses for both.
 *
 * - A `w:customStyle` isn't Word's built-in though it has the name, unless the built-in's own definition is custom, as
 *   the linked character styles' are ("Heading 1 Char").
 * - A name is taken up to its first comma where no style has it outright. This is a choice, not Word's reading: Word
 *   makes "heading 2,h2" a custom style with an alias, and a second heading 2 beside it would serve nobody.
 * - The id counts only with it: the built-in's id on a style with no name, or on a custom one of the name.
 * - For Normal, Default Paragraph Font, Normal Table and No List, the document's default style of that type.
 * - A linked character style is the one the document's own paragraph style links to: German Word calls Heading 2's
 *   "Überschrift 2 Zchn".
 */
export function ownVersionOf(known: wml.Style, present: readonly wml.Style[], byId: StyleSources['byId']): wml.Style | undefined {
  const name = nameOf(known);
  const ofType = present.filter((s) => s.styleId !== undefined && typeOf(s) === typeOf(known));
  const builtIn = ofType.filter((s) => known.customStyle === true || s.customStyle !== true);
  const own = builtIn.filter((s) => nameOf(s) === name).pop()
    ?? builtIn.filter((s) => nameBeforeAliases(s) === name).pop()
    ?? ofType.find((s) => s.styleId === known.styleId && ['', name].includes(nameBeforeAliases(s)))
    ?? (known._default === true ? ofType.filter((s) => s._default === true).pop() : undefined);
  if (own !== undefined || typeOf(known) !== 'character' || known.link === undefined) return own;
  const paragraph = byId.get(known.link.val ?? '');
  const link = paragraph === undefined || typeOf(paragraph) === 'character' ? undefined : ownVersionOf(paragraph, present, byId)?.link?.val;
  return link === undefined ? undefined : ofType.find((s) => s.styleId === link);
}

/** A style to add: a copy, its `w:basedOn`, `w:link` and `w:next` naming ids the document has or is being given. */
export interface StyleAddition {
  style: wml.Style;
  /** The built-in it is a copy of; undefined for a copy of the document's own style under another id. */
  known?: wml.Style;
}

/**
 * What to add for each wanted id to name a style of the document, in the order it is written; nothing is changed.
 *
 * - An id the document has is left as it is, whatever the style is called.
 * - A built-in the document has under another id gets a copy of **the document's own definition** under the id asked
 *   for. Word reads the two as one style, and they say the same, so nothing the document has changes (docx4j's round
 *   styleids-w2, f3).
 * - Any other built-in is added, after what it is `w:basedOn` and `w:link`ed to where the document lacks those too, by
 *   the ids they have here. Where a style of another name has one of their ids, the added one takes the id with 1, 2,
 *   ... after it, as Word's save does (`TableNormal1`).
 *
 * Normal Table is added only where it is asked for, never as what another is based on: where a document defines none, Word gives
 * a table with no style cell margins of 10 twips, and one added would give every such table 108 (CR-042 section 3.2). The style
 * is then based on nothing, as Word's save leaves one based on a style the document lacks.
 *
 * `bases: false` leaves out what a style is based on and linked to where the document has no such style, and leaves
 * the reference as the built-in has it.
 *
 * @throws Docx4JException for an id that neither the document nor the sources have
 */
export function planStyles(wanted: readonly string[], present: readonly wml.Style[], byId: StyleSources['byId'], options: { bases?: boolean } = {}): StyleAddition[] {
  const plan: StyleAddition[] = [];
  const taken = new Set(present.map((s) => s.styleId));
  const settled = new Map<string, string>();   // a built-in's id, and its id in this document

  /** The id in this document of a built-in that an added style names, which is added where the document has none. */
  const idHere = (knownId: string | undefined): string | undefined => {
    const known = knownId === undefined ? undefined : byId.get(knownId);
    if (known === undefined || knownId === undefined) return knownId;
    const id = settled.get(knownId) ?? ownVersionOf(known, present, byId)?.styleId;
    if (id === undefined) return options.bases === false ? knownId : isNormalTable(known) ? undefined : add(known, knownId);
    settled.set(knownId, id);
    return id;
  };
  const add = (known: wml.Style, knownId: string): string => {
    let id = knownId;
    // never an id another built-in goes by: BodyText with 2 after it is Body Text 2's
    for (let n = 1; taken.has(id) || (id !== knownId && byId.has(id)); n++) id = `${knownId}${n}`;
    taken.add(id);
    settled.set(knownId, id);   // before what it links to, which links back
    const style = deepCopy(known);
    style.styleId = id;
    if (style.basedOn !== undefined) {
      const base = idHere(style.basedOn.val);
      if (base === undefined) delete style.basedOn;
      else style.basedOn.val = base;
    }
    if (style.link !== undefined) style.link.val = idHere(style.link.val);
    plan.push({ style, known });
    return id;
  };

  for (const id of wanted) {
    if (taken.has(id)) continue;
    const known = byId.get(id);
    if (known === undefined) {
      throw new Docx4JException(`No definition to splice for the style ${id}: neither docx4j's default styles, the nine it comments out, the two comment styles, PlaceholderText nor Word's built-ins in docx4j's KnownStyles.xml carry one. Define it yourself on the styles part.`);
    }
    const own = ownVersionOf(known, present, byId);
    if (own === undefined) {
      add(known, id);
      continue;
    }
    const style = deepCopy(own);
    style.styleId = id;
    taken.add(id);
    plan.push({ style });
  }

  // the style of the paragraph after, once every id is settled: it isn't added for this, as it never was
  for (const { style, known } of plan) {
    const next = byId.get(known?.next?.val ?? '');
    if (next?.styleId === undefined || style.next === undefined) continue;
    style.next.val = settled.get(next.styleId) ?? ownVersionOf(next, present, byId)?.styleId ?? style.next.val;
  }

  // A document's style can be based on an id it doesn't define (pandoc's default table style, "Table", on TableNormal),
  // which one added under that id now is: where that one would be based on itself, it is based on nothing
  const here = new Map([...present, ...plan.map(({ style }) => style)].map((s) => [s.styleId, s]));
  for (const { style } of plan) {
    const seen = new Set<wml.Style>();
    for (let base = here.get(style.basedOn?.val ?? ''); base !== undefined && !seen.has(base); base = here.get(base.basedOn?.val ?? '')) {
      seen.add(base);
      if (base === style) delete style.basedOn;
    }
  }
  return plan;
}
