// A complex field with its begin or its end tracked as deleted, and something in it that isn't (CR-002 section 79, WD
// REQ-409): what goes with it. docx4j's org.docx4j.model.revisions.PartlyDeletedField (its CR-043 section 19).
// Finding only: `TrackedChange.mts` takes such a field out, `ResolvedView.mts` reads a view without it.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { type Element, typeNameOf, runItemsOf, childrenOf, revisionKindOf, ALTERNATE_CONTENT } from './tree.mjs';

const P = 'org_docx4j_wml.P';
const R = 'org_docx4j_wml.R';

/** One thing in a paragraph: an item of a run, or a member that is no run (an equation, a kept `mc:AlternateContent`). */
export interface FieldItem {
  /** The run's content, or the list the member is in. */
  readonly owner: Element[];
  readonly item: Element;
  /** The run as it stands in its list, and that list; undefined for a member that is no run. */
  readonly run?: Element;
  readonly runOwner?: Element[];
  /** What it is in, outermost first, each with the list it stands in. */
  readonly holders: readonly { holder: Element; owner: Element[] }[];
  /** The value of the innermost `w:del` it is in. */
  readonly del?: object;
  readonly paragraph: Element<wml.P>;
  /** The list the paragraph stands in. */
  readonly blocks: Element[];
}

const parentOf = (value: unknown): object | undefined => (value as { PARENT?: object } | undefined)?.PARENT;

/** A marker with no content of its own: a bookmark's, a comment's range's, a permission's, a proofing mark. */
export function isRangeMarker(el: Element): boolean {
  const name = el.name?.localPart ?? '';
  return name.endsWith('RangeStart') || name.endsWith('RangeEnd') || name === 'bookmarkStart' || name === 'bookmarkEnd'
    || name === 'permStart' || name === 'permEnd' || name === 'proofErr';
}

/**
 * A complex field with its `begin` or its `end` in a `w:del`, and something in it that isn't deleted, or over several
 * paragraphs. Word deletes the field whole: its Accept All leaves neither code nor result, whichever of the two marks is
 * deleted, and its Reject All leaves the field (round wd116). So the deletion that holds the mark takes the rest of the
 * field with it when it is accepted, and in the accepted view.
 *
 * Over several paragraphs of one list it goes whole too, undeleted result, whole paragraphs, tables and controls inside
 * included, and what stands before it joins what stands after it in one paragraph, whether or not the marks between are
 * tracked, in the last one's properties (rounds cr043-mp1, cr043-mf1 and core-ts-field-spans). One whose ends are in
 * different lists (two cells, a cell or a control and what is round it) is left as it was: Word's result for those was
 * measured on tables of one and two cells only.
 */
export class PartlyDeletedField {
  constructor(readonly items: readonly FieldItem[], /** Over several paragraphs of one list. */ readonly over: boolean) {}

  /** The list its paragraphs stand in. */
  get blocks(): Element[] {
    return this.items[0]!.blocks;
  }

  /** Whether a run-level holder has one of the field's two ends in it. */
  holdsAnEnd(holder: Element): boolean {
    const isIn = (item: FieldItem): boolean => item.holders.some((h) => h.holder === holder);
    return isIn(this.items[0]!) || isIn(this.items[this.items.length - 1]!);
  }

  /** What stands from its first paragraph up to its last one, range markers apart, as things are now; nothing for one in a single paragraph. */
  blocksBeforeLast(): Element[] {
    if (!this.over) return [];
    const first = paragraphNow(this.items[0]!);
    const last = paragraphNow(this.items[this.items.length - 1]!);
    if (first === last) return [];
    const from = this.blocks.findIndex((el) => el.value === first);
    const to = this.blocks.findIndex((el) => el.value === last);
    return from < 0 || to < from ? [] : this.blocks.slice(from, to).filter((el) => !isRangeMarker(el));
  }

  /** The values of what goes with the field that no `w:del` takes: items, runs all of whose items go, holders all of whose content does. */
  gone(): object[] {
    const out: object[] = [];
    const items = new Set<Element>(this.items.map((item) => item.item));
    const goes = (el: Element): boolean => {
      if (typeNameOf(el) === R) {
        const content = ((el.value as wml.R).content ?? []) as Element[];
        return content.length > 0 && content.every((item) => items.has(item));
      }
      const inner = innerOf(el);
      if (!inner) return items.has(el);
      return inner.length > 0 && inner.every(goes) && !(revisionKindOf(el) === undefined && this.holdsAnEnd(el));
    };
    const seen = new Set<Element>();
    const add = (el: Element): void => {
      if (seen.has(el) || typeof el.value !== 'object' || el.value === null) return;
      seen.add(el);
      out.push(el.value as object);
    };
    const judged = new Set<Element>();
    const judge = (el: Element): void => {
      if (judged.has(el)) return;
      judged.add(el);
      if (goes(el)) add(el);
    };
    for (const item of this.items) {
      if (item.del === undefined) add(item.item);
      if (item.run && item.del === undefined) judge(item.run);
      for (const { holder } of item.holders) judge(holder);
    }
    for (const block of this.blocksBeforeLast()) if (typeNameOf(block) !== P) add(block);
    return out;
  }

  /** The paragraphs that lose their marks with the field: all it is in but the last. */
  joined(): wml.P[] {
    return this.blocksBeforeLast().filter((el) => typeNameOf(el) === P).map((el) => el.value as wml.P);
  }
}

/** The paragraph an item is in now: a join may have moved it. */
function paragraphNow(item: FieldItem): object {
  const outermost = item.holders[0]?.holder ?? item.run ?? item.item;
  const parent = parentOf(outermost.value);
  return typeNameOf(parent) === P ? parent! : item.paragraph.value;
}

/** A run holder's content; undefined for a run, and for what is one thing among runs (an equation, a kept `mc:AlternateContent`). */
function innerOf(el: Element): Element[] | undefined {
  const v = el.value;
  if (typeof v !== 'object' || v === null || typeNameOf(el) === ALTERNATE_CONTENT) return undefined;
  return runItemsOf(v);
}

/** The fields of a list of blocks deleted in part, by the `w:del` (its value) that holds a begin or an end of theirs. */
export type PartlyDeletedFields = ReadonlyMap<object, readonly PartlyDeletedField[]>;

/**
 * Finds them in a list of blocks: a story's, a cell's, a control's, a text box's. The field's two ends are always in the one
 * list, so a caller asks about the list the deletion's paragraph is in, and what the list holds is read for the fields
 * nested in one of its own.
 */
export function partlyDeletedFieldsIn(blocks: Element[]): PartlyDeletedFields {
  const out = new Map<object, PartlyDeletedField[]>();
  const all: FieldItem[] = [];
  collectBlocks(blocks, all);
  const open: number[] = [];                                           // where each open field's begin is
  for (let i = 0; i < all.length; i++) {
    const type = fieldCharOf(all[i]!.item);
    if (type === 'begin') { open.push(i); continue; }
    if (type !== 'end' || open.length === 0) continue;
    const from = open.pop()!;
    const begin = all[from]!;
    const end = all[i]!;
    if ((begin.del === undefined && end.del === undefined) || begin.blocks !== end.blocks) continue;
    const over = begin.paragraph.value !== end.paragraph.value;
    const span = all.slice(from, i + 1);
    if (!over && span.every((item) => item.del !== undefined)) continue; // deleted whole: each w:del takes its own
    const field = new PartlyDeletedField(span, over);
    for (const del of new Set([begin.del, end.del])) {
      if (del === undefined) continue;
      const list = out.get(del);
      if (list) list.push(field); else out.set(del, [field]);
    }
  }
  return out;
}

/**
 * What goes with a field deleted in part, not being deleted itself, and the deletion it goes with: a run's items, and members
 * of a paragraph that are no run. Accept All takes them; in a view that shows the changes they are deleted text. docx4j
 * `ResolvedView.deletedWithTheirField`.
 */
export function deletedWithTheirField(story: Element[]): ReadonlyMap<Element, wml.CTTrackChange> {
  const out = new Map<Element, wml.CTTrackChange>();
  for (const [del, fields] of partlyDeletedFieldsIn(story)) {
    for (const field of fields) for (const { item, del: own } of field.items) if (own === undefined && !out.has(item)) out.set(item, del as wml.CTTrackChange);
  }
  return out;
}

/** Whether a `w:del` holds a field's begin or end, so that it may hold one of a field not deleted whole. */
export function holdsFieldEnds(del: Element): boolean {
  const visit = (items: readonly Element[] | undefined): boolean => (items ?? []).some((el) => {
    if (typeNameOf(el) === R) return (((el.value as wml.R).content ?? []) as Element[]).some((item) => { const type = fieldCharOf(item); return type === 'begin' || type === 'end'; });
    return visit(innerOf(el));
  });
  return visit(innerOf(del));
}

function fieldCharOf(item: Element): string | undefined {
  return item.name?.localPart === 'fldChar' ? (item.value as wml.FldChar).fldCharType : undefined;
}

function collectBlocks(items: Element[] | undefined, out: FieldItem[]): void {
  for (const el of items ?? []) {
    const v = el.value;
    if (typeof v !== 'object' || v === null) continue;
    if (typeNameOf(el) === P) collect(el as Element<wml.P>, items!, ((v as wml.P).content ?? []) as Element[], [], undefined, out);
    else collectBlocks(childrenOf(v, 'read'), out);
  }
}

function collect(paragraph: Element<wml.P>, blocks: Element[], list: Element[], holders: readonly { holder: Element; owner: Element[] }[], del: object | undefined, out: FieldItem[]): void {
  for (const el of list) {
    if (typeNameOf(el) === R) {
      const content = ((el.value as wml.R).content ?? []) as Element[];
      for (const item of content) out.push({ paragraph, blocks, owner: content, item, run: el, runOwner: list, holders, del });
      continue;
    }
    if (isRangeMarker(el)) continue;                                   // a bookmark, a comment's range: judged by what they are round
    const inner = innerOf(el);
    if (!inner) { out.push({ paragraph, blocks, owner: list, item: el, holders, del }); continue; }
    collect(paragraph, blocks, inner, [...holders, { holder: el, owner: list }], revisionKindOf(el) === 'del' ? el.value as object : del, out);
  }
}
