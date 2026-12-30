// CR-002 section 77: the markers in what a content control's fill replaces. A bookmark, a comment's range, an editing permission
// or a move's range is a pair of markers standing among the text, and a value written in place of the text took them with it,
// leaving a half without its other where the pair reached out of the control. Word 365's own refresh of a bound control
// (docx4j-python's round cr049-e, `new-mark-*`): a bookmark round all of the text is kept, its start put before the control and its
// end after the control's paragraph; so is the start of one that ends after the control; one on part of the text goes with
// it, and so does a comment on part of it, reference and comment both.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { type Element, W_NS, linkParents, textOf } from './tree.mjs';
import type { Body } from './Body.mjs';
import type { ContentControl } from './ContentControl.mjs';

/** The markers that come in pairs: the kind, and whether an element starts or ends one. */
const MARKER = /^(bookmark|commentRange|perm|moveFromRange|moveToRange)(Start|End)$/;

/** A run's content that is nothing to see: with only these before a marker, it stands at the text's start. */
const UNSEEN = new Set(['commentReference', 'annotationRef', 'lastRenderedPageBreak']);

/** The markers of a control inserted or deleted under tracking (`markHolderInserted`, `markHolderDeleted`). */
export const TRACKED_HOLDER_MARKER = /^customXml(Ins|Del)Range(Start|End)$/;

interface Found {
  kind: string;
  id: string;
  edge: 'Start' | 'End';
  element: Element;
  list: Element[];
  /** How much of the text stands before it. */
  at: number;
}

interface Reading {
  markers: Found[];
  /** The comments whose reference is there. */
  references: Set<string>;
  /** How many pieces of content there are: `at` runs from 0 to it. */
  total: number;
}

/** The markers and comment references in these items, at any depth, in document order. */
function readingOf(items: readonly Element[]): Reading {
  const out: Reading = { markers: [], references: new Set(), total: 0 };
  const visit = (value: unknown, list: Element[] | undefined): void => {
    if (typeof value !== 'object' || value === null || 'nodeType' in value) return;   // a DOM node: nothing typed in it
    if (Array.isArray(value)) { for (const item of [...value]) visit(item, value as Element[]); return; }
    const element = value as Partial<Element>;
    if (element.name?.localPart !== undefined && 'value' in element) {
      const name = element.name.localPart;
      const held = element.value as { id?: unknown; content?: Element[]; value?: unknown } | undefined;
      const marker = element.name.namespaceURI === W_NS ? MARKER.exec(name) : null;
      if (marker && list) {
        out.markers.push({ kind: marker[1]!, edge: marker[2] as 'Start' | 'End', id: String(held?.id), element: value as Element, list, at: out.total });
        return;
      }
      if (name === 'commentReference') { out.references.add(String(held?.id)); return; }
      if (name === 'oMath' || name === 'oMathPara') { out.total++; return; }
      if (name === 'r') {
        const seen = (held?.content ?? []).some((item) => !UNSEEN.has(item.name?.localPart ?? '')
          && !(item.name?.localPart === 't' && ((item.value as wml.Text | undefined)?.value ?? '') === ''));
        if (seen) out.total++;
      }
      visit(held, undefined);
      return;
    }
    for (const [key, item] of Object.entries(value)) if (key !== 'PARENT') visit(item, undefined);
  };
  visit(items, undefined);
  return out;
}

/** What a run of plain text holds. */
const PLAIN = new Set([...UNSEEN, 't', 'tab', 'br', 'cr', 'noBreakHyphen', 'softHyphen']);

/**
 * Whether these items, markers and plain text alone, show the text the new runs do: a write would change nothing but to lose a
 * bookmark or a comment on part of it, so the caller leaves them. False where no marker or comment is there to lose.
 */
export function showsWithMarkers(old: readonly Element[], runs: readonly Element[]): boolean {
  const plain = old.every((item) => {
    const name = item.name?.localPart ?? '';
    return MARKER.test(name) || name === 'proofErr' || (name === 'r' && ((item.value as wml.R).content ?? []).every((held) => PLAIN.has((held as Element).name?.localPart ?? '')));
  });
  if (!plain) return false;
  const { markers, references } = readingOf(old);
  if (markers.length === 0 && references.size === 0) return false;
  const text = (content: readonly Element[]): string => textOf({ TYPE_NAME: 'org_docx4j_wml.P', content });
  return text(runs) !== '' && text(old) === text(runs);
}

/** The top of the story an object is in. */
function rootOf(o: object): object {
  let at = o as { PARENT?: object };
  while (at.PARENT) at = at.PARENT as { PARENT?: object };
  return at;
}

/** Where in its container something goes to stand before or after a control, past the markers of its own tracked insertion or deletion. */
export function indexBeside(control: ContentControl, after: boolean): number {
  const list = control.container;
  const marker = (item: Element | undefined, edge: string): boolean => {
    const name = item?.name?.localPart ?? '';
    return TRACKED_HOLDER_MARKER.test(name) && name.endsWith(edge);
  };
  let at = list.indexOf(control.element as Element) + (after ? 1 : 0);
  if (after) while (marker(list[at], 'End')) at++;
  else while (marker(list[at - 1], 'Start')) at--;
  return at;
}

/** Where a control's value stands: the items a write replaces, and the paragraph they are in or are, absent for a run-level control. */
export interface ValuePlace {
  /** What the write replaces: a run-level control's content, or the value's paragraph and any other block it takes. */
  replaced: Element[];
  paragraph?: Element;
  /** What holds the paragraph, and its content: a block control's, or a cell's. */
  owner?: object;
  list?: Element[];
}

/**
 * Takes the markers out of what a write is about to replace, as Word does when it refreshes a bound control: those of a pair
 * round all of it, or reaching out of it, go outside, so that the pair is kept, round the new value; a pair on part of it
 * goes. A comment whose reference is replaced goes whole, on save, as with any deletion. What stands beside the paragraph
 * already is outside, and stays.
 *
 * The start goes before the control and the end after the control's paragraph, where Word's save has them; round a run-level
 * control both go beside it, and round a cell's paragraph beside that, neither measured. Returns what was lost, in words.
 */
export function liftMarkers(control: ContentControl, place: ValuePlace): string[] {
  const reading = readingOf(place.replaced);
  if (reading.markers.length === 0 && reading.references.size === 0) return [];
  const lost: string[] = [];
  const before: Element[] = [];
  const after: Element[] = [];
  const beside = place.list?.filter((item) => !place.replaced.includes(item)) ?? [];
  const besideAt = (item: Element): 'Start' | 'End' => (place.list!.indexOf(item) < place.list!.indexOf(place.paragraph!) ? 'Start' : 'End');
  const comments = (control.parentBody.package_ as { pendingCommentRemovals?: Set<number> } | undefined)?.pendingCommentRemovals;
  let story: Found[] | undefined;
  const take = ({ list, element }: Found): void => { const i = list.indexOf(element); if (i >= 0) list.splice(i, 1); };
  const loseComment = (id: string): void => {
    if (!Number.isInteger(Number(id))) return;
    comments?.add(Number(id));
    lost.push('a comment on it');
  };
  for (const id of reading.references) loseComment(id);

  const seen = new Set<string>();
  for (const marker of reading.markers) {
    const key = `${marker.kind} ${marker.id}`;
    if (seen.has(key)) { take(marker); continue; }       // its pair, done with the first, or another branch's copy
    seen.add(key);
    const same = (other: Found): boolean => other.kind === marker.kind && other.id === marker.id && other.edge !== marker.edge;
    const own = reading.markers.find(same);
    const partner = own ?? (story ??= readingOf([{ name: { namespaceURI: '', localPart: '' }, value: rootOf(control.sdt) } as unknown as Element]).markers)
      .find((other) => same(other) && other.element !== marker.element);
    take(marker);
    if (marker.kind === 'commentRange' && reading.references.has(marker.id)) continue;   // goes with its reference; its other half on save
    if (!partner) continue;                              // half of nothing already
    const [start, end] = marker.edge === 'Start' ? [marker, partner] : [partner, marker];
    // round all the text: where the half is in it, at its edge; where it is beside the paragraph, on its own side
    const atEdge = (half: Found, edge: 'Start' | 'End'): boolean => reading.markers.includes(half)
      ? half.at === (edge === 'Start' ? 0 : reading.total)
      : besideAt(half.element) === edge;
    const inside = own !== undefined || beside.includes(partner.element);
    if (inside && !(atEdge(start, 'Start') && atEdge(end, 'End'))) {
      if (!own) take({ ...partner, list: place.list! });
      if (marker.kind === 'commentRange') loseComment(marker.id);
      else if (marker.kind === 'bookmark') lost.push(`the bookmark ${JSON.stringify((start.element.value as wml.CTBookmark).name ?? marker.id)}, on part of it`);
      else if (marker.kind === 'perm') lost.push('an editing permission on part of it');
      continue;
    }
    for (const half of own ? [start, end] : [marker]) (half.edge === 'Start' ? before : after).push(half.element);
    if (own) take(own);
  }

  // where they go: Word's form for a block control (measured), beside the control or the cell's paragraph for the rest
  const block = place.paragraph !== undefined && place.list === control.content && control.form === 'Block';
  for (const marker of [...before, ...after]) {
    const value = marker.value as wml.CTMarkupRange;
    if (block) value.displacedByCustomXml = 'next'; else delete value.displacedByCustomXml;
  }
  const outer = (control.sdt as { PARENT?: object }).PARENT ?? (control.parentBody as Body).container;
  if (after.length > 0) {
    if (place.paragraph) {
      place.list!.splice(place.list!.indexOf(place.paragraph) + 1, 0, ...after);
      linkParents(after, place.owner!);
    } else {
      control.container.splice(indexBeside(control, true), 0, ...after);
      linkParents(after, outer);
    }
  }
  if (before.length > 0) {
    if (place.paragraph && !block) {
      place.list!.splice(place.list!.indexOf(place.paragraph), 0, ...before);
      linkParents(before, place.owner!);
    } else {
      control.container.splice(indexBeside(control, false), 0, ...before);
      linkParents(before, outer);
    }
  }
  return [...new Set(lost)];
}
