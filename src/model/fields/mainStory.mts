// CR-012 phase 5a: what a field reads off the main story: its words and characters (NUMWORDS, NUMCHARS), the note a
// bookmark holds a reference to (NOTEREF) and the list numbers (LISTNUM, AUTONUM, AUTONUMLGL, AUTONUMOUT). docx4j's
// org.docx4j.model.fields.FieldSources and ListNumbers (its CR-067 phases 1 and 3, measured against Word 365).
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import { runItemsOf } from '@docx4j/generated-objects-ts/builders/wml';
import { type Element, childrenOf } from '../content/tree.mjs';
import { formatterFor } from '../listnumbering/formats.mjs';
import type { PropertyResolver } from '../properties/PropertyResolver.mjs';
import { FieldInstruction } from './FieldInstruction.mjs';
import { isWhitespace, parseIntJava, trimJava } from './javaText.mjs';

const AC = 'org_docx4j_mce.AlternateContent';

/**
 * The main story's items in document order: `visit` for each, by its element's name, false to leave out what it holds; a
 * kept `mc:AlternateContent`'s selected branch. A drawing's text box is no part of the story. `left` as each item visited
 * and entered ends.
 */
function walkStory(items: readonly Element[] | undefined, visit: (name: string, value: object) => boolean, left?: (name: string) => void): void {
  for (const item of items ?? []) {
    const value = item.value as (object & { TYPE_NAME?: string }) | undefined;
    if (typeof value !== 'object' || value === null) continue;
    const name = item.name?.localPart ?? '';
    if (!visit(name, value)) continue;
    const type = value.TYPE_NAME ?? '';
    if (type === AC || type.startsWith('org_docx4j_wml.')) {
      walkStory((childrenOf(value, 'read') ?? runItemsOf(value)) as Element[] | undefined, visit, left);
    }
    left?.(name);
  }
}

/** What holds a story whole: a complex field begins and ends in one. */
const STORY_ROOTS = new Set(['org_docx4j_wml.Body', 'org_docx4j_wml.Hdr', 'org_docx4j_wml.Ftr', 'org_docx4j_wml.CTFtnEdn', 'org_docx4j_wml.Comments.Comment',
  'org_docx4j_wml.CTTxbxContent']);

/** The items of the story an object is in, or is: found through its parents; undefined for one in no story. */
export function storyItemsOf(v: unknown): Element[] | undefined {
  type Node = { TYPE_NAME?: string; PARENT?: unknown; content?: Element[]; body?: unknown };
  for (let o = v as Node | undefined; typeof o === 'object' && o !== null; o = o.PARENT as Node | undefined) {
    if (o.TYPE_NAME === 'org_docx4j_wml.Document') return (o.body as Node | undefined)?.content;
    if (STORY_ROOTS.has(o.TYPE_NAME ?? '')) return o.content;
  }
  return undefined;
}

/**
 * The `w:fldChar`s that begin a field the story doesn't end: each end closes the last field still open (CR-012 section
 * 36.9). `accepted`: as Accept All leaves the story, without the field characters tracked as deleted.
 */
export function noEnds(content: readonly Element[] | undefined, accepted = false): Set<object> {
  const open: object[] = [];
  walkStory(content, (name, value) => {
    if (accepted && GONE.has(name)) return false;
    if (name !== 'fldChar') return accepted || name !== 'fldSimple';   // the list numbers don't look inside a simple field
    const type = (value as wml.FldChar).fldCharType;
    if (type === 'begin') open.push(value);
    else if (type === 'end') open.pop();
    return true;
  });
  return new Set(open);
}

/** Text the story doesn't have: what is tracked as deleted or moved away. */
const GONE = new Set(['del', 'moveFrom']);

/** The main story's words (runs of anything but white space) and characters without spaces, as NUMWORDS and NUMCHARS show them. */
export function storyCounts(content: readonly Element[] | undefined): { words: number; characters: number } {
  let story = '';
  walkStory(content, (name, value) => {
    if (GONE.has(name)) return false;
    if (name === 't') story += (value as wml.Text).value ?? '';
    else if (name === 'br' || name === 'tab') story += ' ';            // a break or a tab separates words as a space does
    return true;
  }, (name) => {
    if (name === 'p') story += '\n';
  });
  let words = 0;
  let characters = 0;
  let inWord = false;
  for (let i = 0; i < story.length; i++) {
    const space = isWhitespace(story[i]!);
    if (!space) {
      characters++;
      if (!inWord) words++;
    }
    inWord = !space;
  }
  return { words, characters };
}

/**
 * The number of the footnote or endnote whose reference each bookmark holds, by the bookmark's name in lower case: counted
 * in document order per kind, a reference with a custom mark not counted.
 */
export function noteNumbers(content: readonly Element[] | undefined): Map<string, string> {
  const out = new Map<string, string>();
  const open = new Map<string, string>();
  const counts = { footnoteReference: 0, endnoteReference: 0 };
  walkStory(content, (name, value) => {
    if (GONE.has(name)) return false;
    if (name === 'bookmarkStart') {
      const b = value as wml.CTBookmark;
      if (b.name !== undefined) open.set(String(b.id), b.name.toLowerCase());
    } else if (name === 'bookmarkEnd') {
      open.delete(String((value as wml.CTMarkupRange).id));
    } else if (name === 'footnoteReference' || name === 'endnoteReference') {
      const ref = value as wml.CTFtnEdnRef;
      if (!(Number(ref.id) > 0)) return false;                         // a separator's
      if (ref.customMarkFollows !== true) counts[name]++;
      for (const bookmark of open.values()) if (!out.has(bookmark)) out.set(bookmark, String(counts[name]));
    }
    return true;
  });
  return out;
}

// --- the list numbers ---------------------------------------------------------------------------------

const LIST_NUMBERS = new Set(['LISTNUM', 'AUTONUM', 'AUTONUMLGL', 'AUTONUMOUT']);

/** Whether the field is one Word paints a number for and never stores: LISTNUM, AUTONUM, AUTONUMLGL, AUTONUMOUT. */
export function isListNumber(name: string | undefined): boolean {
  return name !== undefined && LIST_NUMBERS.has(name);
}

type Form = 'd' | 'a' | 'A' | 'i' | 'I';
type Pattern = readonly [before: string, form: Form, after: string];
const NUMBER_DEFAULT: readonly Pattern[] = [['', 'd', ')'], ['', 'a', ')'], ['', 'i', ')'], ['(', 'd', ')'], ['(', 'a', ')'], ['(', 'i', ')'],
  ['', 'd', '.'], ['', 'a', '.'], ['', 'i', '.']];
const OUTLINE_DEFAULT: readonly Pattern[] = [['', 'I', '.'], ['', 'A', '.'], ['', 'd', '.'], ['', 'a', ')'], ['(', 'd', ')'], ['(', 'a', ')'],
  ['(', 'i', ')'], ['(', 'a', ')'], ['(', 'i', ')']];
const FORMS = { a: 'lowerLetter', A: 'upperLetter', i: 'lowerRoman', I: 'upperRoman' } as const;

/** A count in a pattern; a count the form can't express (0 as a letter) throws, as docx4j's does, and the field keeps its cached result. */
function inPattern([before, form, after]: Pattern, n: number): string {
  return before + (form === 'd' ? String(n) : formatterFor(FORMS[form])!(n)) + after;
}

const HEADING_NAME = /^heading ?([1-9])$/;

/**
 * The numbers Word paints for LISTNUM, AUTONUM, AUTONUMLGL and AUTONUMOUT, which depend on every such field before them:
 * computed for the main story as a whole, and looked up by the field's node (its `w:fldSimple`, or the `w:fldChar` that
 * begins it).
 *
 * LISTNUM's three named lists (NumberDefault, LegalDefault, OutlineDefault) share one set of nine level counters; a level
 * started under a parent that has not counted gives the parent 1; counting a level resets the deeper ones; the level is
 * `\l`, else the paragraph's heading level, else the level after the nearest heading before it, else 1. The AUTONUM family
 * shares a second set, one counter per heading level and one for body text.
 */
export class ListNumbers {
  private readonly results: (string | undefined)[] = [];
  private readonly ordinals = new Map<object, number>();
  private next = 0;
  private readonly list = new Array<number>(10).fill(0);
  private readonly auto = new Array<number>(11).fill(0);
  private lastHeading = 0;

  constructor(content: readonly Element[] | undefined, private readonly resolver: PropertyResolver | undefined) {
    let level = 0;
    let depth = 0;
    let instr: string | undefined;
    let begin: object | undefined;
    const unended = noEnds(content);
    const end = (): void => {
      if (instr !== undefined) this.record(begin!, instr, level);
      instr = undefined;
    };
    walkStory(content, (name, value) => {
      if (name === 'p') {
        level = this.levelOf(value as wml.P);
        if (level > 0) this.lastHeading = level;
      } else if (name === 'fldSimple') {
        if (depth === 0) this.record(value, (value as wml.CTSimpleField).instr, level);
        return false;
      } else if (name === 'fldChar') {
        if (unended.has(value)) return true;                           // no field, so nothing after it is in one
        const type = (value as wml.FldChar).fldCharType;
        if (type === 'begin' && ++depth === 1) {
          instr = '';
          begin = value;
        } else if (type === 'separate') {
          if (depth === 1) end();
        } else if (type === 'end' && depth > 0) {
          if (depth === 1) end();
          depth--;
        }
      } else if (depth === 1 && instr !== undefined) {
        if (name === 'instrText') instr += (value as wml.Text).value ?? '';
        else if (name === 'cr' || name === 'br') instr += '\n';
      }
      return true;
    });
  }

  /** The number of the field the node begins, else, for a node the story doesn't hold, the next in document order. */
  of(node: object | undefined): string | undefined {
    const at = node === undefined ? undefined : this.ordinals.get(node);
    return this.results[at ?? this.next++];
  }

  private record(node: object, instr: string | undefined, paragraphLevel: number): void {
    const instruction = FieldInstruction.parse(instr);
    if (!isListNumber(instruction.name)) return;
    this.ordinals.set(node, this.results.length);
    let value: string | undefined;
    try {
      value = instruction.name === 'LISTNUM' ? this.listNumber(instruction, paragraphLevel) : this.autoNumber(instruction, paragraphLevel);
    } catch {
      value = undefined;
    }
    this.results.push(value);
  }

  private listNumber(instruction: FieldInstruction, paragraphLevel: number): string {
    const { list } = this;
    const switchOf = (name: string): number | undefined => parseIntJava(trimJava(instruction.switchValue(name) ?? ''));
    let level = switchOf('\\l') ?? 0;
    if (level < 1) level = paragraphLevel > 0 ? paragraphLevel : this.lastHeading + 1;
    level = Math.max(1, Math.min(9, level));
    for (let k = 1; k < level; k++) if (list[k] === 0) list[k] = 1;   // the implicit parents
    const start = switchOf('\\s') ?? -1;
    list[level] = start >= 0 ? start : list[level]! + 1;
    list.fill(0, level + 1);
    const name = (instruction.argument ?? '').toLowerCase();
    if (name === 'legaldefault') return `${list.slice(1, level + 1).join('.')}.`;
    return inPattern((name === 'outlinedefault' ? OUTLINE_DEFAULT : NUMBER_DEFAULT)[level - 1]!, list[level]!);
  }

  private autoNumber(instruction: FieldInstruction, paragraphLevel: number): string {
    const { auto } = this;
    const level = paragraphLevel > 0 ? paragraphLevel : 10;
    auto[level]!++;
    auto.fill(0, level + 1);
    if (instruction.name === 'AUTONUMLGL') {
      return auto.slice(1, level + 1).filter((n) => n !== 0).join('.') + (instruction.hasSwitch('\\e') ? '' : '.');
    }
    if (instruction.name === 'AUTONUMOUT' && level <= 9) return inPattern(OUTLINE_DEFAULT[level - 1]!, auto[level]!);
    return `${auto[level]}${instruction.switchValue('\\s') ?? '.'}`;
  }

  /** The paragraph's heading level (1 to 9), 0 for body text: its effective outline level, else the number in its style's name or id. */
  private levelOf(p: wml.P): number {
    if (!p.pPr) return 0;
    try {
      const outline = this.resolver?.getEffectivePPr(p.pPr)?.outlineLvl?.val;
      if (outline !== undefined && outline !== null) return Number(outline) >= 0 && Number(outline) < 9 ? Number(outline) + 1 : 0;
    } catch {
      // not resolved: by the style's name
    }
    const id = p.pPr.pStyle?.val;
    if (id === undefined) return 0;
    const name = this.resolver?.getStyle(id)?.name?.val ?? id;
    const m = HEADING_NAME.exec(name.toLowerCase()) ?? HEADING_NAME.exec(id.toLowerCase());
    return m ? Number(m[1]) : 0;
  }
}
