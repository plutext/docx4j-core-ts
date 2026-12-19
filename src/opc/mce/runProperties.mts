// An mc:AlternateContent in run properties, read on every read as Word 365 reads it (CR-034, the port of docx4j CR-091; the
// text extraction paper's section 7.18 option (a), D1). Word writes one in a w:rPr on every run holding an emoji, the run's
// w:rFonts twice, in a Choice requiring w16se and in a Fallback, and reads one in any run properties, for any property, by
// REQ-302's rule. The objects package's w:rPr has no place for it: the runtime would skip it (`part.skipped`, a save refused
// by CR-025's gate) and the readers would read neither branch. So it is read here, ahead of every other pass but the root's
// reading (D3), and each such element is replaced, where it stands, by the children of the branch REQ-302 selects. Every
// reader then meets plain properties, and a save writes them plainly, as Word's save does. Silent (D4), since every reader
// reads what Word reads and Word's save is the same. Every other mc:AlternateContent is left to the package's hook, kept at
// the default load (CR-010 phase 4).
//
// - Which branch: the first mc:Choice whose Requires prefixes all name namespaces in `UNDERSTOOD_NAMESPACES`, else the
//   mc:Fallback, decided where the element was written (`readInPlace`): check 86's N1, N3, N6, N9 and M1 require a prefix only
//   the outer element declares, and Word takes the inner Choice.
// - Nested: an element in the selected branch is resolved by the same rule, at any depth (D6, check 86's N1 to N11). One that
//   selects nothing gives nothing (N5), and its outer element's Fallback is not taken instead.
// - Nothing selected (Choices only, none understood): the element goes, with `mce.nothing_selected` (REQ-305, CR-029).
// - A property the branch gives twice is put once, at the later's place, a w:rFonts merged attribute by attribute with the
//   later's winning (D6, check 86's R1 to R7, P4 to P6, M2; docx4j CR-091 section 10.2, its round reparts-w1). In a run's, a
//   style's, the defaults' or a level's w:rPr the objects package's CR-022 reading would merge them as well; in a tracked
//   original (a w:rPrChange's w:rPr), which the model holds as a list, nothing else does (P6). The original's own items,
//   outside the element, are left as written, as docx4j leaves them.
// - A branch's w:rFonts is merged over one before the element, outside a tracked original: the objects package merges a run's
//   that way and keeps the later in a mark's, where this merges as docx4j CR-091 section 10.2 does (inferred there, symex4
//   having measured a run's).
//
// Every w:rPr in WordprocessingML's namespace: a run's, a mark's, a style's, `w:docDefaults`', a numbering level's, a control's,
// a tracked original's and a math run's (D2), in every branch of an mc:AlternateContent elsewhere, since the default load keeps
// and reads them all. A part whose root is not WordprocessingML's is left alone; a part with no mc:AlternateContent pays one
// walk.
import { UNDERSTOOD_NAMESPACES } from './understood.mjs';
import { MCE_NS, branchesOf, choiceUnderstood, isAlternateContent, nothingSelected, readInPlace, type McNothingSelectedWarning } from './preprocessor.mjs';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const isW = (node: Node | null, local: string): node is Element =>
  node !== null && node.nodeType === 1 && (node as Element).namespaceURI === W && (node as Element).localName === local;

/**
 * Replaces each mc:AlternateContent whose parent is a w:rPr by the children of the branch REQ-302 selects, over a part's DOM
 * (CR-034). Returns `mce.nothing_selected` for each element that selected nothing, which is removed; nothing else is said.
 */
export function resolveRunPropertiesAlternateContent(doc: Document, partName?: string): McNothingSelectedWarning[] {
  const root = doc.documentElement;
  if (!root || root.namespaceURI !== W) return [];
  const found = doc.getElementsByTagNameNS(MCE_NS, 'AlternateContent');
  if (found.length === 0) return [];
  // each w:rPr holding one, in document order: an outer one's resolution moves an inner one, still to come, out of its branch
  const holders = new Set<Element>();
  for (let i = 0; i < found.length; i++) {
    const parent = found.item(i)!.parentNode;
    if (isW(parent, 'rPr')) holders.add(parent);
  }
  const warnings: McNothingSelectedWarning[] = [];
  for (const rPr of holders) {
    // one in a branch an earlier resolution didn't select went with it
    if (inDocument(rPr, doc)) resolveIn(rPr, warnings, partName);
  }
  return warnings;
}

function inDocument(node: Node, doc: Document): boolean {
  for (let n: Node | null = node; n !== null; n = n.parentNode) if (n === doc) return true;
  return false;
}

/** Each mc:AlternateContent among a w:rPr's children replaced by its selected branch's content. */
function resolveIn(rPr: Element, warnings: McNothingSelectedWarning[], partName: string | undefined): void {
  const original = isW(rPr.parentNode, 'rPrChange');
  const elements: Element[] = [];
  for (let c = rPr.firstChild; c !== null; c = c.nextSibling) if (c.nodeType === 1 && isAlternateContent(c as Element)) elements.push(c as Element);
  for (const ac of elements) {
    const content = putOnce(selectedContent(ac, warnings, partName));
    if (!original) mergeFontsBefore(ac, content);
    for (const n of content) rPr.insertBefore(n, ac);
    rPr.removeChild(ac);
  }
}

/**
 * What an element reads as: its selected branch's children, each nested element among them replaced by what it reads as,
 * every choice made before anything moves. Nothing where nothing is selected.
 */
function selectedContent(ac: Element, warnings: McNothingSelectedWarning[], partName: string | undefined): Node[] {
  const { choices, fallback } = branchesOf(ac);
  const branch = choices.find((c) => choiceUnderstood(c, UNDERSTOOD_NAMESPACES)) ?? fallback;
  if (branch === undefined) {
    if (choices.length > 0) warnings.push(nothingSelected(ac, choices, true, false, partName));
    return [];
  }
  // a w:rPrChange in the branch may hold an element whose Choice requires a prefix declared out here
  readInPlace(branch);
  const out: Node[] = [];
  for (let c = branch.firstChild; c !== null; c = c.nextSibling) {
    if (c.nodeType === 1 && isAlternateContent(c as Element)) out.push(...selectedContent(c as Element, warnings, partName));
    else out.push(c);
  }
  return out;
}

/** A property given more than once put once, at the later's place; a w:rFonts given the earlier's attributes the later lacks. */
function putOnce(nodes: Node[]): Node[] {
  const kept = new Map<string, Element>();
  const out: Node[] = [];
  for (let i = nodes.length - 1; i >= 0; i--) {
    const node = nodes[i];
    if (node.nodeType !== 1) {
      out.push(node);
      continue;
    }
    const e = node as Element;
    const key = `{${e.namespaceURI ?? ''}}${e.localName}`;
    const later = kept.get(key);
    if (later === undefined) {
      kept.set(key, e);
      out.push(e);
    } else if (isW(e, 'rFonts')) {
      mergeAttributes(e, later);
    }
  }
  return out.reverse();
}

/** A branch's w:rFonts given the attributes it lacks from each w:rFonts before the element, nearest first, those then gone. */
function mergeFontsBefore(ac: Element, content: Node[]): void {
  const fonts = content.find((n): n is Element => isW(n, 'rFonts'));
  if (fonts === undefined) return;
  for (let c = ac.previousSibling; c !== null;) {
    const previous = c.previousSibling;
    if (isW(c, 'rFonts')) {
      mergeAttributes(c, fonts);
      c.parentNode!.removeChild(c);
    }
    c = previous;
  }
}

function mergeAttributes(from: Element, into: Element): void {
  for (let i = 0; i < from.attributes.length; i++) {
    const a = from.attributes.item(i)!;
    if (a.name === 'xmlns' || a.prefix === 'xmlns') continue;
    if (!into.hasAttributeNS(a.namespaceURI, a.localName)) into.setAttributeNS(a.namespaceURI, a.name, a.value);
  }
}
