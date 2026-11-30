// CR-036: the inspector's view of XML (docx4j's InspectXml, CR-050): a part's DOM, each element's canonical path (WD
// Table 9.1), and the walk's small helpers. A typed part is marshalled once (CR-036 D3), each element linked to the
// object it was marshalled from, so that the text model's selection of a branch and its addresses can be found for the
// stored element (phase 2).
import { marshalNode, type Jsonix } from '@docx4j/generated-objects-ts';
import { parseXml, decodeXmlText } from '../../xml/dom.mjs';
import { InspectStop, InspectReason, type InspectRun } from './InspectRun.mjs';

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
export const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
export const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
export const DSP = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
export const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
export const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
export const V = 'urn:schemas-microsoft-com:vml';
export const O = 'urn:schemas-microsoft-com:office:office';
export const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
export const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
export const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
/** `adec:decorative`'s namespace: a picture marked decorative (no description needed). */
export const DECORATIVE = 'http://schemas.microsoft.com/office/drawing/2017/decorative';
/** A custom XML properties part's namespace (`ds:itemID`). */
export const CUSTOM_XML = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
/** Word 365's SVG picture (`asvg:svgBlip`) beside its raster copy. */
export const ASVG = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';
export const SVG = 'http://www.w3.org/2000/svg';

/** The canonical prefixes (WD Table 9.1), by namespace. */
const PREFIX = new Map<string, string>([
  [W, 'w'], [R, 'r'], [REL, 'rel'], [WP, 'wp'], [A, 'a'], [PIC, 'pic'], [C, 'c'], [DGM, 'dgm'], [WPS, 'wps'],
  ['http://schemas.microsoft.com/office/word/2010/wordprocessingGroup', 'wpg'], [MC, 'mc'], [V, 'v'], [O, 'o'],
  ['urn:schemas-microsoft-com:office:word', 'w10'], [W14, 'w14'], [W15, 'w15'], [M, 'm'], [X, 'x'], [P, 'p'],
  ['http://schemas.openxmlformats.org/package/2006/metadata/core-properties', 'cp'], ['http://purl.org/dc/elements/1.1/', 'dc'],
  ['http://purl.org/dc/terms/', 'dcterms'], ['http://schemas.openxmlformats.org/officeDocument/2006/extended-properties', 'ep'],
  ['http://schemas.openxmlformats.org/officeDocument/2006/custom-properties', 'op'],
  ['http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes', 'vt'], ['http://schemas.microsoft.com/office/2006/xmlPackage', 'pkg'],
]);

const ELEMENT = 1;

function localNameOf(e: Element): string {
  return e.localName ?? e.tagName;
}

/** An element's step name: its canonical prefix and local name, else the namespace name in place of a prefix. */
export function qname(e: Element): string {
  const ns = e.namespaceURI;
  const local = localNameOf(e);
  if (ns === null || ns === '') return local;
  return `${PREFIX.get(ns) ?? ns}:${local}`;
}

export function is(n: Node | null | undefined, ns: string, local: string): n is Element {
  return n !== null && n !== undefined && n.nodeType === ELEMENT && (n as Element).namespaceURI === ns && (n as Element).localName === local;
}

function same(a: Element, b: Element): boolean {
  return (a.namespaceURI ?? null) === (b.namespaceURI ?? null) && localNameOf(a) === localNameOf(b);
}

/** The canonical paths of one document's elements, each worked out once. */
export class Paths {
  private readonly paths = new Map<Element, string>();

  of(e: Element): string {
    const known = this.paths.get(e);
    if (known !== undefined) return known;
    const parent = e.parentNode;
    let p: string;
    if (parent !== null && parent.nodeType === ELEMENT) {
      let n = 1;
      for (let s = parent.firstChild; s !== null && s !== e; s = s.nextSibling) {
        if (s.nodeType === ELEMENT && same(s as Element, e)) n++;
      }
      p = `${this.of(parent as Element)}/${qname(e)}[${n}]`;
    } else {
      p = `/${qname(e)}[1]`;
    }
    this.paths.set(e, p);
    return p;
  }
}

// --- navigation (lxml's find, findall, iter) ---------------------------------------------------------

export function parent(e: Element): Element | undefined {
  const p = e.parentNode;
  return p !== null && p.nodeType === ELEMENT ? (p as Element) : undefined;
}

/** The nearest ancestor (not the element itself) of any of these names (`ns, local` pairs), or undefined. */
export function ancestor(e: Element, ...names: string[]): Element | undefined {
  for (let a = parent(e); a !== undefined; a = parent(a)) {
    for (let i = 0; i < names.length; i += 2) if (is(a, names[i]!, names[i + 1]!)) return a;
  }
  return undefined;
}

/** An element's text content (a `w:t`'s text); empty for none. */
export function textOf(e: Element | undefined): string {
  return e === undefined ? '' : e.textContent ?? '';
}

/** The first child element of this name, or undefined. */
export function child(e: Element | undefined, ns: string, local: string): Element | undefined {
  if (e === undefined) return undefined;
  for (let c = e.firstChild; c !== null; c = c.nextSibling) if (is(c, ns, local)) return c;
  return undefined;
}

/** The child elements of this name; every child element without one. */
export function children(e: Element | undefined, ns?: string, local?: string): Element[] {
  const out: Element[] = [];
  if (e === undefined) return out;
  for (let c = e.firstChild; c !== null; c = c.nextSibling) {
    if (c.nodeType !== ELEMENT) continue;
    if (ns === undefined || is(c, ns, local!)) out.push(c as Element);
  }
  return out;
}

/** The element and its descendants of any of these names (`ns, local` pairs), in document order; every element without. */
export function iter(root: Element | undefined, ...names: string[]): Element[] {
  const out: Element[] = [];
  if (root === undefined) return out;
  const stack: Node[] = [root];
  while (stack.length > 0) {
    const n = stack.pop()!;
    if (n.nodeType !== ELEMENT) continue;
    const e = n as Element;
    if (names.length === 0) out.push(e);
    else for (let i = 0; i < names.length; i += 2) if (is(e, names[i]!, names[i + 1]!)) { out.push(e); break; }
    for (let c = e.lastChild; c !== null; c = c.previousSibling) if (c.nodeType === ELEMENT) stack.push(c);
  }
  return out;
}

/** The first element of these names at or below `root`, in document order, or undefined. */
export function first(root: Element | undefined, ...names: string[]): Element | undefined {
  return iter(root, ...names)[0];
}

/** An attribute's value, or undefined where it is absent. */
export function attr(e: Element | undefined, ns: string | null, local: string): string | undefined {
  if (e === undefined) return undefined;
  if (ns === null) return e.hasAttribute(local) ? e.getAttribute(local) ?? undefined : undefined;
  return e.hasAttributeNS(ns, local) ? e.getAttributeNS(ns, local) ?? undefined : undefined;
}

/** `w:`'s attribute. */
export function w(e: Element | undefined, local: string): string | undefined {
  return attr(e, W, local);
}

/** An on/off value as Word 365 reads it: off for exactly `false`, `off` or `0` (docx4j's `OnOffAdapter.read`, CR-060). */
export function readOnOff(v: string): boolean {
  return !(v === 'false' || v === 'off' || v === '0');
}

/** An ST_OnOff element's value: undefined where the element is absent; on unless its attribute is exactly 0, false or off. */
export function on(e: Element | undefined, ns: string | null = W, local = 'val'): boolean | undefined {
  if (e === undefined) return undefined;
  const v = attr(e, ns, local);
  return v === undefined || readOnOff(v);
}

export function isOn(e: Element | undefined): boolean {
  return on(e) === true;
}

/** Every text node's value at or below an element, in document order (lxml's `itertext`). */
export function texts(e: Node): string[] {
  const out: string[] = [];
  const stack: Node[] = [e];
  while (stack.length > 0) {
    const n = stack.pop()!;
    if (n.nodeType === 3 || n.nodeType === 4) out.push(n.nodeValue ?? '');
    for (let c = n.lastChild; c !== null; c = c.previousSibling) stack.push(c);
  }
  return out;
}

// --- a part's DOM -----------------------------------------------------------------------------------

/** A part's DOM, the number of its elements, and the tree object each element was marshalled from. */
export class Dom {
  readonly paths = new Paths();

  constructor(readonly root: Element | undefined, readonly objects: WeakMap<Element, unknown>, readonly elements: number) {}

  /** A DOM held already (an XML part, a custom XML part): its elements counted, nothing linked. */
  static of(doc: Document | undefined): Dom {
    const root = doc?.documentElement ?? undefined;
    return new Dom(root, new WeakMap(), root === undefined ? 0 : iter(root).length);
  }

  /** Bytes parsed as XML; a DOCTYPE is read by this package's reader, never fetching (CR-033). */
  static parse(bytes: Uint8Array): Dom {
    return Dom.of(parseXml(decodeXmlText(bytes)));
  }
}

/** The element budget, spent while marshalling. */
class Budget extends Error {}

/**
 * A typed tree marshalled through the objects facade into a DOM, each element linked to the object it was marshalled
 * from (`onElement`, CR-006's binder): run properties as stored, not normalised, and no report callbacks, so that the
 * inspector's own marshal reports nothing its findings report (WD's Integers NOTE, docx4j CR-066 D14). The objects
 * reported are counted against the element budget as they come, so a part far past it stops the marshal.
 */
export async function marshal(element: Jsonix.TypedNamedValue<unknown>, run: InspectRun,
  objects: WeakMap<Element, unknown> = new WeakMap()): Promise<Dom> {
  const allowed = run.limits.maxElements - run.elements;
  let reported = 0;
  let root: Element;
  try {
    root = await marshalNode(element as Jsonix.TypedNamedValue, {
      normaliseOnSave: false,
      onElement: (node: unknown, value: unknown) => {
        if (++reported > allowed) throw new Budget();
        if (typeof node === 'object' && node !== null && (node as Node).nodeType === ELEMENT) objects.set(node as Element, value);
      },
    });
  } catch (e) {
    if (e instanceof Budget) throw new InspectStop(InspectReason.LIMIT_ELEMENTS);
    throw e;
  }
  return new Dom(root, objects, iter(root).length);
}
