// CR-002 phase E, section 3.5: Word.XmlMapping over w:dataBinding (CTDataBinding), the link
// between a content control and a node of a custom XML part. A view, as everything else here is:
// the w:sdtPr is the state.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import * as el from '@docx4j/generated-objects-ts/el/org_docx4j_wml';
import * as w15el from '@docx4j/generated-objects-ts/el/org_docx4j_w15';
import { sdtProperty } from '@docx4j/generated-objects-ts/builders/wml';
import type { Element } from '../content/tree.mjs';
import { holdsOneParagraph, type ContentControl } from '../content/ContentControl.mjs';
import { CONTAINER_KINDS, holdsRowOrCells, roundRowOrCells } from '../content/boundShapes.mjs';
import { NotSupportedError } from '../../office-js/errors.mjs';
import type { CustomXmlPart, CustomXmlNode } from './CustomXmlPart.mjs';
import { canonicalXPathOf } from './xpath.mjs';
import { applyBindingTo, holdsFlatOpc } from './bindings.mjs';
import { isPropertiesStoreItem, normaliseStoreItemId, type StoreItemResolution } from './storeItems.mjs';

/** The Word 2012 (w15) namespace; not imported from `ContentControl`, which imports this module. */
const W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml';
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** What `XmlMapping` needs of `pkg.customXmlParts`, so that this module does not import the package. */
export interface CustomXmlPartLookup {
  readonly items: CustomXmlPart[];
  getItem(id: string): CustomXmlPart | undefined;
  /** The part a binding is evaluated against: named by its ID, else the one its XPath fits (CR-020). */
  resolveStoreItem(storeItemID: string, xpath: string, prefixMappings?: string): StoreItemResolution<CustomXmlPart> | undefined;
}

/**
 * A subset of Office JS `Word.XmlMapping`: the content control's data binding, `w:dataBinding`
 * (or, on a rich text control or a repeating section, the `w15:dataBinding` Word writes there,
 * which is what `setMapping` writes on one: CR-002 section 40). `customXmlPart` is the part the
 * binding is evaluated against, the one its `w:storeItemID` names or, where that names none, the
 * one its XPath fits, as Word repairs it (CR-020); `customXmlNode` and `isMapped` evaluate the
 * XPath there now, so they need the parts parsed and the XPath engine warm (`await
 * pkg.customXmlParts.load()` once, CR-002 section 3.6).
 */
export class XmlMapping {
  constructor(
    /** The control this mapping belongs to. */
    readonly contentControl: ContentControl,
    private readonly lookup: CustomXmlPartLookup | undefined,
  ) {}

  /** The `w:dataBinding` value, or undefined when the control has none (extension). */
  get dataBinding(): wml.CTDataBinding | undefined {
    const pr = this.contentControl.sdt.sdtPr;
    // Word 2013 writes `w15:dataBinding` on a repeating section and on a rich-text control bound
    // to a container; everywhere else the binding is `w:dataBinding`. Both are CT_DataBinding.
    const item = sdtProperty(pr, 'dataBinding') ?? sdtProperty(pr, 'dataBinding', W15_NS);
    return item?.value as wml.CTDataBinding | undefined;
  }

  /**
   * Whether the binding names a node, as Office JS reports it (CR-020 D8, check 73b: a control bound to its part by ID
   * with an XPath that selects nothing is not mapped): the node the XPath selects in the part the binding resolves to, so
   * a stale `w:storeItemID` no part fits is not mapped either. A binding to the core or application properties, which are
   * not custom XML parts here, is mapped. `dataBinding` says whether the control carries a binding at all.
   */
  get isMapped(): boolean {
    const binding = this.dataBinding;
    if (!binding) return false;
    if (isPropertiesStoreItem(binding.storeItemID ?? '')) return true;
    return this.customXmlNode !== undefined;
  }

  get xpath(): string {
    return this.dataBinding?.xpath ?? '';
  }

  get prefixMappings(): string {
    return this.dataBinding?.prefixMappings ?? '';
  }

  /**
   * `w:storeItemID`, the itemID of the custom XML part, as stored (extension: Office JS reports the part). A stale ID stays
   * as it is until `applyBindings` writes the resolved part's back, as Word's save does (CR-020 D2 and D3).
   */
  get storeItemID(): string {
    return this.dataBinding?.storeItemID ?? '';
  }

  /**
   * The part the binding is evaluated against: the one its `w:storeItemID` names, else the one its XPath fits, as Word
   * binds it (CR-020; check 73b: Office JS's `customXmlPart` for a stale ID is the part Word repaired it to).
   */
  get customXmlPart(): CustomXmlPart | undefined {
    return this.resolution?.part;
  }

  /** The node the XPath selects now, or undefined when it selects nothing. */
  get customXmlNode(): CustomXmlNode | undefined {
    const part = this.customXmlPart;
    const binding = this.dataBinding;
    if (!part || !binding) return undefined;
    return part.selectSingleNode(binding.xpath, binding.prefixMappings);
  }

  /** @internal How the binding resolves (CR-020): its part, and whether that is Word's repair of a stale ID. */
  get resolution(): StoreItemResolution<CustomXmlPart> | undefined {
    const binding = this.dataBinding;
    if (!binding?.storeItemID) return undefined;
    return this.lookup?.resolveStoreItem(binding.storeItemID, binding.xpath, binding.prefixMappings);
  }

  /**
   * @internal Writes a part's ID over a stale `w:storeItemID`, in `w:dataBinding` and `w15:dataBinding` alike, as Word's
   * save writes the part it repaired the binding to (CR-020 D2): `applyBindings`' write-back, never a reader's.
   */
  repairStoreItemID(stale: string, id: string): void {
    const key = normaliseStoreItemId(stale);
    for (const item of (this.contentControl.sdt.sdtPr?.rPrOrAliasOrLock ?? []) as Element[]) {
      if (item.name.localPart !== 'dataBinding') continue;
      const binding = item.value as wml.CTDataBinding;
      if (normaliseStoreItemId(binding.storeItemID ?? '') === key) binding.storeItemID = id;
    }
  }

  /**
   * Binds the control to what the XPath selects, as Word's own mapping does: the part is the one
   * given, else the one the control is already bound to, else the first custom XML part (the
   * built-in property stores last) in which the XPath selects a node. Returns false and changes
   * nothing when nothing is selected, which is what Word reports. **The node's value then goes into
   * the control**, whatever text it held: Office JS's `setMapping` on a plain text control holding
   * "quick brown", on an empty one and on one already holding the value, and Word's XML Mapping
   * Pane mapping an existing control, each showed the node's "Ann" and left the part unchanged
   * (`test/README.md` check 34, 2026-10-03; CR-002 section 39). Before, only the binding was
   * written and the values stayed apart until `applyBindings`. A rich-text control of several paragraphs, bound by
   * `w15:dataBinding`, is left one, as the pane leaves it (check 35, 1b) and as Word shows it on open (section 73).
   *
   * A control holding another content control is refused with nothing changed (section 75): Word shows the value in place of
   * what a bound control holds. A repeating section takes one, and so does rich text mapped to a node holding a whole document.
   */
  setMapping(xpath: string, prefixMappings?: string, part?: CustomXmlPart): boolean {
    const candidates = part ? [part] : this.candidates();
    for (const candidate of candidates) {
      const node = candidate.selectSingleNode(xpath, prefixMappings);
      if (!node) continue;
      this.write(xpath, prefixMappings ?? '', candidate.id, node.text);
      applyBindingTo(this.contentControl);
      return true;
    }
    return false;
  }

  /** Binds to a node: its canonical XPath and the prefixes that path needs, as Word writes them; the node's value goes into the control (check 34). */
  setMappingByNode(node: CustomXmlNode): boolean {
    const { xpath, prefixMappings } = canonicalXPathOf(node.node);
    this.write(xpath, prefixMappings, node.ownerPart.id, node.text);
    applyBindingTo(this.contentControl);
    return true;
  }

  /**
   * Removes the binding (`w:dataBinding` and `w15:dataBinding`); the control keeps the content it shows. A plain-text control
   * round a table row, several cells or a table of more than one loses its `w:text` too: Word repairs a file holding one
   * whether or not it is bound, and opens a rich-text one (CR-002 section 73; docx4j-python's rounds cr049-w1 and cr049-w2).
   */
  delete(): void {
    this.contentControl.removeProperty('dataBinding', W_NS);
    this.contentControl.removeProperty('dataBinding', W15_NS);
    if (holdsRowOrCells(this.contentControl)) this.contentControl.removeProperty('text', W_NS);
  }

  /**
   * Whether the control's binding is `w15:dataBinding`, as Word 2013 and later write it: on a rich
   * text control (one with `w:richText`, or with no kind element at all) and on a repeating
   * section. `w:dataBinding` on a rich text control makes it a plain text control to Word 15 and
   * Word 2010 alike - shown from its node on open, given `<w:text/>` on saving, an edit written
   * back as text (`test/README.md` check 35, 1f; CR-002 section 40).
   */
  get usesW15(): boolean {
    const type = this.contentControl.type;
    return type === 'RichText' || type === 'RepeatingSection';
  }

  /** Writes the binding in the element the control's kind takes, replacing one in the other namespace where it stood. */
  private write(xpath: string, prefixMappings: string, storeItemID: string, value: string): void {
    const binding: wml.CTDataBinding = { TYPE_NAME: 'org_docx4j_wml.CTDataBinding', xpath, storeItemID };
    if (prefixMappings !== '') binding.prefixMappings = prefixMappings;
    const w15 = this.usesW15;
    // Word reads a control bound by w:dataBinding as plain text, which can't hold a row, several cells or a second paragraph:
    // binding one that does is refused before anything changes, since Word couldn't open the file (CR-002 sections 61.6 and
    // 73; check 56; docx4j-python's rounds). w15:dataBinding, Word's rich-text binding, may hold blocks, but round a row or
    // several cells nothing here, nor in docx4j, fills or reads one, so it is refused there too.
    const control = this.contentControl;
    if (!CONTAINER_KINDS.has(control.type)) {
      const round = roundRowOrCells(control);
      if (round) {
        throw new NotSupportedError('XmlMapping', 'setMapping', `this content control is round ${round === 'row' ? 'a table row' : 'several table cells'}, and Word `
          + "can't open a file with such a control bound without repairing it, which loses the cells' text (CR-002 section 73); "
          + 'put a content control in each cell, or round one cell, and bind that');
      }
      if (!w15 && (control.form === 'Block' || control.form === 'Cell') && !holdsOneParagraph(control)) {
        const block = control.form === 'Block';
        throw new NotSupportedError('XmlMapping', 'setMapping', `this ${block ? 'block content control' : 'cell content control'} holds more than one paragraph, and a control `
          + `bound by w:dataBinding is plain text to Word, which can't open a file where one holds more (CR-002 section ${block ? '61, check 56' : '73'}); `
          + 'leave it one paragraph first');
      }
      if (control.type !== 'Picture' && control.contentControls.length > 0 && !(w15 && holdsFlatOpc(value))) {
        throw new NotSupportedError('XmlMapping', 'setMapping', 'this content control holds another, and Word shows the value in place of what a bound control holds: '
          + `${w15 ? 'it drops the inner control when it opens the file' : "it can't open a file with one without repairing it, which deletes the inner control"} `
          + '(CR-002 section 75); bind the controls inside it instead');
      }
    }
    const element = (w15 ? w15el.dataBinding(binding) : el.dataBinding(binding)) as Element;
    const items = this.contentControl.sdt.sdtPr?.rPrOrAliasOrLock as Element[] | undefined;
    const other = w15 ? W_NS : W15_NS;
    const at = items?.findIndex((i) => i.name.localPart === 'dataBinding' && i.name.namespaceURI === other) ?? -1;
    if (items && at >= 0) {
      if (items.some((i) => i.name.localPart === 'dataBinding' && i.name.namespaceURI === element.name.namespaceURI)) items.splice(at, 1);
      else items[at] = element;
    }
    // putProperty also lists w15 in the part's mc:Ignorable when the element is a w15 one
    this.contentControl.putProperty(element);
  }

  /** The parts to try, the customer's data before Word's property stores. */
  private candidates(): CustomXmlPart[] {
    const current = this.customXmlPart;
    const all = this.lookup?.items ?? [];
    const rest = all.filter((p) => p !== current);
    return [...(current ? [current] : []), ...rest.filter((p) => !p.builtIn), ...rest.filter((p) => p.builtIn)];
  }
}
