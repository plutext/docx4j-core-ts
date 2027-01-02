// CR-012 section 27.4: what Word shows for a bound control's value (WD REQ-509), docx4j's `BoundValues.showsText` and
// `shown` (its CR-072): which controls show their value as text, and the text a control of each kind shows for it. The value
// itself is `PackageTrees.boundValue`'s.
import type * as wml from '@docx4j/generated-objects-ts/modules/org_docx4j_wml';
import type * as w14 from '@docx4j/generated-objects-ts/modules/org_docx4j_w14';
import type { Element } from '../content/tree.mjs';
import { checkedBy, formatDate, nominalDateOf, holdsFlatOpc } from '../customxml/bindings.mjs';
import { tagParamsOf, XHTML_CONTENT_TYPE } from '../customxml/opendope.mjs';
import { WORD_FRAGMENT_PROGID } from '../customxml/fragments.mjs';
import { tagOf } from './linkedPlace.mjs';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** The types whose content isn't a value's text; Word's document property controls and the rest have none of these. */
const NOT_TEXT = new Set(['picture', 'group', 'docPartObj', 'docPartList', 'citation', 'bibliography', 'equation',
  'repeatingSection', 'repeatingSectionItem', 'entityPicker']);
/** The types that hold one value. */
const VALUE_TYPES = new Set(['text', 'date', 'dropDownList', 'comboBox', 'checkbox']);

const itemsOf = (pr: wml.SdtPr | undefined): Element[] => (pr?.rPrOrAliasOrLock ?? []) as Element[];
const valueOf = <T,>(pr: wml.SdtPr, name: string): T | undefined => itemsOf(pr).find((o) => o.name?.localPart === name)?.value as T | undefined;

/** A control's binding, `w:dataBinding` before Word 2013's `w15:dataBinding`, as the content API's `XmlMapping` takes it. */
export function bindingOf(pr: wml.SdtPr | undefined): { binding: wml.CTDataBinding; w15: boolean } | undefined {
  const all = itemsOf(pr).filter((o) => o.name?.localPart === 'dataBinding');
  const item = all.find((o) => o.name.namespaceURI === W_NS) ?? all[0];
  return item && { binding: item.value as wml.CTDataBinding, w15: item.name.namespaceURI !== W_NS };
}

/** Whether a control may be Word 2013's rich text mapped to a whole document: a `w15:dataBinding`, and no value's type (docx4j `LinkedDocument.mayBe`). */
export function mayBeLinkedDocument(pr: wml.SdtPr | undefined): boolean {
  return bindingOf(pr)?.w15 === true && !itemsOf(pr).some((o) => VALUE_TYPES.has(o.name?.localPart));
}

/**
 * Whether a bound control shows its value as text (REQ-509): with `w:text`, a list, a date or a check box; or with
 * `w:richText` or no type, which Word binds as plain text. Not a control whose tag says it holds OpenDoPE's XHTML or a Word
 * document, nor a position condition, whose XPath is no value (the policy's P9), nor an explicit `w:richText` bound by
 * `w15:dataBinding`; one of those with no type depends on the value (`shownValue`).
 */
export function showsText(pr: wml.SdtPr | undefined): boolean {
  const bound = bindingOf(pr);
  if (!bound) return false;
  const names = itemsOf(pr).map((o) => o.name?.localPart);
  if (names.some((n) => NOT_TEXT.has(n))) return false;
  if (bound.w15 && names.includes('richText') && !names.some((n) => VALUE_TYPES.has(n))) return false;
  const tag = tagOf(pr);
  if (!tag.includes('od:')) return true;
  const params = tagParamsOf(tag);
  return !tag.includes('od:RptPosCon') && params.get('od:ContentType') !== XHTML_CONTENT_TYPE && params.get('od:progid') !== WORD_FRAGMENT_PROGID;
}

/**
 * What a control shows for its bound value: a date in its format, nominal in every zone (D2), a list's item by its display
 * text, a check box's character, else the value itself. Undefined, for what the control holds, where that can't be said or is
 * what shows: a date with no format, a whole document mapped by `w15:dataBinding`, and a check box bound to `true` with line
 * feeds beside it, which Word leaves as it is.
 *
 * @param language the document's default language, else the reading's `default_language`, for a date with no `w:lid`
 */
export function shownValue(pr: wml.SdtPr, value: string, language: string): string | undefined {
  if (mayBeLinkedDocument(pr) && holdsFlatOpc(value)) return undefined;
  const checkbox = valueOf<w14.CTSdtCheckbox>(pr, 'checkbox');
  if (checkbox) {
    const checked = checkedBy(value);
    if (checked === undefined) return undefined;
    return checked ? characterOf(checkbox.checkedState, '\u2612') : characterOf(checkbox.uncheckedState, '\u2610');
  }
  const date = valueOf<wml.CTSdtDate>(pr, 'date');
  if (date) {
    const stored = value.trim();
    if (stored === '') return '';
    const format = date.dateFormat?.val;
    if (!format) return undefined;
    const nominal = nominalDateOf(stored);
    return (nominal && formatDate(format, nominal, date.lid?.val?.trim() || language)) || value;   // one that is no date, as stored (docx4j's bind-typed-formats, DF8 and DF9)
  }
  const list = valueOf<wml.CTSdtDropDownList | wml.CTSdtComboBox>(pr, 'dropDownList') ?? valueOf<wml.CTSdtComboBox>(pr, 'comboBox');
  if (!list || value === '') return value;
  return list.listItem?.find((item) => item.value === value)?.displayText ?? value;
}

/** The character a check box declares for a state (`w14:val`, in hex), else Word's usual one. */
function characterOf(state: { val?: string } | undefined, usual: string): string {
  const cp = /^[0-9A-Fa-f]+$/.test(state?.val?.trim() ?? '') ? parseInt(state!.val!.trim(), 16) : 0;
  return cp > 0 && cp <= 0x10FFFF && !(cp >= 0xD800 && cp <= 0xDFFF) ? String.fromCodePoint(cp) : usual;
}
