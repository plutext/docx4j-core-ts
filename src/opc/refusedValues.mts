// The attribute values a read drops as `value.refused`, sorted by what is known of them (CR-035 D5). Word 365 was measured to
// refuse a whole document for some forms in a measure attribute: in `w:spacing/@w:before`, `w:pgMar` and `w:ind`, taken here for
// every attribute it reads as twips or half-points. Any other refused value, in a table width
// (where a round found no form Word refuses), a count or a number (`w:numId="abc"`), or in a form nobody ran (`10px`), may be one
// Word reads, so an edited save that would drop it is refused, as CR-025 D15 has it for any content nobody measured.

/** The attributes Word reads as twips or half-points, by name, with the elements they stand on (the objects package's `WORD_MEASURES`, its widths aside). */
const MEASURED: Readonly<Record<string, string>> = {
  w: 'col framePr gridCol pgSz', h: 'framePr pgSz', x: 'framePr', y: 'framePr', hSpace: 'framePr', vSpace: 'framePr',
  val: 'defaultTabStop drawingGridHorizontalOrigin drawingGridHorizontalSpacing drawingGridVerticalOrigin drawingGridVerticalSpacing fitText'
    + ' hyphenationZone marBottom marLeft marRight marTop spacing trHeight w hps hpsBaseText hpsRaise kern position size sz szCs',
  space: 'col cols', dxaOrig: 'object', dyaOrig: 'object', distance: 'lnNumType', pos: 'tab',
  before: 'spacing', after: 'spacing', line: 'spacing',
  left: 'ind pgMar', right: 'ind pgMar', start: 'ind', end: 'ind', firstLine: 'ind', hanging: 'ind',
  top: 'pgMar', bottom: 'pgMar', header: 'pgMar', footer: 'pgMar', gutter: 'pgMar',
  leftFromText: 'tblpPr', rightFromText: 'tblpPr', topFromText: 'tblpPr', bottomFromText: 'tblpPr', tblpX: 'tblpPr', tblpY: 'tblpPr',
  legacySpace: 'legacy', legacyIndent: 'legacy',
};

const NUMBER = String.raw`[+-]?(?:\d+\.?\d*|\.\d+)`;
const EXPONENT = String.raw`${NUMBER}[eE][+-]?\d+`;

/** The forms Word was measured to refuse a document for, each with the file that measured it. */
const REFUSED_FORMS: readonly (readonly [RegExp, string])[] = [
  [new RegExp(`^(?:\\s+${NUMBER}\\s*|${NUMBER}\\s+)$`), 'cr065-A2'], // " 240 ", " 240.5 "
  [/^[+-]?\d+,\d+$/, 'cr065-A3'], // 240,5
  [/^0[xX][0-9a-fA-F]+$/, 'cr065-A4'], // 0x10
  [new RegExp(`^${EXPONENT}$`), 'cr065-A5'], // 1e3
  [/^[A-Za-z]+$/, 'cr065-A7'], // abc
  [new RegExp(`^${NUMBER}MM$`), 'cr043-c2-p11'], // 10MM
  [new RegExp(`^${EXPONENT}mm$`), 'cr043-c2-p12'], // 1e1mm
];

/** The Word file that shows Word refuses a document for this text in this attribute; undefined where none does. */
export function measuredRefusal(element: string, attribute: string, text: string): string | undefined {
  if (!Object.prototype.hasOwnProperty.call(MEASURED, attribute) || !MEASURED[attribute].split(' ').includes(element)) return undefined;
  return REFUSED_FORMS.find(([form]) => form.test(text))?.[1];
}
