// docx4j `org.docx4j.fonts.CJKToEnglish`.
//
// Certain fonts have CJK names in a docx; on Windows (English locale at least) the font names
// are in English.  Font discovery collects the English name where there is one, so that the
// mapper is populated with the name the machine would have.

const TO_ENGLISH = new Map<string, string>([
  ['ＭＳ ゴシック', 'MS Gothic'],   // <a:font script="Jpan" typeface="ＭＳ ゴシック"/>
  ['ＭＳ 明朝', 'MS Mincho'],
  ['맑은 고딕', 'Malgun Gothic'],   // <a:font script="Hang" typeface="맑은 고딕"/>
  ['宋体', 'SimSun'],               // <a:font script="Hans" typeface="宋体"/>
  ['新細明體', 'PMingLiU'],
  // the 2023 Office theme's Jpan and Hans faces (docx4j 7acd34e4f, CR-039)
  ['游明朝', 'Yu Mincho'],
  ['游ゴシック Light', 'Yu Gothic Light'],
  ['游ゴシック', 'Yu Gothic'],
  ['等线', 'DengXian'],
  ['等线 Light', 'DengXian Light'],
]);

/** The English name of a CJK font name, or undefined where this is not one of the names we know. */
export function toEnglish(fontName: string): string | undefined {
  return TO_ENGLISH.get(fontName);
}
