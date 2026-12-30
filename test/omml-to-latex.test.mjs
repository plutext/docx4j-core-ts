// CR-012 phase 5b: Office math to LaTeX, held to docx4j's answers for 250 equations (latex/), with docx4j's OmmlToLatexWrappersTest
// mirrored (its MathMarkersTest's marks are among the 250).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { WordprocessingMLPackage, OmmlToLatex, OmmlMathException, MarkdownExporter, PlainText, Texts, unmarshalString } from '../dist/index.mjs';

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const equation = async (xml) => (await unmarshalString(xml.startsWith('<m:oMath ') ? xml : `<m:oMath ${NS}>${xml}</m:oMath>`)).value;
const r = (t) => `<m:r><m:t>${t}</m:t></m:r>`;
const rev = (kind, id, author, content) => `<w:${kind} w:id="${id}" w:author="${author}" w:date="2026-01-01T00:00:00Z">${content}</w:${kind}>`;
const unescape = (s) => s.replace(/\\(.)/g, (_, c) => (c === 'n' ? '\n' : c === 't' ? '\t' : c === 'r' ? '\r' : c));

test("250 equations are docx4j's LaTeX, and the ten it refuses are refused", async () => {
  const lines = readFileSync(new URL('latex/cases.tsv', import.meta.url), 'utf8').trimEnd().split('\n').map((l) => l.split('\t'));
  assert.equal(lines.length, 250);
  let refused = 0;
  for (const [, omml, expected] of lines) {
    const oMath = await equation(unescape(omml));
    if (expected === '!') {
      refused++;
      assert.throws(() => new OmmlToLatex().convertOMath(oMath), OmmlMathException, omml);
    } else assert.equal(new OmmlToLatex().convertOMath(oMath), unescape(expected), omml);
  }
  assert.equal(refused, 10);
});

/** A package holding these paragraphs, and a paragraph's text in a view, spaces left out as docx4j's test leaves them. */
async function pkgOf(content) {
  const pkg = await WordprocessingMLPackage.createPackage();
  pkg.getMainDocumentPart().setXml(`<w:document ${NS}><w:body>${content}</w:body></w:document>`);
  return pkg;
}
const inView = async (content, view) => PlainText.of(await Texts.of(await pkgOf(content), { view })).trim().replace(/ /g, '');

/** x= then y deleted, z inserted, then +1 and a fraction whose numerator was moved here and denominator away. */
const WRAPPED = r('x=') + rev('del', 1, 'A', r('y')) + rev('ins', 2, 'B', r('z')) + r('+')
  + `<m:f><m:num>${rev('moveTo', 3, 'C', r('p'))}</m:num><m:den>${rev('moveFrom', 4, 'C', r('q'))}${r('2')}</m:den></m:f>`;

test('OmmlToLatexWrappersTest: a revision round math elements is read through, as Accept All leaves it by default and by the view in the text model', async () => {
  const oMath = await equation(WRAPPED);
  assert.equal(oMath.egoMathElements.length, 5, 'the wrappers are in the model');
  assert.equal(new OmmlToLatex().convertOMath(oMath), 'x=z+\\frac{p}{2}');
  assert.equal(new OmmlToLatex().keep(() => true).convertOMath(oMath), 'x=yz+\\frac{p}{q2}');
  const p = `<w:p><w:r><w:t>Case</w:t></w:r><m:oMath>${WRAPPED}</m:oMath></w:p>`;
  assert.equal(await inView(p, 'accepted'), 'Case$x=z+\\frac{p}{2}$');
  assert.equal(await inView(p, 'original'), 'Case$x=y+\\frac{}{q2}$');
  assert.equal(await inView(p, 'markup'), 'Case{--$x=y+\\frac{}{q2}$--}{++$x=z+\\frac{p}{2}$++}');
});

test('an equation the converter refuses is its text between the delimiters, as REQ-604 has it, in plain text and Markdown', async () => {
  const func = `<m:oMath><m:func><m:fName>${r('cosech')}</m:fName><m:e>${r('x')}</m:e></m:func></m:oMath>`;
  const pkg = await pkgOf(`<w:p>${func}</w:p><w:p><w:r><w:t>Power </w:t></w:r><m:oMathPara><m:oMath><m:f><m:num>${r('1')}</m:num><m:den>${r('2')}</m:den></m:f></m:oMath><m:oMath>${r('ρ_1')}</m:oMath></m:oMathPara></w:p>`);
  assert.equal(PlainText.of(await Texts.of(pkg)), '$cosechx$\nPower $$\\frac{1}{2} \\rho\\_1$$\n');
  assert.equal(await new MarkdownExporter().export(pkg), '$cosechx$\n\nPower $\\frac{1}{2} \\rho\\_1$\n', 'an m:oMathPara beside text is inline math in Markdown, as docx4j writes it');
});
