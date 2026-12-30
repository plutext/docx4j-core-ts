# CR-005: An OpenDoPE processor in TypeScript, and an XPath 2 engine to evaluate it with

**Status:** Phase A implemented 2026-09-25 (section 7); phase B proposed; section 8 (escaped XHTML: the `html` module and the bind step, 2026-10-08) and section 9 (picture bindings, 2026-10-08) implemented, released in 0.4.0 (2026-10-09); Word checks 37 and 38 run 2026-10-08, both holding; section 8.1 item 4 (loose inline content under a container is one paragraph; 2026-10-15, found by the editor) implemented, **released in 0.5.0** (2026-10-19); section 10 (a picture control with no picture in Word's form, docx4j's check 71, 2026-10-25) implemented, **released in 0.6.0** (2026-10-25); section 11 (Word fragments, `od:progid=Word.Document`, and Word's `w15`-mapped rich text over Flat OPC, resolved as Word 365 resolves them; the editor's ED-005 proposal 46, parts 1 and 2, accepted by Jason 2026-11-11, with sections 11.6 and 11.7, `insertOoxml` as Word's) implemented 2026-11-11, **released in 0.8.0 (2026-11-11)**; section 10.2 (the picture placeholder exported for the editor; a mapped picture control's swapped picture fitted inside the drawing's box as Word 365 fits it, E1; a control Word leaves unfilled still filled, a recorded difference, E2) implemented 2026-11-13, **released in 0.9.0 (2026-11-18)**
**Depends on:** CR-002 phase E (`ContentControl`, `XmlMapping`, `CustomXmlPartCollection`,
`DefaultXPathEngine`, `applyBindingsTo`); objects CR-003 phase A (`sdt`, `sdtProperty`,
`nextSdtId`, `walkAll`, `deepCopyAs`)
**Requested by:** `plutext/docx4j-ts-editor` ED-003 section 4 (E2.b, the Template perspective,
2026-09-25) and its section 9 items 10 and 13, accepted by Jason 2026-09-25. Neither phase gates
the editor's work: it evaluates verdicts itself and shows the instance document once phase B
lands.
**Counterpart:** docx4j `org.docx4j.model.datastorage` (`OpenDoPEHandler`, `OpenDoPEIntegrity`,
`OpenDoPEIntegrityAfterBinding`, `BindingHandler`, `RemovalHandler`, `XPathEnhancerParser`,
the `Docx4J.bind` facade), and the OpenDoPE Specification v3 WD 2026-09-18 (docx4j `docs/`),
which is the contract.

## 1. Summary

CR-002 phase E gave this package the binding step of the OpenDoPE processing model (the
specification's step 5: `applyBindingsTo` writes values into bound controls) and the parts it
needs. It did not give it the steps around that one: evaluating conditions and expanding repeats
with their contextualised expressions (step 3), repairing what those break (steps 4 and 6),
finishing, removing controls and parts (steps 7 to 9). Those are docx4j's `OpenDoPEHandler`
and companions, some 2,000 lines of Java, and they are what turns a template into an instance
document. Without them a TypeScript consumer can author a template and bind a value but cannot
produce a document from data; the editor's Template perspective shows verdicts ("this
condition is false", "this repeat gives three rows") where it would rather show the result,
and E4's companion, which serves the content API to an agent, has no `bind` tool to offer.

Both halves of the request are the engine's rather than the editor's for the same reason: they
are Apache-licensed, every Node consumer wants them, and the editor may not move code down
(its CLAUDE.md boundary rule). Two phases, because the first is a day and the second is weeks,
and the first is wanted by the editor's E2.b at once.

## 2. Phase A: a FontoXPath `XPathEngine`

The specification's boolean conversion modes (its section 7.2, table 7) are three: `java` (the
string equals `true`), `xpath1` (XPath 1.0 `boolean()`), `xpath2` (the effective boolean value,
`xs:boolean` cast accepting only `true`, `false`, `1` and `0`). `DefaultXPathEngine` evaluates
XPath 1.0 through the browser's `document.evaluate` or the `xpath` package; `xpath2` needs a
2.0 evaluator, and expressions in that mode may use 2.0 syntax (REQ-014's note). docx4j uses
Saxon.

[FontoXPath](https://github.com/FontoXML/fontoxpath) is an XPath 3.1 and XQuery 3.1 engine in
JavaScript, MIT, version 3.34.0, about 665 KB unpacked with two small dependencies, evaluating
over DOM nodes in browsers and in Node. XPath 3.1 is a superset of 2.0.

- `FontoXPathEngine implements XPathEngine` in `src/model/customxml/xpath-fonto.mts`, exported
  from a subpath (`@docx4j/core-ts/xpath-fonto`) so that the main entry does not import it;
  `fontoxpath` an **optional peer dependency**, as `xpath` is (CR-002 section 6 item 7's
  pattern), loaded lazily by `ready()`. `select` and `selectValue` over
  `evaluateXPathToNodes` and `evaluateXPath` with the namespace resolver built from the
  `namespaces` map; `selectValue` returns the XPath value in the four-type union the
  interface has.
- A `booleanValue(expression, context, namespaces, mode)` on the engine interface (added to
  `XPathEngine` with a default implementation in `DefaultXPathEngine` for `java` and `xpath1`
  and a throw for `xpath2`), so a caller asks for a boolean in a declared mode and the engine
  says whether it can. `FontoXPathEngine` implements all three (`xpath2` as
  `evaluateXPathToBoolean`, which is the effective boolean value).
- `pkg.xpathEngine = new FontoXPathEngine()` is the whole change for a consumer.
- Tests: the specification's table 7 examples in each mode; the CR-002 phase E XPath tests
  re-run over the Fonto engine; `invoice_Saxon_XPath2.docx` from docx4j's `sample-docs/
  databinding` evaluated and compared with what Saxon says in docx4j (a golden, as the parity
  harness makes).

Effort: one day.

## 3. Phase B: the processor

The specification's steps, in its order (REQ-015), over the main document part and every
header and footer related from it (REQ-016):

1. **Insert data** (step 1): replace the data part's content (`CustomXmlPart.setXml`).
2. **Preprocess** (step 3; specification sections 7 and 8): conditions evaluated in the declared
   mode through the engine (REQ-031 to REQ-034; markers for reverting optional, REQ-035 to
   REQ-037); repeats expanded (REQ-038 to REQ-044: the repeat base, the count, the tag rewrite
   to `od:rptd` and `od:RptOcc`, ids kept for the first instance and renewed for the rest,
   bookmarks renamed), expressions contextualised (REQ-045 to REQ-049, table 8, the
   `X_o_i` and `C_i` entries written to the XPaths and Conditions parts), position conditions
   (REQ-050, REQ-051), Word repeating sections (REQ-052 to REQ-055). docx4j's
   `XPathEnhancerParser` is the reference for contextualising; a port of its grammar rather
   than a regex.
3. **Integrity** (steps 4 and 6; specification 11.1): the repairs docx4j's `OpenDoPEIntegrity`
   and `OpenDoPEIntegrityAfterBinding` make.
4. **Bind** (step 5): `applyBindingsTo` as it is, plus the rich content the specification's
   section 9 defines where this package can (XHTML through `insertXml` of a converted fragment
   is out of scope until an XHTML importer exists here; Flat OPC through `insertOoxml`; pictures
   through `insertInlinePictureFromBase64`), each optional and reported when left unprocessed
   (REQ-076, REC-009).
5. **Finish, remove, delete parts** (steps 7 to 9; specification 11.2, 11.3): finishing takes a
   user function in place of XSLT; removal unwraps controls keeping content; the parts deleted.
6. **A facade**: `bind(pkg, data, { steps })` in the shape of `Docx4J.bind` and its flags.

Security (specification section 12): no external entities when parsing (REQ-073; the DOM
parsers here resolve none), cycles refused (REQ-029), missing conditions an error (REQ-030), a
version newer than 3.0 refused (REQ-010).

Tests: a `Docx4J.bind` harness in `test/java/` beside the parity one, with its goldens committed
and a workflow regenerating them against docx4j's head, so a difference arrives as a pull request
(section 6; Jason accepted this on 2026-09-25, and the editor copies the goldens rather than
making them). Agreed with the editor session, 2026-09-25:

- **Where they live: `test/golden/opendope/<template basename>.json`.** The editor's refresh
  script first assumed `test/fixtures/opendope/goldens/`; this repository's precedent is that
  goldens are `test/golden/` and fixtures are `test/fixtures/`, which CR-001 phase B settled, so
  the parity precedent wins and the editor has been told the path.
- **The shape**, which the editor's oracle test expects and this harness therefore writes:
  `{ "template", "data"?, "docx4j": <version>, "controls": { "<w:id>": { "value"?: string,
  "kept"?: boolean, "count"?: number, "unchanged"?: true } } }` - one file per template-and-data
  pair, recording what `Docx4J.bind` did to every content control after insert-XML, preprocess,
  integrity and bind, **with no removal step**, so a control is still there to be named. Any
  template and data pair in, a golden out, which is REQ-074 with docx4j as the judge.
- The pairs: `binding-simple`, `invoice` and `invoice2013` with their data files; `conventions`,
  `non-element-bind`, `hyperlink-binding-test`, `picture` and `invoice_Saxon_XPath2` against the
  data part they carry. Applying a data file means replacing the data part's XML before
  evaluating, which is step 1 of the pipeline, so the values line up either way.

Effort: two to three weeks, by the size of the Java.

### 3.1 docx4j's rule changes since this was written (recorded 2026-12-06)

Handed off by docx4j through the portfolio (docx4j CR-097 D6), for phase B to take in when it's built; nothing is built
here. Both are on docx4j's `VERSION_17_3_8`, committed 2026-12-06 and unpushed when recorded: `870999ed5` (issue 707) and
`156e5d174` (CR-097 phase 1, `docs/developer/change-requests/CR-097-position-conditions-count-shown-instances.md`,
its section 6.1). The specification's REQ-050 and REQ-039 are to be edited to match (docx4j CR-097.2, planned), and phase
B follows the specification once it is.

1. **Emptied controls, without the reverter** (`870999ed5`, `OpenDoPEHandler.dropControlsEmptied`; docx4j's test
   `EmptiedRepeatItemWithoutReverterTest`):
   - a block-level `od:rptd` item or `od:condition` control that held content before conditions and repeats were
     processed, and holds none after, is dropped, and the drop cascades upward;
   - a control the template already had empty keeps its paragraph;
   - plain wrappers and run, row and cell-level controls are not dropped;
   - once the controls are removed, the result is the reverter path's.
2. **Position conditions count shown instances** (`156e5d174`, `RepeatInstancePositions.Scanner`; docx4j's tests
   `RptPosConShownInstancesTest`, the "apples, bananas and cherries" table across binders and modes, and
   `RepeatInstancePositionsTest`). In both modes and for every binder, `position()` and `last()` in an `od:RptPosCon`
   count only the shown sibling instances with the identical tag. An instance is shown when something is left once it
   is looked through:
   - placeholders (`od:resultConditionFalse`, `od:resultRepeatZero`) are ignored, the control and its content;
   - other content controls, `w:customXml`, `mc:AlternateContent`, `mc:Choice` and `mc:Fallback` are looked through;
   - `w:sdtPr`, `w:sdtEndPr` and `w:customXmlPr` never count, nor do the range marks (`EG_RangeMarkupElements`),
     `w:permStart`, `w:permEnd` and `w:proofErr`;
   - anything else counts, an empty paragraph included;
   - `w15:resultRepeatZero` is not a placeholder;
   - a shown inner instance makes its outer instance shown.

   The change for existing templates: a list whose last item is hidden no longer ends with its separator.
3. **Each instance gets a unique `w:id`** in docx4j now. That matters to an implementation that looks instances up by
   `w:id`, and to the goldens above, which key each control by its `w:id`.

docx4j's known limits, without the reverter only: a hidden cell-level instance is counted (L1), and a plain control
emptied inside an instance makes the instance shown (L2). Phase B decides whether to follow them or the rule.

## 4. Consumers

- The editor: phase A in E2.b's step B1 (its section 9 item 13); phase B replaces the
  Preview tab's verdicts with the instance document.
- E4's `docx4j-editor-mcp` companion: a `bind` tool.
- Node users of the content API: document generation from a template without Java, which is
  the package's stated purpose ("docx4j-core for TypeScript").

## 5. Open questions

1. Whether `booleanValue` belongs on `XPathEngine` or beside it (recommendation: on it, with the
   default engine implementing two of the three modes, so a caller learns what an engine can do
   from the engine).
2. Whether phase B lives in `src/model/datastorage/` as docx4j's package is named, or under
   `customxml/` with phase E (recommendation: `datastorage/`, since it is the processor and
   `customxml/` is the parts).
3. Reverting (specification 11.4) and components (section 10): both optional; recommendation:
   out of phase B, their own phase when a consumer asks.

## 6. Review by this package (2026-09-25)

The shape is right and phase A is ready to build as written. Four notes, one of which changes
phase B's estimate.

**Phase A's facts check out.** `fontoxpath` 3.34.0 is MIT, 664,772 bytes unpacked, with two
dependencies (`prsc`, `xspattern`). `XPathEngine` and the settable `pkg.xpathEngine` hook exist
as described, and `xpath` is already an optional peer, so the subpath plus optional-peer pattern
is the one CR-002 section 6 item 7 established rather than a new idea. A browser consumer who
never uses `xpath2` pays none of the 665 KB, which is the property that makes this acceptable
at all.

**Phase B is against about four times the Java the CR counts.** "Some 2,000 lines" understates
it: `OpenDoPEHandler` 1,796, `OpenDoPEIntegrity` 300, `OpenDoPEIntegrityAfterBinding` 217,
`BindingHandler` 491, `RemovalHandler` 379 - 3,183 - plus `XPathEnhancerParser` 2,458 and
`XPathEnhancerLexer` 2,292, so **7,933** in scope. Two to three weeks was estimated against the
smaller number and should be re-estimated before it is scheduled.

**`XPathEnhancerParser` is generated, so the thing to port is smaller than it looks and harder to
place.** It is ANTLR 3.3 output from `docx4j-core/src/main/antlr/XPathEnhancer.g`, 451 lines,
itself derived from a published XPath 1.0 grammar with `rewrite = true`. So the CR is right that
contextualising wants a grammar rather than a regex, but the artefact is the 451-line `.g`, not
the 4,750 generated lines, and it cannot be used as it stands: the TypeScript ANTLR runtimes
target ANTLR 4. Three ways, to be decided before estimating:

- convert the grammar to ANTLR 4 and generate with `antlr4ng` - closest to docx4j, and the
  generated code is not ours to maintain, but it adds a build step and a runtime dependency;
- hand-write a parser for the subset the rewrite needs (locations, predicates, the paths
  table 8 contextualises) - smallest dependency, and the one that can silently diverge;
- reuse **FontoXPath's** parser, which phase A already brings and which parses XPath to an AST.
  Tempting, and it would make the two phases share one XPath implementation - but it turns
  FontoXPath from an optional peer needed only for `xpath2` into a hard dependency of every
  consumer who binds a template, which is the opposite of phase A's virtue. Name the trade-off
  rather than drift into it.

**The goldens should be made here.** The CR offers the editor's Java oracle goldens as this
phase's tests. The discipline this package settled in CR-001 phase B is that the harness lives
in `test/java/`, the goldens are committed beside it, and `.github/workflows/parity.yml`
regenerates them weekly against docx4j's head so a difference arrives as a reviewable pull
request. A golden set produced by another repository's harness cannot be regenerated by that
workflow and will drift without anyone learning of it. So: the harness for `Docx4J.bind` over
`sample-docs/databinding` belongs in `test/java/` beside the existing one, and the editor
consumes it, not the other way round.

### Answers to section 5

1. **`booleanValue` optional on the interface, with a function beside it.** `XPathEngine` is
   public and a consumer may set `pkg.xpathEngine` to their own, so adding a *required* method
   breaks every external implementation at compile time. And two of the three modes need nothing
   an engine does not already have: `java` is `selectValue` as a string compared with `"true"`,
   `xpath1` is `selectValue` of `boolean(expr)`. So: `booleanValue?(expression, context,
   namespaces, mode)` **optional** on the interface, plus a module-level
   `booleanValue(engine, ...)` that answers `java` and `xpath1` over any engine, delegates to
   `engine.booleanValue` when it exists, and otherwise throws for `xpath2` naming
   `@docx4j/core-ts/xpath-fonto` in the message. Non-breaking, a third-party engine gets two
   modes for free, and the failure tells the caller what to install.
2. **`datastorage/`**, as proposed: `CLAUDE.md`'s naming rule is that names follow docx4j so its
   Java and documentation transfer, and `model/datastorage` is where this lives there.
3. **Out of phase B, as proposed, with one exception: write the reverting markers anyway.**
   Deferring the revert *operation* costs nothing, but if preprocess does not write the markers
   (REQ-035 to REQ-037), every document phase B produces is permanently unrevertable - the
   information is cheap while the template is in hand and impossible afterwards. Write the
   markers in phase B; implement reverting when a consumer asks.

## 7. Phase A implementation notes (2026-09-25)

Built as section 2 specifies, with the shape section 6 answered for: `booleanValue` is a
**function** over any engine plus an **optional** `booleanValue` member on `XPathEngine`, so no
existing implementation of that public interface breaks and a third-party engine gets the `java`
and `xpath1` modes for nothing. `FontoXPathEngine` is in `src/model/customxml/xpath-fonto.mts`,
exported from `@docx4j/core-ts/xpath-fonto`, with `fontoxpath` an optional peer beside `xpath`
and loaded lazily by `ready()`; the nodenext consumer check imports the new subpath. 496 tests.

**What table 7 turns out to mean, which is not what the CR assumed.** Section 2 proposed
`xpath2` as `evaluateXPathToBoolean`, "which is the effective boolean value". Measured, that is
wrong for the case the mode exists for - and, as the next paragraph records, it is not what docx4j
does either: FontoXPath's effective boolean value of `/invoice/wantspam`
where the element holds `false` is **true**, because the effective boolean value of a non-empty
node sequence is true - the opposite of table 7's "`"false"` is false", and a silent wrong answer
in a template processor, where a condition that should hide content would show it. Reading the
table's two sentences together gives the rule actually implemented: the effective boolean value,
**with a string cast to `xs:boolean`**. So a boolean result is itself (`/invoice/amt > 1000`); an
empty sequence and an empty string are false; any other value is taken by its string value and
cast, which accepts only `true`, `false`, `1` and `0` and raises an error otherwise -
`"yes"` is an error, as the table says, and so is `"True"`, `xs:boolean`'s lexical space being
case-sensitive where the `java` mode is not.

**No divergence from docx4j after all, and the implementation now shares its strategy.** The
paragraph that stood here supposed docx4j's `cast2` to be the plain effective boolean value, from
reading `XmlPart.xpathGetAsBoolean`. Jason asked the docx4j session to measure it instead
(Saxon-HE 9.9.0-2, docx4j-core 17.2.1-SNAPSHOT, 2026-09-25), and the supposition was wrong:
`XmlPart.cachedXPathGetBoolean` with `opendope.conditions.Xpathref.XPathBoolean=cast2` wraps the
**whole expression** in `xs:boolean(...)` before evaluating, so it is a cast of the atomized node,
not the effective boolean value of a node sequence. `cast1` is the effective boolean value;
`cast2` is table 7. So the specification, docx4j and this package agree, and FontoXPath's
`evaluateXPathToBoolean` - what section 2 proposed - would have implemented `cast1`.

**Counterpart:** `docx4j-core-tests org.docx4j.model.datastorage.ConditionBooleanSemanticsTest`
(docx4j `0d076bdde` on `VERSION_17_2_1`), nine tests pinning what was measured, of which the first
five are the eleven cases matched here: `cast2`'s lexical space, nothing-selected being false, the
four out-of-space texts and the two-node sequence being errors, and `typechecking` making no
difference on a bare path. The rest pin what this package does not attempt - the `cast1` and
Java-default contrasts, the legacy comparison shapes where `typechecking` does fire, and
`Xpathref.xpathEval` turning a cast error into an `InputIntegrityException`, which is the
abort-the-bind behaviour. When the two must be compared, that test is the oracle.

**Counterpart:** `docx4j-core-tests org.docx4j.model.datastorage.ConditionBooleanSemanticsTest`
(docx4j `0d076bdde` on `VERSION_17_2_1`), nine tests pinning what was measured, of which the first
five are the eleven cases matched here: `cast2`'s lexical space, nothing-selected being false, the
four out-of-space texts and the two-node sequence being errors, and `typechecking` making no
difference on a bare path. The rest pin what this package does not attempt - the `cast1` and
Java-default contrasts, the legacy comparison shapes where `typechecking` does fire, and
`Xpathref.xpathEval` turning a cast error into an `InputIntegrityException`, which is the
abort-the-bind behaviour. When the two must be compared, that test is the oracle.

This engine therefore does what docx4j does rather than casting by hand: `xs:boolean(${expression})`
evaluated by FontoXPath. All eleven of the measured cases match, and by construction rather than
by agreement, so the lexical space, the whitespace collapse, the multi-item rule and the empty
sequence cannot drift apart. Two of them had been got wrong by the hand-rolled cast and are fixed:
an **empty element** raises (`xs:boolean("")` is a cast error) where it had answered false, and a
**sequence of more than one node** raises where the first item had been taken. An expression
selecting **nothing** is false in both.

The one thing still unsettled is what a raise means. docx4j turns it into an
`InputIntegrityException` and the whole bind fails - measured: `wantspam` set to `yes` makes
`Docx4J.bind` throw, and now pinned by the last test of `ConditionBooleanSemanticsTest`. Here it is
a `Docx4JException` out of `booleanValue`, and what a processor does with it is phase B's decision;
the specification does not say whether a bad value is a failed document or a failed condition, and
the docx4j session agrees that is v3's line to write rather than either implementation's. Also measured, and unchanged: nothing in docx4j reads
`xpaths/@booleanConversion` (it exists only in `xsd/OpenDoPE/xpaths.xsd`), so the property applies
to every template and the v3 NOTE still holds at 17.2.1.

The `xpath2.typechecking` property is orthogonal, as read: it fires only in the catch, only when
Saxon's message contains `cannot compare xs:boolean to xs:string` **and** the expression contains
`=`, and rewrites only what follows the first `=`. It never fires for a bare path, so `cast2` and
`strict` answer a condition like `/invoice[1]/misc/wantspam` identically. It matters only for
legacy comparisons shaped `true() = 'true'`, which this package does not attempt to reproduce and
which phase B should not until a template needs it.

**A defect found in the `xpath` package, recorded per CR-001 section 19.** In Node the default
engine is the optional peer `xpath` 0.0.34, and it matches element names **case-insensitively**:
over a document holding `<t>` and `<T>` as distinct elements, `/invoice/t` answers both. A
browser's `document.evaluate` is correct, and so is FontoXPath, so the same template binds
differently in an add-in and in Node. (Since CR-012 section 27.7, 2026-12-30, the default engine walks a plain path itself, by
case, so only another kind of expression meets this.) `test/xpath-fonto.test.mjs` asserts the broken answer with
a `KNOWN` comment naming the package and version, so the fix announces itself; the fix is to
assert equality with FontoXPath instead. Worth reporting upstream, and worth knowing for CR-002
phase E users today.

**The module can be passed to the constructor** (2026-09-26, at the editor's request, ED-003
section 11.2 item 4). `ready()`'s dynamic `import()` of the bare specifier is resolvable in Node
and **not in a browser**: there is no import map, and the `@vite-ignore` that stops a bundler
carrying the optional peer against the consumer's will equally stops it resolving the specifier.
So a `./xpath-fonto` subpath that could not be used in a bundle was half of what phase A promised.
`new FontoXPathEngine(fontoxpath)` takes the module the application imported itself - its own
bundler resolving it statically - and is then ready at once, `ready()` resolving immediately;
`new FontoXPathEngine()` is unchanged for Node, still importing lazily and still naming the
package to install, now also naming the constructor form. Either the namespace object or the
default export is accepted, and anything else is refused **where it is given** rather than at the
first evaluation.

Two designs rejected, and why: a static `import` in the subpath module would satisfy bundlers but
turn a Node consumer's "npm install fontoxpath" into a bare `ERR_MODULE_NOT_FOUND` at import time
and make `ready()` a lie; an import map pushes this package's packaging problem onto every
application that consumes it. Taking the module keeps both audiences and leaves the loading
decision with the consumer, which is the principle `pkg.xpathEngine` being settable already
states.

**Tests** (`test/xpath-fonto.test.mjs`, 9): table 7's own examples across all three modes over
both engines; the default engine refusing `xpath2` with a message naming
`@docx4j/core-ts/xpath-fonto` and `fontoxpath` (REQ-032, evaluate in the declared mode or refuse);
the `java` default for a template that declares no mode; `select` and `selectValue` agreeing with
the default engine; an unready engine saying how to ready it; and docx4j's
`invoice_Saxon_XPath2.docx`, whose two conditions are the discriminating cases - `wantspam` holds
`false`, which is true in `xpath1` and false in `xpath2`, and `dateGt` is
`xs:date(/invoice/date) > xs:date('2018-12-31')`, XPath 2.0 syntax that the default engine cannot
evaluate in any mode, which is why the template is named for Saxon. **That fixture declares no
`xpaths/@booleanConversion`** (noticed by the editor session, ED-003 section 11.2 item 21), so
what it exercises about the engine is the 2.0 *syntax*, needed whatever the mode - a processor
reading this template would use its default, which is `java` both in the specification and in
docx4j's property - and not the `xpath2` cast, which is table 7's own test above. The test now
says so: it asserts the attribute's absence, and evaluates `dateGt` in all three modes, true
through this engine and a throw through the default one in every one of them. The last two cover the
constructor form: the module given either way answers as the imported one does, and a module that
is not `fontoxpath` is refused at the constructor. The nodenext consumer check exercises both
forms, so the declaration has to admit them.

## 8. Escaped XHTML: the HTML module, and the bind step (2026-10-08)

The specification's section 9 binds a node whose string value is XHTML markup, stored escaped as
the node's text, through a control whose tag carries `od:ContentType=application/xhtml+xml`. Item
4 of section 3 had put it out of scope "until an XHTML importer exists here". One does now, by the
editor's proposal (docx4j-ts-editor ED-005 proposal 44, accepted by Jason 2026-10-08) and his
decision as the copyright owner to move the editor's converter down under Apache-2.0 (its ED-001
decision 26): the converter is moved, never copied, and the editor imports it back from a release.

### 8.1 The `html` module (`@docx4j/core-ts/html`)

1. **`convert.mts`**: `convertHtml(html, lookup, { parser })` walks an HTML document to an
   intermediate form (`PasteBlock`: paragraphs with a style id, a list key and level, alignment,
   indents and space before, and inlines - runs with the six marks, a font, a size, a colour, a
   highlight, a character style or a link's address; tables with cells spanning rows and columns,
   widths in twips, a header row) and a report of what it kept and dropped, counted by kind.
   Written for Word's clipboard HTML and any XHTML; what it keeps and drops is the editor's
   ED-003 section 8.3 and its notes (`view/paste.ts`'s head). `clipboardMarkup` strips a
   `CF_HTML` header, `isTerminalHtml` tells a terminal's capture, `styleLookupOf(entries,
   tableStyleIds)` is the document's answer to a style name. **The parser is the caller's**: a
   browser's `DOMParser` by default; in Node, jsdom's or linkedom's (`linkedom`, ISC, is this
   package's test dependency). A bare fragment - the text between Word's markers, a data node's
   XHTML - is wrapped in `html` and `body` by a browser and not by a light DOM, so the walk's
   root is the first of the body, an `html` element and the document itself that holds an
   element (`rootOf`).
2. **`elements.mts`**: `blocksToXml(blocks, { numId, relId })` writes the form as a `w:p` /
   `w:tbl` fragment for `contentOf` or `Body.insertXml` (the prefixes undeclared, as those take
   it): run properties in the schema's order, a tab and a line break as runs of their own, the
   runs of one address under one `w:hyperlink` in the `Hyperlink` character style with no direct
   colour (as `Range.hyperlink` leaves a link), indents as `w:left`, `w:right`, `w:hanging` or
   `w:firstLine`, a table's grid from its first row's widths where every cell states one, else
   Word's text width shared equally, a cell spanning columns with its `gridSpan`, one spanning rows
   with `w:vMerge w:val="restart"` and a continuation cell in each row below (HTML lists no cell
   there), a header row's `w:tblHeader`. `needsOf(blocks)` lists what the document must give
   first - a definition per list key, a relationship per link address - and a list or link the
   resolvers do not answer is a plain paragraph or plain text.
3. **Tests** (`test/html.test.mjs`): the editor's corpus, fourteen captures from Word 15 and a
   terminal under `test/fixtures/html/` with their conversions pinned (`UPDATE_HTML=1`
   regenerates), unchanged by the move; every capture built, parsed by the engine and inserted
   into a new document, its paragraphs read back after a save; a list's numbering and a link's
   hyperlink given and withheld; vertical and horizontal merges and a header row. `tsconfig`'s
   `es2019` target has no iterable DOM collections: the walk uses `Array.from`.
4. **Loose inline content is one paragraph** (2026-10-15, found by the editor pasting a ChatGPT
   answer): text and inline elements (`span`, `a`, `b`, `code` and the rest; a `br` among them a line
   break, one between blocks nothing) met under a container are gathered into one paragraph, up to
   the next block element or the container's end, as a browser lays them out. The walk had made a
   paragraph of each text node, so a note ChatGPT writes as a bare `span` holding a `span` per word
   came out one word per paragraph. An inline element holding a block (`<span><p>` in Word's HTML)
   is still a container. Word's captures convert as before; `test/fixtures/html/chatgpt/` holds the
   capture and its conversion. The editor takes it with the release that carries it (no fallback,
   Jason's decision).

### 8.2 The bind step (implemented 2026-10-08)

An XHTML-bound control carries **no `w:dataBinding`**: Word allows none on a block-level
control, and block content needs one, so docx4j's `bind.xslt` reads the XPath from the tag's
`od:xpath` entry (the XPaths part) and copies `w:sdtPr` as it is; Word, finding no binding, leaves
the content alone on open. The bind step handles a control whose tag says
`od:ContentType=application/xhtml+xml` and names an `od:xpath` entry: the entry's XPath over its
part gives the node, whose string value is the markup (unescaped by the XML parser already); the
converter and `blocksToXml` make the content with the document's styles as the lookup, the list
definitions made and the relationships added for what `needsOf` names; a block-level control is
given the blocks, a run-level one the first paragraph's inline content with the rest reported
(docx4j's `BindingTraverserXSLT.convertXHTML`, which refuses block content in a run-level control;
REQ-076, REC-009); the control's own run properties apply where the markup states none, as the
text binding's do. The reverse direction (`UpdateXmlFromDocumentSurface`) leaves such a control
alone, as docx4j's does. The parser comes through the bind's options; without one in a runtime
that has no `DOMParser`, the control is left and reported. What Word 2010 and 15 show for such a
file before and after the bind: check 37.

As built (`src/model/customxml/xhtml.mts`, `opendope.mts`; `test/html-binding.test.mjs`):

1. **`applyBindings({ html: { parser } })`** runs the XHTML pass after the text bindings, over the
   same controls. A control is XHTML-bound when its tag has `od:ContentType=application/xhtml+xml`
   and an `od:xpath`; its `xmlMapping.isMapped` is false, so the text pass never touches it.
   `opendope.mts` reads the tag's parameters (`tagParamsOf`) and the XPaths part's entries
   (`xpathsEntriesOf`, the first custom XML part in `http://opendope.org/xpaths`); phase B will
   read the rest of the parts. *Corrected 2026-10-09 (the editor's finding, its ED-005 section
   12.87): the entry's `dataBinding` attributes are **unqualified** - `xpaths.xsd` says
   `attributeFormDefault="unqualified"`, and docx4j's `invoice.docx` writes
   `<dataBinding storeItemID="{...}" xpath="/invoice[1]/customer[1]/name[1]"/>` - where the reader
   had taken only a `w:`-qualified form, the one this package's check 37 and 38 files were made
   with, so a docx4j-made or editor-made template's entries went unread. The reader now takes the
   unqualified attributes first and the qualified ones after; the tests and the check builders
   write the schema's form, the check files already made stay as they are and are read.* The result's new `notes` say what was left and why (no entry, no
   part, nothing selected, no parser) and what was dropped (the converter's counts; a run-level
   control's blocks after the first), one line each.
2. **The document first:** `styles.ensure` for the built-ins the markup names (a failure counted,
   not thrown), `numbering.newList` per list key (bullets each their own, numbered lists one
   definition then `restart`), a hyperlink relationship per address on the control's part with
   the `Hyperlink` style required at save, as `Range.hyperlink` does. The parsed fragment's
   elements are wrapped (`{ name, value }`), so the pass reads through the wrapper (`innerOf`).
3. **The content:** a block-level control takes every block; a run-level one (`SdtRun`, as
   `Range.insertContentControl` makes it; a paragraph's own `insertContentControl` wraps the
   paragraph as Office JS's does) takes the first paragraph's runs and hyperlinks. The control's
   `w:sdtPr/w:rPr` goes onto every run without properties of its own. `isShowingPlaceholder` is
   cleared. The package is the collection's `xhtmlHost`; a collection built without one leaves
   such controls and notes it.
4. **Held by:** the tag and the part read; a block-level control given a heading in its style,
   bold, a link with its relationship and a list with a definition, saved and reloaded with no
   `w:dataBinding` written; a run-level control given the first paragraph, the rest noted; a
   missing entry and a missing parser left and noted. The suite: 775.

**Word check 37, run 2026-10-08 by Jason in Word 2010 and Word 15** (the saves beside the originals
in `test/fixtures/check37/`, commit e490163; compared part by part by the editor's session, and
held by a test in `test/html-binding.test.mjs`): every control kept in both Words with its content -
the block-level control's heading, bold, link, two-item list and table; the run-level control's
first paragraph; the text-bound control showing the escaped markup as text - the tags intact, no
`w:dataBinding` added to the XHTML controls, nothing restyled. Word rewrote its usual parts
(`fontTable`, `webSettings`, `stylesWithEffects` in 2010, the custom XML parts renumbered).

## 9. Picture bindings (2026-10-08)

The specification's section 9.3 binds a control to a node holding base64 image data; so does
Word's own picture content control. Asked by the editor (docx4j-ts-editor ED-005 proposal 45,
accepted and started by Jason 2026-10-08) as part 1 of that proposal, the engine's half; parts 2
and 3 (pictures made in the editor, and its display) are the editor's. Two shapes:

- **(a) Word's picture content control:** `w:sdtPr/w:picture` with a `w:dataBinding`. Word fills
  the control's picture from the node when it opens the document. `applyBindingTo` had skipped
  `control.type === 'Picture'` since CR-002 phase E ("deferred", its section 12).
- **(b) `od:Handler=picture`:** a rich text control bound through the tag's `od:xpath` entry, with
  no `w:dataBinding` (Word has no floating picture control, and a rich text control bound to the
  node would be filled with the base64 as text), as the XHTML bind step reads it (section 8.2).

**What docx4j does** (`bind.xslt`, `BindingTraverserXSLT`; the `width` parameter since 11.1.8,
which the 8.1 XSLT the editor read does not have):

- modes `picture3` (a) and `picture3richtext` (b, no `width`) copy `w:sdtContent` as it is but for
  the first `a:blip`, whose `r:embed` becomes a relationship to a new image part made from the
  node's bytes (`xpathInjectImageRelId`, `createImagePartReturnRelId`): the drawing keeps its
  anchor, wrapping, position and extent (REQ-061). A picture control holding no `a:blip` falls
  back to the pre-3.0 route below, sized from a `wp:extent` it does not have, so at the natural
  size;
- with `width=auto` or `width=N` on the tag (b), `w:sdtContent` is replaced by a `w:p`/`w:r`
  holding a new `wp:inline` (`xpathInjectImage`, `BinaryPartAbstractImage.createImageInline`):
  the image's natural size, scaled down when wider than the page's writable width or, with `N`,
  than `N` twips when that is narrower (`CxCy.scale(imageInfo, page, maxWidth)`); `auto` passes
  no maximum. A value that is neither is parsed as 0, which is `auto` (REQ-062);
- the image part a control showed before stays in the package (a `TODO` in the Java);
- `UpdateXmlFromDocumentSurface` leaves a picture control alone.

**As built** (`src/model/customxml/pictures.mts`; `opendope.mts`'s `selectEntryNode` and
`PICTURE_HANDLER`; `InlinePicture.mts`'s `addImagePart`, the part and relationship without a
drawing, which `addImage` now calls; `test/picture-binding.test.mjs`):

1. **Shape (a) in the text pass.** `applyBindingTo` binds a picture control through `bindPicture`
   with `keep`: the first `a:blip` anywhere in the content points at a new image part and the
   drawing is left as it is, its extent refitted to the picture since section 10.2's E1, as Word's
   is; a picture control holding no picture gets a new inline one at its
   natural size (docx4j's fallback). `setMapping` applies as it writes (CR-002 section 39), so
   mapping a picture control fills it at once. The node's value is base64, a data URL's prefix
   dropped, decoded leniently as docx4j's MIME decoder does. A value that is not an image this
   package reads (PNG, JPEG, GIF, BMP: `imageInfoOf`), or an empty node, leaves the control and is
   noted in the result's `notes`, under the control's title, else its tag, else its id;
   `applyBindingTo` takes an optional `notes` array for it, and `applyBindingsTo` sets
   `result.notes` only when something was noted, as the XHTML pass does.
2. **Shape (b), the picture pass**, `applyPictureHandlersTo`, runs after the text pass and before
   the XHTML pass in `applyBindings`, over the controls whose tag has `od:Handler=picture` and an
   `od:xpath`; synchronous, as nothing in it parses. The entry's node comes from `selectEntryNode`
   (the lookup the XHTML pass does inline, now shared), the width from `pictureWidthOf`: absent
   `keep`, `auto`, or `N` twips. With `keep` the first `a:blip` is pointed at the new part; a
   control with none is left and noted (docx4j's `picture3richtext` would leave it silently).
   Otherwise the control's content becomes one run holding a new inline picture (`addImage`):
   in the first paragraph of a block-level control, whose properties are kept, or as a run-level
   control's content (`setBoundContent`), the text the control held gone.
3. **The width.** The natural size is the image's pixels over the resolution its header declares,
   as `insertInlinePictureFromBase64` sizes a picture (docx4j converts pixels with its configured
   DPI, not the image's: the same departure CR-002 phase C made). It is scaled down, the ratio
   kept, when wider than the text width: the page's writable width (`writableWidthEmu`), or, for a
   control in a table cell, the cell's `w:tcW` when stated in twips (`enclosingCellOf` through the
   `PARENT` pointers; a percentage or `auto` width falls to the page's) **less its left and right
   margins** - the cell's `w:tcMar`, else the table's `w:tblCellMar`, else Word's 108 twips each
   side, the `Normal Table` style's, a table style stating others not being read (Jason's decision,
   2026-10-08, after this section first left the margins in); `width=N` narrows that to `N` twips
   when `N` is smaller. docx4j's `BindingTraverserState` tracks the cell for XHTML images only
   (bind.xslt's v3.3.0 templates), so the cell cap here is an extension of REQ-062, asked for by the
   editor. A body whose container states no width (a header's) scales to `N` alone, or not at all.
4. **The reverse direction.** Built 2026-10-08 once check 38 (item 7) had measured it:
   `updateFromContentControls` writes a mapped picture control's image back to its node as base64
   - the bytes of the image part the first `a:blip` embeds (`updateFromPictureControl`, an
   asynchronous pass after the text controls' since a part's bytes may still be in the container;
   `updateFromControls` leaves the picture controls to it and does not count them), nothing when
   the node holds those bytes already (compared decoded, so Word's line-wrapped base64 is the
   same), when the control shows no picture, or when the blip's part is not an image part. docx4j's
   `UpdateXmlFromDocumentSurface` skips pictures; Word 15 does not, so neither does this. A
   tag-bound control is never written back, as docx4j's is not.
5. **Held by** `test/picture-binding.test.mjs`: a picture control mapped and bound, the blip
   pointing at the new part, the drawing and extent kept, the template image left in the package,
   saved and reloaded with its `w:picture` and binding; the reverse direction leaving it; a floating
   picture (`wp:anchor`, inserted as Word writes one) bound without `width`, its XML the same but
   for `r:embed`, saved and reloaded; `width=20` scaling a 4 x 3 image to 12700 EMU, `width=auto`
   the natural size, `width=4500` a 6000-twip image to 4500 twips in a block-level control that
   keeps its alignment; a 1000-twip cell capping `width=4500`; an empty node, a node that is not an
   image, a missing entry and a tag-bound control with no `a:blip` each left and noted, no image part
   added; a picture control whose node is not an image left and noted under its title; three cells
   of 1000 twips capping `width=4500` at 784, 700 and 900 twips (the default margins, the table's,
   the cell's own); and an SVG value replacing a picture, its part `image/svg+xml`, reloaded, while
   `width=auto` over the same node is left and noted; the write-back of a changed picture, nothing
   when the node holds it already, saved and reloaded; and Jason's check 38 saves (item 7). The
   suite: 787.

6. **SVG** (Jason's decision, 2026-10-08): `imageInfoOf` tells an SVG document by its root element
   (after an XML declaration, comments or a doctype) and gives it the `image/svg+xml` content type,
   the `svg` extension and no pixel size. `addImagePart` therefore accepts one, so a bind that keeps
   the drawing points the `a:blip` at an SVG part; `addImage` refuses one ("has no pixel size to
   place it at"), so a `width` bind over an SVG node is left and noted, as `insertInlinePictureFromBase64`
   refuses it. What Word makes of an `a:blip` that points straight at an SVG part is unmeasured:
   Word 2016 and later write SVG as an `asvg:svgBlip` extension beside a PNG `a:blip`, and Word 2010
   and 15 do not read SVG at all; check 38's 38b control 5 asks (`InlinePicture.imageFormat` reports
   `Svg` for it either way). *Check 38 answered (item 7): Word 2010 and Word 15 keep the SVG part
   and the blip pointing at it and draw a red cross, neither reading SVG; nothing broke. **Word 365
   reads the bare form**: it showed the orange circle, and its save (`38b-handler-bound-word365`,
   Jason, 2026-10-08) rewrote the drawing into Word's own form - a PNG it rasterised itself
   (`image3.png`, 3,367 bytes) as the `a:blip`, the engine's SVG part kept byte for byte under
   the `asvg:svgBlip` extension (`{96DAC541-7B7A-43D3-8B79-37D633B846F1}`). So no fallback is
   needed from this package for a Word that reads SVG, which makes its own; the limitation is Word
   2010 and 15, which show a red cross. Held by the check 38 test. The editor recommends keeping it
   as it is; Jason's decision stands on that measurement.* *Changed 2026-10-18 (CR-002 section 52,
   checks 46 and 47): a bind that keeps the drawing now puts an SVG under the `a:blip`'s
   `asvg:svgBlip` with no `r:embed`, as Word binds an SVG value apart from the PNG Word makes. A raster
   value takes an old `svgBlip` away, and the `a:blip`'s effects stay.*

7. **Word check 38, run 2026-10-08 by Jason in Word 2010 and Word 15** (the saves beside the
   originals in `test/fixtures/check38/`, commit e490163; read here part by part and held by two tests
   in `test/picture-binding.test.mjs`):
   - **Both Words fill a mapped picture control from its node on open.** `38a-picture-template`,
     whose control showed a red 200 x 100 placeholder with the node holding a blue 300 x 150 image,
     opened blue in both, and each save holds the node's bytes as the control's one media part, the
     placeholder part dropped. Shape (a)'s bind matches what Word does for itself.
   - **Word 15 writes a changed picture back to the node as base64.** In
     `38a-picture-changed-word15` (Change Picture on the control, any image from disk) the node's
     value decodes to exactly the new media part's bytes (3,415 bytes, a PNG Word named
     `image1.PNG`). Item 4 is built on that. Word 2010's write-back was not run.
   - The floating `od:Handler` picture and the three `width` ones keep their new images in both
     Words, and Word 2010 opened the `wp:anchor` whose boolean attributes are written as
     `true`/`false` without complaint.
   - The SVG part: item 6, including Word 365's save of the same file.

**Not done, by design:** the image part a control showed before is left in the package, as docx4j
leaves it (removing unreferenced media is a job for a save-time sweep, if ever); EMF, WMF and TIFF
values are "not an image this package reads", since `imageInfoOf` has no header reader for them
(a `keep` bind needs only a content type, and could take them as it takes SVG, once asked for); a
mapped picture control whose node holds a data URL is read, which Word presumably does not do; no
PNG fallback is made for an SVG, there being no rasteriser here.

## 10. A picture control whose node is empty: Word's form (docx4j's check 71, 2026-10-25)

Jason asked docx4j for a Word check on a bound picture control whose node is empty. It found that the two ports and
docx4j's binders write three different things there:
- **This package** leaves the control as it is, its picture kept (section 9, item 2: `pictures.mts`, "the node is
  empty; the control is left as it is").
- **docx4j's XSLT binder** leaves `w:sdtContent` empty.
- **docx4j's NonXSLT and StAX binders** write docx4j's text placeholder run.

docx4j-25 built the check as docx4j's check 71 (`__tmp/cr063/71/` on the share; docx4j CR-063 section 18, `0c4a590ec`,
local). It holds this package's additions: the placeholder reads, `insertContentControl('Picture')`, and the image parts
after node writes. Jason ran it in Word 365 (16.0.20326.20232, PC), Design Mode off, in two rounds.

**Word 365's answers**, as docx4j-25 read them:
- **Word has a form for a bound picture control whose node is empty,** and gives it on opening to every such control,
  whatever the file held:
  - the flag, `w:showingPlcHdr`;
  - one run holding an inline drawing of Word's stock placeholder picture: 1270000 × 1270000 EMU, `docPr` "Picture n",
    `pic:cNvPr` id 0, an `a:blip` with `a14:useLocalDpi` 0, a source rectangle, stretch and fill, no fill;
  - the image, a 1,010-byte PNG (SHA-1 `77e89b28ce48…`), the same as the picture control's in `placeholders.docx`
    (section 63.22 of CR-002).

  This package's case, an existing picture over an empty node, has its picture replaced on opening. So does docx4j's
  empty content. Word's XML Mapping Pane makes the same form, block-level.
- **A node holding a picture:** Word shows the node's picture. It keeps the control's drawing as written and swaps the
  image part's bytes for the node's, with no flag. That is what this package's bind does (section 9).
- **docx4j's text run inside a `w:picture` control makes Word repair the file** (round 1's bisect). This package never
  writes one.
- **Node writes through `CustomXmlPart.setXml` reach the control at once:**
  - a picture into an empty node: shown, the flag cleared, the placeholder drawing's shape kept with its image swapped;
  - a node emptied: the placeholder back, the flag on, a new drawing.
- **The reads:** `type` is `Picture`; `placeholderText` is `null` with the flag on or off; `showingPlaceholderText` is
  `undefined` in this build. This package reads `placeholderText` `null` for a picture control too (CR-002 section
  63.22).
- **`insertContentControl('Picture')`** on a paragraph makes Word's form, block-level, flag on. This package makes a
  block-level control holding an empty paragraph, with no flag.

**Proposed** (for Jason's word):
- **D1: what the binding pass writes for an empty node.**
  - **(a) Word's form**, with Word's stock PNG (a1, licensing being Jason's call) or an image of this package's own (a2).
  - **(b) Empty content, no flag**, as docx4j's XSLT binder writes. Word opened it cleanly and gave its own form.
  - **(c) As now:** the picture kept. Word replaces it on opening, so another reader sees a picture the node no longer
    holds.

  docx4j-25 recommends (b) for all three of docx4j's binders, awaiting Jason. **Recommended here: (b), so the ports agree.**
  It writes nothing Word must undo, needs no image, and Word shows its form on opening. A reader other than Word sees an
  empty control, which is what the node says.
- **D2: what `insertContentControl('Picture')` makes.** Unchanged: a control holding an empty paragraph, no flag. That
  is (b)'s shape unbound. What Word makes of an unbound picture control left so is unmeasured; Word's own is its form.
- **D3: `isShowingPlaceholder` on Word's form** reads the flag, as now. Nothing changes.

**Decided 2026-10-25** (Jason: "the docx4j agent has devised an image of our own for D1 decision (a)"): D1 (a2), Word's
form with an image of the ports' own, docx4j's. D2 and D3 weren't decided.

### 10.1 Implemented: Word's form for an empty node (2026-10-25)

- **The image** is docx4j's `picture-placeholder.png`, Jason's choice among docx4j-25's drafts ("frame20" on the share in
  `__tmp/cr063/placeholder-image/`). It is the pale blue of Word's own, 200 by 200 pixels, with a grey, dash-edged inner
  square: 676 bytes, SHA-1 `e9e4ee21363e5c8d0f3200fd920b03d5e66e4ab7`. docx4j holds it as
  `docx4j-core/src/main/resources/org/docx4j/model/datastorage/picture-placeholder.png` (`394589c18`).
  This package holds it as base64 in `picturePlaceholder.mts` (`PICTURE_PLACEHOLDER_BASE64`).
- **`bindPicture`** writes Word's form for a mapped picture control whose node is empty. That covers `applyBindings`,
  and `setMapping`, which binds at once. The form is the flag, and the control's content one run holding an inline drawing
  of the image at 1270000 EMU square (`picturePlaceholderRun`; `imageRunOf` in `InlinePicture.mts`). It sits in a
  paragraph where the control is block-level (`setBoundContent`).
  - An existing picture is replaced, as Word replaces it on opening (check 71, case 1).
  - The image part is added once per source part, and every control in it shares it.
  - A control already showing its placeholder over a drawing is left as it is. So a rebind adds nothing, and Word's own
    stock picture, or this package's, stays.
- **A node holding a picture** then takes the placeholder's drawing, as before, with its extent kept and the flag
  cleared (case 6). Emptied again, the node gives the placeholder back (case 7).
- **`updateFromPictureControl`** writes nothing back from a control showing its placeholder, so its node stays empty.
- **Unchanged:** a tag-bound control (`od:Handler=picture`) over an empty node is left, with its note. Word fills no such
  control, and docx4j's D11 is about `w:picture` controls.

`picture-binding.test.mjs` holds it: the two controls of check 71's cases 1 and 2 sharing one part, a rebind and the
reverse leaving them, the node's picture and the node emptied, and a save and reload.

**Proposed** (for Jason's word), now that there is an image:
- **D2 revised: `insertContentControl('Picture')` makes Word's form,** the flag and the placeholder picture, as Word's
  own call does (check 71, case 8). That is also what CR-002 section 63.22 does for the kinds that have a placeholder
  entry. Until now this package made a control holding an empty paragraph, with no flag.

**Decided 2026-10-25** (Jason: "D2: yes"). **Implemented** the same day: `showPicturePlaceholder` (`picturePlaceholder.mts`)
gives a picture control Word's form, the flag and the placeholder drawing, one image part per source part. Three routes use
it:
- `Paragraph.insertContentControl('Picture')` on an empty paragraph, a block-level control with the run in a paragraph;
- a range's at a point, a run-level control holding the run;
- the binding pass's empty node (10.1).

Around a paragraph holding a picture, the control keeps the picture, with no flag. `picture-binding.test.mjs` holds it.

**docx4j's D11 (a2)**, implemented by docx4j-25 the same day with the same image (`394589c18`, on `VERSION_17_3_5`), matches this on:
- the flag;
- the drawing, its extent, its `docPr` name and an empty `descr`;
- one image part per source part;
- an existing picture or text replaced;
- a tag-bound control left.

On a rebind, docx4j had replaced a control already showing its placeholder over a drawing with a fresh placeholder
drawing, reusing the part. docx4j-25 then took this package's rule, for parity: such a control is left as it is,
whatever the drawing, and a flag over text or no drawing is rewritten. So the ports agree. docx4j has no call that makes a
picture control, so D2 has nothing there to match.

**One difference: how the image part is found again.** docx4j looks among the source part's related image parts for
one whose bytes are the picture's (`PicturePlaceholder`), so a document saved and loaded again reuses its part. This
package remembers the part it added for each source part in memory (`picturePlaceholderRun`), and an image part's bytes
load asynchronously, which `setMapping` and `insertContentControl` can't wait for. So a control given the placeholder
after a reload adds a second part holding the same 676 bytes, where docx4j would reuse the first. Nothing reads
differently. It is left as it is unless the ports' saves need to agree part for part.

**Word's reading of the form** (check 71's round 3, Jason, Word 365, 2026-10-25; docx4j-25's samples in
`__tmp/cr063/71/d11/`, bound by each of docx4j's three binders, with Word's saves beside them):
- **No repair.** The three files look the same.
- **An empty node shows this picture,** with Word's picture icon drawn in the middle (the picture control's chrome).
  Clicking the icon opens Insert Pictures. A node holding a picture shows it.
- **Word's save keeps the form as it stands:** the flag, the 1270000 EMU extents and the image's own bytes (SHA-1
  `e9e4ee21`), where round 1's unflagged picture was swapped for Word's stock image. It drops the empty `descr`.
- **Word merges image parts with equal bytes on save** (two of the sample's became one) and drops an unused one. So
  the second part this package adds after a reload doesn't outlive a save in Word.

A control in the form is honoured as it is, so the rebind rule above (a control already showing its placeholder over a
drawing left as it is) is Word's too.

### 10.2 The form exported, and how Word fills it (the editor's rounds, 2026-11-12)

**The export.** The editor builds its picture control in its own editing layer, not through `insertContentControl`. It
writes placeholder text with the flag, which Word never fills from the node (its round `picture-dataurl`, Word 365
16.0.20326.20318). Jason, through the editor, 2026-11-12: "yes, core-ts should export its picture placeholder
(showPicturePlaceholder and the two constants)". `showPicturePlaceholder`, `PICTURE_PLACEHOLDER_BASE64` and
`PICTURE_PLACEHOLDER_EMU` are exported from `.` and `./model`. `picturePlaceholderRun` stays internal, since its `scope` is
the drawing ids' scope. A caller building the control itself draws the form with `addImage(part,
PICTURE_PLACEHOLDER_BASE64, scope, PICTURE_PLACEHOLDER_EMU)`. `picture-binding.test.mjs` holds that route, and
`showPicturePlaceholder` turning a text-holding control into the form.

**How Word fills a mapped picture control** (the editor's rounds `picture-dataurl` and `picture-placeholder`, files and
Word's saves in the editor's `packages/editor-model/test/fixtures/pictures-dataurl/`). Word fills one from its node only by
swapping the picture the control already holds, flagged or not. A control holding no picture is never filled:

| The control holds (node: a picture) | Word on open | This package's bind |
|---|---|---|
| This package's form, over a 2:1 picture (`pdu6`) | Silent. The picture shown, flag cleared. **The width kept and the height fitted:** 1270000 × 635000, with `wp:effectExtent r="6350"` | The picture swapped into the 1270000 square: drawn stretched |
| A drawing of the picture's shape (`pdu4`) | Silent; the picture swapped, the extent kept | The same |
| Placeholder text with the flag (`pdu1`, `pdu2`) | Silent; the text and flag kept, unfilled | The text replaced by the picture at its natural size, flag cleared |
| Placeholder text without the flag (`pdu5`) | Repaired ("Word found unreadable content"); the text kept | The same as above, so Word then opens it |
| Empty content, no flag (`pdu7`) | Silent; left empty | The picture at its natural size |

So check 71's repair came from text without the flag. Check 71 bound only 64 × 64 pictures into the square placeholder,
so it couldn't show the height fitted.

**Measuring the fit** (Jason: "do the two more Word cases", 2026-11-12). Bridge set `core-ts-picture-fit`: four files built
by 0.8.0 (`ctpp-*`, a block-level picture control mapped to `/data/pic`, the node holding the picture), each run twice, with a
control set. It ran on bridge `22479f7`, the VM's go 208, Word 365 16.0.20326.20318. All ten jobs opened silently, each pair
agreeing:

| File | The drawing before | The node | Word's save |
|---|---|---|---|
| `ctpp-00-form-wide`, `pdu6` rebuilt | This package's form, 1270000 square, flag | 120 × 60 | 1270000 × 635000, `effectExtent r="6350"`, flag cleared |
| `ctpp-01-form-tall` | The same | 60 × 120 | 635000 × 1270000, `effectExtent b="6350"`, flag cleared |
| `ctpp-02-plain-wide` | A red 64 × 64 picture at 1270000 square, no flag | 120 × 60 | 1270000 × 635000, `effectExtent r="6350"` |
| `ctpp-03-plain-tall` | The same | 60 × 120 | 635000 × 1270000, `effectExtent b="6350"` |

In each save, `wp:extent` and `a:ext` agree, the one image is byte for byte the node's PNG, and the red picture and the part
nothing used are gone. A square box can't tell "fit inside the box" from "keep the box's longer side", since both give
these sizes.

**The confirming case** (Jason: "E1, the fit: stage the one-file case", 2026-11-13). Bridge set `core-ts-picture-fit-2`:
`ctpp-04-wide-box-tall`, an unflagged drawing 100 × 50 points (1270000 × 635000) of a red 128 × 64 picture, the node the
60 × 120 picture `ctpp-01` and `ctpp-03` hold. Fitting inside gives 317500 × 635000; keeping the longer side, 635000 × 1270000.
It ran twice, with a control set, on bridge `22479f7`, the VM's go 214, Word 365 16.0.20326.20318, every job silent. Both
saves: `wp:extent` and `a:ext` **317500 × 635000**, `effectExtent r="6350"`, the one image the node's PNG byte for byte.

**Word fits the node's picture inside the drawing's box, keeping its aspect ratio, with the flag or without it.** `pdu4`, a
box already of the picture's shape, is the same rule. The `effectExtent` of 6350 EMU, half a point, on the shortened side is
Word's and unexplained.

**Decided** (Jason, 2026-11-13):
- **E1: the fit. Built 2026-11-13**, after the confirming case Jason asked for first ("E1, the fit: stage the one-file
  case"). When the bind swaps a node's picture into a mapped picture control's drawing, the extent becomes the picture
  fitted inside the drawing's box, keeping its aspect ratio, as Word does (`wp:extent` and `a:ext` alike), whether or not
  the flag is on. Before, the extent was kept, so a picture of another shape was drawn stretched. As built:
  - `bindPicture`'s keep path, through `fitDrawing` and `fitInsideBox` in `pictures.mts`. It applies where Word fills
    the control: Word's picture control with a `w:dataBinding`. The aspect ratio is the image's pixels over its declared
    resolution, as `naturalSizeEmu` reads it. The box is the `wp:inline` or `wp:anchor` whose `pic:pic` holds the blip;
    a blip anywhere else keeps its box.
  - A tag-bound control (`od:Handler=picture` without `width`) keeps docx4j's extent (REQ-061): Word never fills one.
  - An SVG has no pixel size, so its box is kept.
  - `effectExtent` is left as it is. Word's 6350 is unexplained.
  - The box is the drawing as it stands, so a bind after a picture of another shape fits inside the last one's box, as
    Word's open would. A second bind of the same picture changes nothing.
  - A floating picture is fitted by the same rule. Word was measured on inline pictures only.
  - **Tests:** `test/picture-fit/` holds the two rounds: each input, Word's save and the bridge's `result.json`, copied
    unedited from `bridge/portfolio/<case>-a/` with a SHA-1 manifest, and `build.mjs`, how the inputs were built. In
    `picture-binding.test.mjs`, each case bound here gives Word's extent, `a:ext` and image, with the flag cleared, and
    holds through a second bind and a save. A floating picture is fitted, and a tag-bound one keeps its extent. The
    editor's `pdu6` now binds to Word's 1270000 × 635000 too. Five mutants, each caught: no fit; the fit on a tag-bound
    control; `a:ext` left; cover rather than contain; and the box's longer side kept, which only `ctpp-04` catches.
  - Word 2010's and Word 2013's saves of check 38 refit as well, one EMU short on one side (1904999 × 952500,
    1905000 × 952499, over this package's and the template's 1905000 × 952500). Their rounding isn't followed.

- **E2: the rows where this package fills and Word doesn't** (text flagged or not, empty content). **Decided 2026-11-13**
  (Jason: "E2 recorded as a difference from Word"): the bind keeps filling them, a recorded difference. The bind is the
  file's producer, and the picture it writes is shown by every reader and refilled by Word from then on. Following Word
  would leave text or nothing over a node holding a picture, and the repair for unflagged text. Nothing in the code
  changes. `test/picture-fit/` also holds five of the editor's files with Word's saves (`pdu1`, `pdu4` to `pdu7`, copied
  unedited from its `513fa39`). `picture-binding.test.mjs` holds each Word save as the table above has it, and this
  package's bind of each: Word's extent and image where Word fills, the node's picture at its natural size where it
  doesn't.

## 11. Word fragments (`od:progid=Word.Document`), and Word's own mapped rich text over Flat OPC (2026-11-11)

**Status:** Implemented 2026-11-11, released in 0.8.0 (2026-11-11). This is the engine's half of the editor's ED-005 proposal 46 (parts 1 and 2,
with part 1's processor options). Jason accepted the proposal the same day with decisions (a) to (f) as recommended: "accept
(a) to (f) as recommended; start implementation". The editor asked for this section on 2026-11-11.

**Specification:** "Word Fragments": the control receives a Word document serialised as Flat OPC (`pkg:package`), escaped
as text in the data element.
- REQ-059: the control's content is replaced with a `w:altChunk` whose part holds the Flat OPC, or with the equivalent
  WordprocessingML.
- REQ-060: the control is block-level or in a table cell.
- Controls inside a fragment aren't bound, and fragments don't nest.

**Counterpart:** docx4j's `BindingTraverserXSLT.convertFlatOPC` (the altChunk route) and
`BindingTraverserCommonImpl.applyImportedContent` (where the content goes).

### 11.1 What Word does (the editor's check, part 6(a))

The goldens are in `test/fragments/`, copied unedited from the editor's `c71ebd6`
(`packages/editor-model/test/fixtures/fragments/`) with a SHA-1 manifest. Its README is copied as `EDITOR-README.md`. The
inputs were built by hand as XML and run through the portfolio's Word bridge (`22479f7`) in Word 365, in compatibility modes
12 and 15. Every file opened silently.

- **46a** (docx4j's altChunk inside the `od:progid` control): Word resolved the chunk, and the control stayed around the result
  with its tag and `w:id`.
  - **Styles:** a style both define is the document's (Heading 1). A style the document lacks is copied (FragmentNote,
    FootnoteText, FootnoteReference). Word also makes a linked FootnoteTextChar.
  - **Lists:** the fragment's list became a new `w:num` over a new `w:abstractNum`, its items I and II, and the document's
    list went on at 3.
  - **Kept:** the footnote, in a notes part Word made; the picture, as a new part; the table; the inner control, with its tag
    and `w:id`.
  - **Dropped:** the fragment's landscape section.
- **46b** (the same, with `w:matchSrc`): as 46a, but the fragment's paragraph and character styles are written as direct
  formatting on its body's paragraphs, marks and runs, with `w:pStyle` and `w:rStyle` gone. The styles are copied all the
  same. The footnote's own content keeps its styles.
- **46c** (the template as authored):
  - Word filled the rich text control mapped by `w15:dataBinding` to the Flat OPC node, reconciled as 46a's chunk was, and
    kept the mapping on its mode-15 save.
  - The plain text control mapped to the same node kept its placeholder.
  - The `od:progid` control kept its placeholder. Word knows nothing of `od:progid`.

### 11.2 Decisions

The proposal's (a) to (f), as accepted, and how each is built here:

| | Decided | Here |
|---|---|---|
| (a) | Route (i), the content resolved, is the default; docx4j's altChunk (ii) is an option | `applyBindings({ fragments: { route: 'resolve' \| 'altChunk' } })` |
| (b) | Styles and numbering reconciled by Word's own rule (46a), and `keepSourceFormatting` as Word's `w:matchSrc` (46b) | `importFlatOpc` (`src/model/content/fragments.mts`); `fragments.keepSourceFormatting`, which on the altChunk route writes `w:altChunkPr/w:matchSrc` |
| (c) | The reverse direction (a control's content written to its node as Flat OPC) is left out | `updateFromContentControls` leaves such a node alone, as before (`holdsFlatOpc`) |
| (d) | Word's own `w15`-mapped rich text over Flat OPC is resolved too | `fragments.w15FlatOpc`: `'resolve'` (the default) or `'leave'` |
| (e) | The editor's Data tab makes Word's form | The editor's |
| (f) | Such a control's mapping is kept, or dropped on request | `fragments.w15Mapping`: `'keep'` (the default) or `'drop'`, which removes the `w15:dataBinding` alone |

The engine's own:
- **D1. Which controls:**
  - A control is tag-bound when its tag has `od:progid=Word.Document` and an `od:xpath` entry, and it carries no
    `w:dataBinding`, as XHTML's are (section 8.2).
  - A control is `w15`-mapped when it is rich text, carries a `w15:dataBinding`, and its node holds a `pkg:package`.
  - The pass runs last, after the text, picture and XHTML passes, over the same controls and every branch, as theirs do.
- **D2. Placement** follows docx4j's `applyImportedContent`:
  - a block-level control's content is replaced;
  - a cell-level control's cell takes the content and keeps its own properties;
  - a block control in a cell, and a cell-level control's cell, end with a paragraph (CR-002 section 55);
  - a run-level or row-level control is left, with a note (REQ-060, REC-006).
  - The control's showing-placeholder flag is cleared, and the new paragraphs get `w14:paraId`s where the story uses them
    (CR-002 section 66).
- **D3. Styles are matched by `w:styleId`.**
  - A copied style loses `w:default`, so the document keeps its own default.
  - A style's chain is followed only where the style is copied. A style the document has keeps the document's chain.
  - Word may match by name. A fragment whose id and name disagree with the document's isn't measured.
- **D4. Lists:**
  - each `w:numId` the content, its notes or a copied style names becomes one new `w:num` and `w:abstractNum`;
  - the new `w:abstractNum` gets a fresh `w:nsid`, so Word can't take it for the document's;
  - the `w:num` keeps its `w:lvlOverride`s;
  - a numbering part is made empty where the document has none.
- **D5. Notes:**
  - a footnote or endnote the content references is copied under the next free id, its reference rewritten, and what its
    relationships reach copied beside the notes part;
  - a notes part is made where there is none, holding Word's two separators (Word's own save also writes `w:footnotePr` in
    the settings, which isn't done here; part 6(b) will say whether Word minds);
  - in a header or a footer, where a note has no place, the reference is dropped with a note.
- **D6. Dropped, each counted in `BindingResult.notes`:**
  - comments' ranges and references (unmeasured: the check's fragment held none);
  - a section break inside the fragment.
  - The fragment's final section is dropped as Word drops it, with no note, since every Word document has one.
- **D7. Ids made fresh only where the document already uses them:**
  - a bookmark's (its start and its end alike);
  - a control's `w:id`;
  - a drawing's `wp:docPr` id.
  - Each is checked against the main part, every header and footer already read, and the notes parts.
  - A paragraph's `w14:paraId` isn't checked; a clash is one in two billion.
- **D8. What the pass can't do is noted and left**, never thrown:
  - no entry, no part, nothing selected;
  - a node holding no `pkg:package`;
  - a package that can't be read, or that holds an element Word doesn't know (`contentOf`'s CR-026 D12 refusal).
- **D9. Counting:**
  - A tag-bound control counts in `bound`, then in `updated` or `skipped`.
  - A `w15`-mapped control was already counted by the text pass as bound and skipped (`holdsFlatOpc`). Once resolved it moves
    from `skipped` to `updated`.

### 11.3 As built

- **`src/model/content/fragments.mts`: `importFlatOpc(flatOpc, target, { target: part, keepSourceFormatting })`.**
  - It returns `{ content, dropped }`. The parts, styles, lists and notes the content needs are already in the document.
  - It reads the package through `contentOf`'s `loadFlatOpc`, now shared in `ooxml.mts`, and copies what the content's
    relationships reach through `copyReferencedParts`, now exported.
  - `keepSourceFormatting` uses the source package's resolver: `getChainPPr` and `getChainRPr`, a style's chain without the
    document defaults.
    - The paragraph's own `w:pPr` is applied over the chain, and the style's run properties are applied under the mark's and
      every run's.
    - A run's character style is a level between, its toggles combined by `applyStyleLevel`.
    - Then `w:pStyle` and `w:rStyle` go.
    - A paragraph naming no style takes the fragment's default paragraph style's chain.
- **`src/model/customxml/fragments.mts`:**
  - `applyFlatOpcBindingTo(control, parts, host, options)` handles one control. It is exported beside `applyXhtmlBindingTo`
    for the editor's refresh.
  - `applyFlatOpcBindingsTo` is the pass.
  - `isFragmentBound` and `isW15FlatOpcMapped` say which controls it takes.
  - The altChunk route writes docx4j's form:
    - the node's text, with an XML declaration prefixed where it has none, as an `AlternativeFormatInputPart` named
      `chunkN.xml` beside the control's part, typed `application/xml`;
    - an `aFChunk` relationship;
    - `w:altChunk` as the control's content.
- **What a run added is reported** (the editor's request, 2026-11-11): `importFlatOpc`'s `created`, and the outcome's, list
  - the `w:num` and `w:abstractNum` ids added;
  - the style ids copied;
  - the part names added: pictures and other targets, and a notes, numbering or styles part made. On the altChunk route it is
    the chunk's part alone.

  A caller that binds the same control again, such as the editor's refresh, can then remove what the run before made once
  nothing uses it. The removal is the caller's, and the pass keeps no record between runs.
- **`CustomXmlPartCollection.applyBindings({ html, fragments })`** runs the pass when the collection has a `fragmentHost`
  (the package). Without one, such controls are left with a note.
- **Behaviour change for existing callers:** `applyBindings` now fills Word's own `w15`-mapped rich text over Flat OPC by
  default. docx4j's `invoice2013.docx` has one, its terms. Its content is replaced by the package's body, as Word replaces it
  on open, where the text pass alone left it as stored. `customxml.test.mjs` now holds it so. `w15FlatOpc: 'leave'` keeps the
  old behaviour.

### 11.4 Tests

`test/fragments.test.mjs`, 19 tests:
- **The manifest**, and which controls each form takes.
- **In both compatibility modes:**
  - the `od:progid` control resolved, held to Word's resolution of docx4j's chunk (46a), paragraph for paragraph. Each
    paragraph is compared on its text, its properties, the list it reads in (by format), each run's properties, its notes'
    text and its pictures. The tables' borders and cells, the inner controls' tags and ids, and the pictures' bytes are
    compared too.
  - the `w15` control, held to what Word filled it with on open (46c);
  - `keepSourceFormatting`, held to Word's `w:matchSrc` (46b).
- **Word's reconciliation:**
  - the document's Heading 1 kept;
  - FragmentNote and FootnoteReference copied as Word copied them;
  - FootnoteText as Word copied it, less the link to Word's FootnoteTextChar, which isn't made here;
  - the list labels, as the text model reads them, Word's: 1, 2, I, II, 3;
  - one section, the document's.
- **A save read back:** no warning, no misplaced content.
- **The altChunk route against docx4j's 46a and 46b forms:** the content, the relationship, the part's bytes and type.
- **`w15Mapping`:** the mapping kept as Word keeps it, then dropped alone. **`w15FlatOpc: 'leave'`**.
- **Placement:** a block control in a cell, a cell-level control, a run-level control.
- **What's dropped and the ids:** a section break and comments inside the fragment, a bookmark and a control's `w:id`
  colliding with the document's.
- **A header:** its parts beside the header, the note's reference dropped.
- **What's left with a note:** no entry, a text node, nothing selected, a package that can't be read; and
  `applyFlatOpcBindingTo` on one control.
- **A document without the parts**, which are made; a copied style without `w:default`.
- **`created`**, on a first run, on the same control bound again (a new list and picture part, no styles, the notes part already
  there), and on the altChunk route.

Seven mutants of the import, each caught: notes not copied, lists not copied, styles not copied, ids not made fresh,
`w:pStyle` kept, an inner section kept, `w:default` kept.

### 11.5 Known differences, and what is open

- **Word's own additions, not made here:**
  - the linked character style for a copied paragraph style (FootnoteTextChar);
  - `w:tblInd`, `w:tblCellMar`, `w:tblLook` and per-row `w:tblPrEx` on the fragment's table;
  - `w:noProof` on the picture's run;
  - an `w:rPr` in the control's `w:sdtPr`;
  - `w:footnotePr` and `w:endnotePr` in the settings, and an endnotes part.

  The tests compare around them.
- **A bind run again adds the fragment's lists again.** Each run makes new `w:num`s and `w:abstractNum`s, and those of the
  run before stay in the numbering part, unused, as its picture parts do. Word's own refill on open does the same, as far
  as anyone has looked. `created` says what each run made, so a caller that binds again (the editor's refresh) removes what
  nothing uses any more.
- **The text model reads a plain text control mapped to a Flat OPC node as the node's text** (REQ-509, docx4j's
  `BoundValues`), the escaped package, where Word 365 shows the control's placeholder (46c control (2), both runs). The
  bind's text pass leaves such a control (`holdsFlatOpc`), so only the reading differs. It is a reading shared with docx4j's
  text model, so it goes to the WD and Jason, not changed here. `fragments.test.mjs` pins it.
- **`insertOoxml`**: done, section 11.6.
- **Part 6(b), done 2026-11-11** (the editor, through the bridge, over `f3ce1cc`, on 46c): all three outputs opened silently,
  with no repair.
  - The resolved route (46d): Word's save equals this package's output paragraph for paragraph, and equals Word's own
    resolution of 46a and fill of 46c; Word refilled the `w15` control on open to the same content.
  - The altChunk route (46e): resolved as 46a's.
  - `keepSourceFormatting` (46f): equals 46b's `w:matchSrc`.
  - Word added only its usual DefaultParagraphFont, TableNormal and NoList, not FootnoteTextChar (which it makes only when it
    resolves an altChunk itself), and merged the two identical pictures into one part. So nothing left out above is anything
    Word needs.
  - The saves are the editor's (`fixtures/fragments/46d-word365.*` to `46f-word365.*`, its branch `fragments-engine` at
    `5ca9643`).

### 11.6 `insertOoxml`, as Word 365's (2026-11-11)

**Decided** (Jason: "insertOoxml - check word first - ask portfolio to do it via word bridge"). Word's own `insertOoxml` was
measured first, and its rule became the default. CR-002 open question 5 is settled by it.

**Word's run** was the portfolio's bridge round `insertooxml-46`, Word 365 16.0.20326.20232, the `-2` run of 2026-11-11. It used
the check verb: Office JS's own `insertOoxml` in a task pane, read back straight after the insert. The input was
`io46-template-no-w15.docx`, 46c with only its `w15` control removed, which Word would otherwise have filled from the same
fragment on open. The files are in `test/fragments/io46/` with a SHA-1 manifest. Every case opened silently.
- **Case 1, `Range.insertOoxml` Before a paragraph:** the merge is 46a's.
  - The document's Heading 1 is kept.
  - FragmentNote, FootnoteText and FootnoteReference are copied, and Word adds FootnoteTextChar.
  - The fragment's list becomes a new `w:num` over its own `w:abstractNum`, items I. and II., and the document's list stays
    1, 2, 3.
  - The footnote is copied, the inner control kept with its tag and `w:id`, and the landscape section dropped.
- **Case 3, `ContentControl.insertOoxml` Replace:** the same merge, inside the control.
- **Case 4, the package without its styles and numbering parts:**
  - The fragment's Heading 1 paragraph reads as Normal, though the document defines Heading 1: a style the package doesn't
    define reads as the default.
  - Its list becomes a new one over Word's default definition (nine decimal levels, `%1.` to `%9.`, indented 720 twips more each
    with a hanging 720 and a tab stop there), not the document's list of the same number.
  - The footnote is still copied.
- **Case 2**, the package inserted twice, didn't run its second insert: the script looked for a paragraph the first insert had
  joined (below). It records case 1's state.

**As built:**
- `Body`, `Paragraph` and `Range.insertOoxml` read a `pkg:package` through `insertedContentOf`, which calls `importFlatOpc`
  wherever the body is in a WordprocessingML package. A bare fragment, or a body with no such package, takes `contentOf` as before.
- `importFlatOpc` gained case 4's two rules, so the bind pass reads such a package the same way:
  - a style reference the package doesn't define is removed;
  - a list it names and doesn't define is a new one over Word's default.

  The old behaviour joined the document's list of that number and kept the reference.
- Tests in `fragments.test.mjs`:
  - case 1, held to Word's paragraphs, styles, lists by format, footnote, controls and sections;
  - case 3, paragraph for paragraph;
  - case 4: the style read as Normal, Word's nine levels, the document's list unbroken;
  - a bare fragment as before.

  Three mutants, each caught: insertOoxml not reconciled, undefined styles kept, no default list.

**Known differences:**
- **Word joins the package's last paragraph to the paragraph it is inserted Before** (case 1: "...portrait A4.After the
  control.", one paragraph, as a paste does). Settled by section 11.7: this package now joins as Word does.
- **The plain text control (2) in Word's run showed the escaped Flat OPC as its text**, filled from its node at the check's
  open. In 46c's saves, beside the `w15` control, it showed its placeholder. This was a check's open for editing, not a save's,
  so it is a lead for REQ-509 (section 11.5), not a result. The tests set that one paragraph beside this package's own.
- **Part 6(b), the engine's two outputs through the Word bridge, is the portfolio's** once part 1 is in a release. The
  route-(i) save of 46c (both controls) and the altChunk route's are this package's to give it.

### 11.7 `insertOoxml` joining paragraphs, as Word 365's (2026-11-11)

**Decided** (Jason: "Paragraph joining: do the bridge case so we can follow Word"). Section 11.6's case 1 showed Word joining the
package's last paragraph to the paragraph it went Before. The portfolio's bridge round `insertooxml-join` measured which
paragraph's properties each join keeps.

**The round:**
- Word 365 16.0.20326.20232, bridge `22479f7`, 2026-11-11, eleven Office JS checks, every one silent.
- A hand-written template: five paragraphs with distinct styles, alignment, indents and mark and run properties.
- Three packages:
  - `pkg3`: a FragFirst paragraph, a plain one, and a FragLast one with a mark and a coloured run;
  - `pkgTable`: a FragFirst paragraph and then a table;
  - `pkg1`: a single FragLast paragraph.
- The files are in `test/fragments/ij/`, with a SHA-1 manifest.

**Word's rule**, as a paste. The insertion point is a text offset in a paragraph P:
- **One paragraph goes in inline** (ij08): its runs at the offset, P keeping its properties. FragLast is not applied.
- **Otherwise P is split at the offset:**
  - **The package's first paragraph takes the text before the offset, in its own properties.** Where nothing comes before, it
    stands alone (ij01, ij09a). In ij03, ij06b and ij09b it read "Bravo middle First package paragraph." in FragFirst, Bravo's
    right alignment gone.
  - **The paragraphs between go in whole.**
  - **The package's last paragraph takes the text after the offset, in P's properties, its mark's run properties too.** In ij01
    it read "Last package paragraph.Alpha target." with Alpha's TargetStyle, indent and italic mark, FragLast's alignment, indent
    and underlined mark gone. Where nothing follows (ij06b), it is P's properties holding the package's text.
  - **Each run keeps its own properties:** the package's blue run, Alpha's bold one.
- **A package ending with a table** leaves P whole after the table (ij07).
- **The insertion points:**
  - `Range` `Before`: the range's start.
  - `Range` `After` a range holding its paragraph's mark: the next paragraph's start (ij02, joined to Delta).
  - `Range` `Replace`: where the range's content was (ij03).
  - `Paragraph` `Start` and `End`: the paragraph's start and end (ij06a, ij06b).
  - `Body` `Start` and `End`: the first paragraph's start and the last's end (ij09a, ij09b).
- **`Paragraph.insertOoxml` `Before` and `After`** are refused by Office JS, `InvalidArgument` (ij04, ij05).
- The `Range` `insertOoxml` returns holds the package's text alone.

**As built:**
- `placeBlocksAt(p, offset, elements)` in `spanEdits.mts`. It uses `splitParagraph`, or `splitAtEnd` at the end, as a paragraph
  break splits a paragraph, so P keeps its identity, its section break and its mark. The head takes the package's first
  paragraph's `w:pPr` and its runs; P takes the last paragraph's runs at its start.
- A bound block control refuses it first, with `GeneralException` (CR-002 section 61).
- `Range.insertOoxml`, `Paragraph.insertOoxml` `Start` and `End`, and `Body.insertOoxml` `Start` and `End` (where the body's
  first or last block is a paragraph) place through it.
- **Kept as before, not measured:**
  - `Paragraph.insertOoxml` `Before` and `After` stay this package's own: the blocks whole beside the paragraph, where Office JS
    refuses them.
  - `Range` `Replace` with a package that doesn't start and end with a paragraph (a table alone: after the paragraph, then its
    text taken; `table-rules.test.mjs`).
  - `Range` `After` where no paragraph follows.
  - `Body` `Start` or `End` where the edge block is a table.
  - Under tracking, the head's new properties are written with no `w:pPrChange` (not measured).
- **Behaviour changes:**
  - one paragraph at a body's `End` now joins the last paragraph inline;
  - a package's first paragraph joins the body's last paragraph.

  `br-placement.test.mjs` and `content-c.test.mjs` hold the new forms.

**Tests:**
- `fragments.test.mjs`:
  - each of the nine checks Word ran, block for block: each paragraph's `w:pPr` and its runs, adjacent runs alike in properties as
    one, as Word writes them;
  - the two refused, as this package's own;
  - section 11.6's cases 1 and 4, now Word's paragraphs exactly.
- Three mutants, each caught: the head keeping its own properties; `After` a whole paragraph staying in it; the join without
  the bound-control check.
