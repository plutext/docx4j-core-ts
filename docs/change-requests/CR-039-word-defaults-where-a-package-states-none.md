# CR-039: Word's defaults where a package states none (docx4j CR-085)

**Status:** Phase 1 built 2026-12-29 (Jason: "run the Word check then start CR-039"), as section 6.1 records, and released in 0.10.0 (2027-01-02).
Every decision is made: D1, D3 and D4 are (a) as recommended and built (Jason, 2026-12-29: "yes", to "Do you confirm D1, D3
and D4 as built"). Proposed 2026-12-13. Jason answered "yes to all 4" to a list whose first two items were "CR for
Word's defaults: should I draft a CR to port docx4j CR-085? I recommend it." and "East Asian and right-to-left probe: do
you want it in that CR's first phase?".
- **Phase 0 is done** (sections 4 and 4.1): Word check 85, the bridge round `core-ts-word-defaults-scripts`, ran on
  14 December 2026 (Jason: "Yes, run check 85"). With no theme part, Word draws East Asian and right-to-left text in
  the 2023 theme's per-script fonts, by `w:themeFontLang`, as with the theme.
- **D2 is decided (a)** (Jason: "decisions as recommended", 15 December 2026): this package follows check 85 as
  docx4j does. docx4j has already made the change, `7acd34e4f` on `VERSION_17_3_9`, pushed (docx4j-76, 15 December
  2026), so nothing waited on docx4j; section 3.1 is what phase 1 ports.

**Counterparts:**
- docx4j CR-085: accepted, phases 0 and 1 done 2026-12-13, released in 17.3.9 (2026-12-17). The rule is `ab4ea1dfa`, the
  cell margins `bcd226ab7`, a style activated through the resolver `9a4eba48d`, a paragraph with no style `77d96dad5`,
  and the phase's close `605cf60dd`. The East Asian note is `c8bd76ba8`. Phase 1b's three style rules are `34b1c918b`
  (section 1.1).
- docx4j `7acd34e4f` (CR-085, 14 December 2026, on `VERSION_17_3_9` and pushed): check 85's faces with no theme part,
  in `RunFontSelector`, `CJKToEnglish` and `FontFallback`, held by its `ThemelessScriptFontsTest` (section 3.1).
- The editor: the portfolio passed it the rule on 13 December 2026. It reads effective formatting through this
  package's resolver, and its `packages/editor/src/app/format.ts:148` decides the defaults' presence for its own
  layer view. Nothing in the editor reads that flag.

## 0. Summary

A package can leave Word's document defaults unstated: no styles part, a styles part with no `w:docDefaults`, an empty
`w:styles` or `w:docDefaults`, or a `w:docDefaults` with no `w:rPrDefault` or no `w:pPrDefault`. Word then sets text in
its own new-document defaults: the theme's minor font (Aptos where there is no theme part), 12 pt, `w:kern` 2, 8 pt
after and line 278 auto. Where the element is there, even empty, Word keeps the standard's defaults: Times New Roman
10 pt, single, no spacing. docx4j CR-085 measured this per element on Word for Windows and for Mac (36 probes), and
docx4j 17.3.9 follows it.

This package reads an absent element as the standard's defaults, which only a present element should give. So it
reads 10 pt Times New Roman with no spacing where Word sets 12 pt Aptos with 8 pt after. That affects:
- the resolver's effective properties;
- the content API's `Font` and `Paragraph` reads;
- the fonts in use;
- the inspector's properties.

It also gives a table in a package with no table style cell margins of 108 twips, where Word gives 10.

Proposed: docx4j's rule, in one place every reader takes (`DocumentDefaults`), and its cell margins. Nothing is
added to the package on a read; this package already adds nothing there.

## 1. What Word does (docx4j CR-085 §1, measured)

Rounds word-defaults, word-defaults-modes and word-defaults-2: Word 365 for Windows (16.0.20326.20318 and .20440) and
Word for Mac 16.115.3, which agree within 0.03 pt. The probes are wdd01 to wdd36 in docx4j's
`docx4j-core-tests/src/test/resources/word-defaults/`, built by `docx4j-layout-fidelity/tools/word_defaults_probes.py`.

**The rule, per element:**
- **No `w:rPrDefault`:** Word's run defaults:
  - `w:rFonts` asciiTheme and hAnsiTheme `minorHAnsi`, eastAsiaTheme `minorEastAsia`, cstheme `minorBidi`;
  - `w:kern` 2;
  - `w:sz` and `w:szCs` 24;
  - no `w:lang` (D4 (a) there).
- **No `w:pPrDefault`:** spacing after 160, line 278 auto.
- **What counts as absent:** no styles part, an empty `w:styles`, no `w:docDefaults` and an empty `<w:docDefaults/>`
  all count as both elements absent.
- **What counts as present:** an element that is there is present whatever it holds. That includes `<w:rPrDefault/>`,
  `<w:pPrDefault/>`, an empty `w:rPr` or `w:pPr`, and an `rPr` holding only `w:lang`. It keeps the standard's
  defaults: 10 pt, Times New Roman, no spacing. `<w:pPrDefault/>` is a form Word itself writes, in 1,125,791 of docx4j's
  survey's documents.
- **A Normal style** applies over Word's defaults as over stated ones (wdd28, wdd29).
- **Headers and footers** take the same defaults as the body.

**The face with no theme part is Aptos,** the 2023 theme's minor font, at every compatibility mode from 11 to 15, on
both Words. A theme part decides the face: the 2013 theme gives Calibri at mode 12.

**A table's cell margins.** Where the package has no table style at all, or no styles part, Word's save writes
`w:tblCellMar` left and right 10, and draws the text 0.74 pt inside a 0.5 pt border. A table style named Normal Table
gives 108, whether it states nothing (wdd35) or 108 (wdd36).

**Not measured:**
- whether the values come from the installation's Normal template (docx4j's D5 (a));
- East Asian and complex-script runs with no theme part (phase 0 here).

### 1.1 Three style rules (docx4j CR-085 phase 1b)

These were measured by the rounds normal-default and style-fallbacks, where Windows and Mac agree. docx4j built them at
`34b1c918b`, registered as docx4j/CR-085.1b (portfolio `be14b10`). The fixtures are wnd01 to wnd10, wcs01 to wcs08
and wps01 to wps05 in docx4j's `word-defaults/` resources, and Word's numbers are in `StyleFallbacksTest` and
`StyleFallbacksPdfTest`. The portfolio passed them on 14 December 2026.

| Rule | Word | Here today |
|---|---|---|
| (A) The default paragraph style | A style marked `w:default="1"` wins (`w:default="0"` counts as unmarked). With none marked, the default is the paragraph style whose `w:name` is "Normal" and which isn't `w:customStyle="1"`, by name, not id. Otherwise there is none | A marked default only (`PropertyResolver.init`). With none marked there is none, and "No default paragraph style!!" is logged. **Differs** where no style is marked |
| (B) Normal Table | A table style named "Normal Table" is Word's built-in, with 108 twips whatever it states, unless it is `w:customStyle="1"`; then it applies as written. A table that resolves to no style, in a package with no built-in Normal Table, gets 10 twips left and right | By name, whatever `w:customStyle` says (`isNamedNormalTable`); 108 wherever the built-in stands in (section 2). **Differs** for a custom "Normal Table" and for the 10 |
| (C) A `w:pStyle` naming no paragraph style | A `w:pStyle` naming a character style (even one `w:link`ed to a paragraph style), a table style or a missing style gives the default paragraph style | A missing style gives the default (`existingParagraphStyle`), which **agrees**. A character or table style that exists is taken as the paragraph's style, which **differs** |

**The load survey** (docx4j CR-085 §4): 75,604 of 3,242,806 Common Crawl documents change under the rule, most of them
PHPWord's, which states a `w:rPrDefault` but no `w:pPrDefault`.

## 2. What this package did before phase 1

Checked in the code, 13 December 2026:

| Form | Here | Word |
|---|---|---|
| No `w:rPrDefault`, by any of the forms above | `PropertyResolver.init` (`PropertyResolver.mts:378`) takes an empty `w:rPr` and makes `w:sz` 20 explicit; with no `w:rFonts`, `RunFontSelector.defaultFontOf` gives Times New Roman; no kern | the minor theme fonts, 12 pt, kern 2 |
| No `w:pPrDefault` | an empty `w:pPr`: no spacing | after 160, line 278 auto |
| An element present, even empty | 10 pt, Times New Roman, no spacing | the same, by accident: the resolver tests `rPrDefault.rPr`, not the element, so it can't tell `<w:rPrDefault/>` from an absent one |
| No theme part | the minor and major Latin faces are `pkg.fonts.defaultTheme`'s, `'2023'` by default (Aptos), at any mode | Aptos |
| No table style at all | the built-in Normal Table stands in: 108 left and right (`WORD_DEFAULT_CELL_MARGIN_TWIPS`, `PropertyResolver.mts:154`) | 10 |
| A read | adds no styles part: the resolver keeps private copies (CR-015 phase 3) | adds none |

**Other code that reads the defaults directly:**
- `fontsInUse` (`src/model/fonts/fontsInUse.mts:182`) takes the styles part's `w:rPrDefault` `w:rFonts`, so with the
  element absent it counts no default face. docx4j's `MainDocumentPart.fontsInUse()` now counts the rule's.
- The picture binding's fit (`src/model/customxml/pictures.mts:140`, CR-005 section 10.2) takes 108 where neither the
  cell nor the table states a margin.
- The inspector's `InspectStyles` (`InspectWalk.mts:759`) reads `w:docDefaults` from the DOM, as docx4j's
  `InspectWalk.Styles` does. CR-085 left docx4j's inspector alone, so this stays.

**The parity goldens.** None of the 62 property-golden fixtures lacks `w:rPrDefault` or `w:pPrDefault`, and every one
holding a table has a table style. 28 of them have no theme part and already agree. From that this section concluded that
goldens recut from a docx4j release with CR-085 shouldn't move. **That was wrong:** 55 of the 62 do. The harness also asks
for each style's properties by its id, as if a `w:pStyle` named it, which is where rule C shows (section 6.1).

## 3. The change

- **`DocumentDefaults`** (`src/model/properties/documentDefaults.mts`, exported on `./model`), docx4j's
  `org.docx4j.model.styles.DocumentDefaults`:
  - `of(styles | docDefaults | undefined)`;
  - `rPr()` and `pPr()`: copies of what is stated, or `wordRunDefaults()` / `wordParagraphDefaults()` where the
    element is absent;
  - `statesRunDefaults` and `statesParagraphDefaults`;
  - the constants `WORD_SZ` 24, `WORD_KERN` 2, `WORD_SPACING_AFTER` 160 and `WORD_SPACING_LINE` 278.
- **`PropertyResolver.init`** takes its two defaults from it. The 10 pt of a present `w:rPr` with no size stays made
  explicit there, as now. Word's 12 pt counts as a stated size for the table-style size exception
  (`docDefaultsStateSize`), as docx4j's does.
- **`fontsInUse`** counts the rule's fonts.
- **The cell margins:** `getEffectiveTableStyle` puts 10 twips left and right under a table where the package has no
  table style at all, or no styles part. That is docx4j's `withoutTableStyles()` and `packageHasNoTableStyle()`, which
  sees a table style added later. Top, bottom and `w:tblInd` stay 0. A style named Normal Table still gives 108, and so
  does a package with table styles but no default one.
- **Section 1.1's three rules** (docx4j `34b1c918b`):
  - the default paragraph style by name where none is marked;
  - a custom "Normal Table" applied as written, and 10 twips where a table resolves to no style and the package has no
    built-in Normal Table;
  - a `w:pStyle` naming a character, table or missing style read as the default paragraph style.
  Each is held to the wnd, wcs and wps probes.
- **A paragraph with no style at all** (docx4j `77d96dad5`): no style resolves to the document defaults where the size
  exception asks. This needs checking against this package's `appliesTableStyleSizeJcException`.
- **Nothing added on a read**, as now. docx4j's D3 (c) and `9a4eba48d` (activating a style adds the part) concern its
  render route and its `PropertyResolver.activateStyle`. Here `pkg.styles.ensure` already adds the part on an edit
  (`ensureStyleDefinitionsPart`).
- **The effective reads follow:** `Font.size`, `Font.name`, `Paragraph.spaceAfter`, `Paragraph.lineSpacing` and the
  inspector's properties. All read the resolver.

### 3.1 The themeless script fonts (D2, docx4j `7acd34e4f`)

docx4j made check 85's rule its own in `7acd34e4f` (CHANGELOG, 17.3.9's behaviour changes). Phase 1 ports it:
- **`RunFontSelector.themeFont`** answers all four slots of the major and minor fonts from the bundled theme that
  `pkg.fonts.defaultTheme` names where there is no theme part, through `themeFontOf` by `w:themeFontLang`, as a theme
  part answers them. It answers the two Latin slots only today (`src/model/fonts/RunFontSelector.mts:172`). With no bidi
  language the theme's `a:cs` is empty, and the reference resolves to nothing, as with a theme part.
- **The East Asian language where `w:themeFontLang` names none:** docx4j's property `docx4j.fonts.defaultEastAsiaLanguage`,
  ja-JP unless set, an empty value giving the theme's own `a:ea` as before. It applies with a theme part too (`85f`).
  Here it would be an option beside `pkg.fonts.defaultTheme`, `pkg.fonts.defaultEastAsiaLanguage`. Section 4.1 left
  the installation's language out as outside any file; docx4j's default is the one check 85's installation gave, and
  this package follows docx4j.
- **A `w:rtl` or `w:cs` run whose theme reference names no face** (and with no `w:cs`) is set in Times New Roman,
  docx4j's `COMPLEX_SCRIPT_DEFAULT`, where it was dispatched by range in its ascii font. Check 85 measured `w:rtl` runs
  only; the `w:cs` half is docx4j's reading.
- **`CJKToEnglish`** knows the 2023 theme's native names: 游明朝 Yu Mincho, 游ゴシック Light, 游ゴシック, 等线 DengXian
  and 等线 Light. This package's copy lacks them.
- **Not ported:** `FontFallback`'s new Arabic candidates (Arial for a sans face, Times New Roman for a serif one, before
  any other covering face). They are in the coverage half, which this package's `FontFallback` doesn't have (its header,
  CR-001 section 14.2).

## 4. Phase 0: Word check 85

docx4j's rounds were Latin text only. With no theme part, this package's `RunFontSelector.themeFont` answers only the
two Latin slots. A `minorEastAsia` or `minorBidi` reference resolves to nothing, so the run's explicit face, if any,
stands. With a theme part, it picks the theme's per-script font by `w:themeFontLang`. Under docx4j's rule every run
with no stated face reads `minorEastAsia` and `minorBidi`, so what Word draws there decides what this package should
answer.

**The round:** `core-ts-word-defaults-scripts`, through the portfolio's bridge as check 83 was. Every job is a save
with no code: Word opens the file, then saves it as docx, PDF and UTF-8 text.
- **The probes** (`test/word-defaults/build.mjs`, the same bytes on every build): ten packages with no styles part.
- **Each one's body:** eight paragraphs, one per script: Latin, Japanese, Simplified Chinese, Traditional Chinese,
  Korean, Arabic, Hebrew and Thai. They have no properties but the right-to-left paragraphs' `w:bidi` and their runs'
  `w:rtl`.
- **Each one's settings part:** compatibility mode 15, and a `w:themeFontLang` where the probe names one.

| Probes | Theme part | `w:themeFontLang` |
|---|---|---|
| `85a` / `85f` | none / the 2023 Office theme | none |
| `85b` / `85g` | none / 2023 | `en-US`, eastAsia `ja-JP`, bidi `ar-SA` |
| `85c` / `85h` | none / 2023 | `en-US`, eastAsia `zh-CN`, bidi `he-IL` |
| `85d` / `85i` | none / 2023 | `en-US`, eastAsia `ko-KR` |
| `85e` / `85j` | none / 2023 | `en-US`, eastAsia `zh-TW` |

- **The theme:** the one docx4j bundles, whose minor font scheme is the one Word's re-save of wdd17 adds: latin Aptos,
  ea and cs empty, and per-script fonts (Jpan 游明朝, Hang 맑은 고딕, Hans 等线, Hant 新細明體, Arab and Hebr Arial, and
  others).
- **The second five are the controls:** with the theme Word itself adds, they show what Word draws by that theme's
  per-script fonts.
- **Read from each:** the PDF's fonts, script by script; Word's save (the `w:docDefaults` and the theme Word writes);
  and the text.
- **Checked here:** each probe loads with no warning, eight paragraphs.

**What decides:**
- If the first five draw as the second five do, the themeless case answers East Asian and complex-script references
  from the 2023 theme's per-script fonts, as `themeFontOf` does with a theme part.
- If they draw otherwise, the PDF names what Word uses.

### 4.1 Check 85's results

**The run:** 14 December 2026, 11:42:41 to 11:47:38 AEDT, Word 16.0.20326.20440 (Windows), bridge `958f35f`, to-vm 993
(Jason: "Yes, run check 85", 13 December 2026).
- All ten jobs opened silently and completed, between the portfolio's two controls, which both opened silently.
- The inputs were the built probes, byte for byte. Every PDF is one page.
- Word's saves, PDFs and texts are copied into `test/word-defaults/check85/` with a SHA-1 manifest.
- Each face below is read from the PDFs with `mutool draw -F stext`, character by character.

**Each pair drew the same faces with and without the theme part,** script by script and character by character.

| `w:themeFontLang` (probes) | Japanese | Simplified Chinese | Traditional Chinese | Korean | Arabic, Hebrew | Thai |
|---|---|---|---|---|---|---|
| none (`85a`, `85f`) | Yu Mincho | Yu Mincho¹ | Yu Mincho | Batang² | Times New Roman | Leelawadee UI² |
| ja-JP, ar-SA (`85b`, `85g`) | Yu Mincho | Yu Mincho¹ | Yu Mincho | Batang² | Arial | Leelawadee UI² |
| zh-CN, he-IL (`85c`, `85h`) | DengXian (`FZDX--GB1-4`) | DengXian | DengXian | Batang² | Arial | Leelawadee UI² |
| ko-KR (`85d`, `85i`) | Malgun Gothic | Malgun Gothic¹ | Malgun Gothic | Malgun Gothic | Times New Roman | Leelawadee UI² |
| zh-TW (`85e`, `85j`) | PMingLiU | PMingLiU | PMingLiU | Batang² | Times New Roman | Leelawadee UI² |

1. A few characters the face lacks are drawn in another: 这 and 简 in Calibri under Yu Mincho, and in Microsoft JhengHei
   under Malgun Gothic.
2. The face named for the slot lacks the script, so Word drew a fallback: Hangul under Yu Mincho, DengXian or PMingLiU;
   Thai under Arial or Times New Roman.

Footnotes 1 and 2 are glyph fallback, Word's and Windows'. They are not a document font.

**What the faces are.** Each is the 2023 theme's per-script font for the `w:themeFontLang` language:
- **East Asian:** ja → Jpan 游明朝 (Yu Mincho), zh-CN → Hans 等线 (DengXian), ko → Hang 맑은 고딕 (Malgun Gothic),
  zh-TW → Hant 新細明體 (PMingLiU).
- **Complex script:** ar-SA → Arab Arial. he-IL → Hebr Arial. With no bidi language, the minor font's empty `cs` face
  leaves Times New Roman.

**Where the probe named no East Asian language** (`85a`, `85f`), Word used the installation's. Its save writes
`<w:themeFontLang w:val="en-AU" w:eastAsia="ja-JP"/>` and default run languages en-AU, ja-JP and ar-SA. The VM's
installation gave Japanese. That is not the file's, so another installation may differ.

**Word's save of every probe:**
- adds the 2023 Office theme where there was none, with the same minor font scheme;
- writes Word's run and paragraph defaults as `w:docDefaults` (section 1);
- writes no `w:rFonts` or `w:lang` on the runs.

**This package**, given Word's run defaults (`minorHAnsi`, `minorEastAsia`, `minorBidi` references) through
`RunFontSelector.documentFontFor` on each probe:
- **With the theme part and a language** (`85g` to `85j`): the face Word drew for each script that face covers.
- **With no theme part** (`85a` to `85e`): Aptos for every script. `themeFont` answers only the Latin slots there, so
  the East Asian and complex-script references resolve to nothing and the run falls to the Latin default. docx4j's
  `RunFontSelector.themeFont` does the same (its comment: "Only the two Latin slots are answered").
- **With no bidi language** (`85d`, `85e`, `85i`, `85j`): Aptos for Arabic and Hebrew, where Word drew Times New
  Roman. Whether Times New Roman is the document font or a glyph fallback for Aptos isn't separable here.
- **With the theme part and no language** (`85f`): Aptos, where Word drew Yu Mincho by the installation's language.

**So for D2:** Word reads a themeless package's East Asian and complex-script references as it reads them under the
2023 theme, by `w:themeFontLang`. The themeless answer should be `themeFontOf` over the bundled theme that
`pkg.fonts.defaultTheme` names, with all four slots answered. That is a change to docx4j's `RunFontSelector` too, and
docx4j is the oracle here, so it goes to docx4j first and this package follows it. The installation's language
(`85f`) is outside any file, and stays out. (docx4j made the change in `7acd34e4f`, with a default East Asian language,
ja-JP, for `85f`'s case; section 3.1.)

## 5. Decisions

| # | Question | Options | Status |
|---|---|---|---|
| D1 | Whose defaults | (a) Word 365's, as docx4j CR-085 D1 (a) | **Decided (a)** (Jason, 29 December 2026, as built), recommended since docx4j is the oracle, and parity with it is the rule here |
| D2 | The themeless East Asian and complex-script faces | (a) as check 85 shows: the bundled default theme's per-script fonts by `w:themeFontLang`, as a theme part answers; (b) as now, nothing | **Decided (a)** (Jason: "decisions as recommended", 15 December 2026), recommended since check 85 (section 4.1); as docx4j's `7acd34e4f`, already made (section 3.1) |
| D3 | The picture binding's cell margin (`pictures.mts`) | (a) the resolver's effective `w:tblCellMar` (10 with no table style, else the style's); (b) 108, as now | **Decided (a)** (Jason, 29 December 2026, as built), recommended as one answer for both |
| D4 | The language of the defaults | (a) unstated, as docx4j's D4 (a) | **Decided (a)** (Jason, 29 December 2026, as built) |

## 6. Tests and phases

- **Phase 0:** check 85 (section 4). Word's saves, PDFs and texts go into `test/word-defaults/check85/` with a SHA-1
  manifest, as check 83's do.
- **Phase 1:** about a day.
  - **Fixtures:** docx4j's 36 wdd probes and phase 1b's 23 (wnd, wcs, wps), copied unedited into
    `test/word-defaults/` with a SHA-1 manifest. They are docx4j's test resources, built for the purpose.
  - **`word-defaults.test.mjs`:** docx4j's `DocumentDefaultsTest` mirrored. That is each probe's resolved size, spacing
    and face through `DocumentDefaults`, the resolver and the fonts in use, plus `cellMarginsWithoutATableStyle` and
    `aTableStyleAddedLaterIsSeen`, and `StyleFallbacksTest`. Each probe is also read through `Font` and `Paragraph`,
    and held to Word's numbers in docx4j's `WordDefaultsPdfTest` and `StyleFallbacksPdfTest`.
  - **D2:** docx4j's `ThemelessScriptFontsTest` mirrored on check 85's ten probes (`test/word-defaults/build.mjs`),
    each script's face held to Word's in section 4.1, and the default East Asian language set, unset and empty.
  - **Outside the tests:** the full suite, and the parity goldens recut (section 6.1; this said "unmoved").

### 6.1 Phase 1 as built (2026-12-29)

**The code** is section 3's and 3.1's:
- **`DocumentDefaults`** and `defaultStyleIdsOf` (`src/model/properties/documentDefaults.mts`). The resolver, `fontsInUse`,
  the fonts' style source and so every reader over them take the defaults and the default styles from there.
- **`PropertyResolver`:** `paragraphStyleIdFor(pStyleVal)`, public as docx4j's is, answers rule C;
  `isBuiltInNormalTable(style)` rule B; `WORD_CELL_MARGIN_WITHOUT_TABLE_STYLES_TWIPS` is the 10.
- **`RunFontSelector.themeFont`** answers all four slots without a theme part, `pkg.fonts.defaultEastAsiaLanguage` and
  `defaultEastAsiaLanguageSetting()` giving the language where `w:themeFontLang` names none. `clone()` carries it.
- **The picture binding (D3):** `w:tcMar`, else the table's own margins, else its style's in effect, 10 included.

**Departures from docx4j:** its two names for the default style in old OpenOffice conversions ("Default" and the id
`style0`) aren't ported, since nobody has measured them.

**What a caller sees:**
- In a package that states no defaults, `Font.size`, `Font.name`, `Paragraph.spaceAfter` and `lineSpacing` read Word's 12 pt,
  Aptos (or the theme's minor font), 8 pt and 278/240, where they read 10 pt Times New Roman with no spacing.
- `fontsInUse()` lists the East Asian face of an ordinary Word document by its English name (`Yu Mincho` for `游明朝`), and
  lists one for a document whose `w:themeFontLang` names no East Asian language, where it listed none. docx4j's does both.

**Measured over this repository's documents,** the build before against the build after: 1,923 `.docx` under `test/`, 72 of
which neither reads.
- **Formatting, cell margins or both move in 449,** each one a package lacking a `w:rPrDefault`, a `w:pPrDefault`, a
  marked default style or a built-in Normal Table, one whose Normal Table is custom, or one whose `w:pStyle` names no paragraph
  style.
- **Only the fonts in use move in 425 others,** as above.
- **No document's text moves,** and no other reading does.

**The parity goldens.** The 62 property goldens are recut from docx4j 17.3.9, the release Jason chose for the recut
(2026-12-23), from Maven Central's jar. The XPath, revisions and text goldens stay as they were, from 17.3.6. What moved,
in 55 of the 62:

| what | places | goldens | why |
|---|---:|---:|---|
| a character, table or numbering style's `effectivePPr` | 157 | 50 | rule C: the harness asks for it by id, and it is the default paragraph style's |
| the fonts in use and their mappings | 19 | 6 | D2's East Asian faces |
| a table's `tableStyleId` and `namesStyle` | 12 | 2 | docx4j `2c7c2707f`, not CR-085's; below |

This package answers all 62 alike but for the last row, in `tables-conditions` and its mode 12 copy. Since 17.3.8 docx4j
reads a `w:tblStyle` naming no table style as naming none, so the table takes the default table style, as Word does (its
round cr089-ag1). Here the table keeps the id it names. In these two fixtures the default is Normal Table, so the
properties agree and only the id differs. It would show where the default table style is another. That rule is its own small port, not
part of this CR; `parity.test.mjs` pins the difference (`KNOWN_DIFFERENCES`), so porting it fails the test until the entry goes.

**Not changed, and the same in docx4j:** a paragraph whose `w:pStyle` names no paragraph style, where the default paragraph
style is numbered, takes that style's indent but no list label. docx4j's `Emulator` reads the `w:pStyle` as written, and its
converters apply rule C to formatting only. Word's label there isn't measured.

**The tests:** `test/word-defaults.test.mjs`, 15 tests, on docx4j's 59 probes (`test/word-defaults/docx4j/`, unedited, with a
SHA-1 manifest) and check 85's ten: docx4j's `DocumentDefaultsTest`, `StyleFallbacksTest` and `ThemelessScriptFontsTest`
mirrored, and `Font` and `Paragraph` held to what Word drew. `picture-binding.test.mjs` has D3. On the build before, 14 of
the 15 fail; the other checks the copied files. Of 24 mutants 23 are killed, and the survivor changes no answer (the size
exception's case with no paragraph style, where the table's size stands either way). The full suite passed 2,496 of
2,496 (Node 24), typecheck clean, before CR-002 section 72.8's one test was added, which passes.

## 7. Sources

- docx4j CR-085, `docs/developer/change-requests/CR-085-word-defaults-where-a-package-states-none.md` (§1, §3,
  §5 phase 1 as built, §6).
- docx4j `ab4ea1dfa`, `bcd226ab7`, `9a4eba48d`, `77d96dad5`, `605cf60dd`, `c8bd76ba8` and `7acd34e4f` on `VERSION_17_3_9`;
  `org.docx4j.model.styles.DocumentDefaults` and its test.
- The portfolio's hand-off of 13 December 2026, and its reading of Word's re-save of wdd17's theme.
