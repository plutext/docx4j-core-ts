# CR-042: A document's language, read and written by the portfolio's policy

**Status:** Decided 2027-01-01. Phase 0 run and read (section 9), and all four phases built the same day, unreleased: 1 and 2 (section 10), 3 (section 11) and 4 (section 12). Word's own names, its accented capitals and its number formats built 2027-01-02, unreleased (section 13). Proposed the same day (Jason: "write a CR for implementing the language
policy"). Jason decided D2 first ("it all goes in 0.10.0"), then the rest as recommended ("yes to all, commit and push
CR-042"): D1 (b), D3 (b), D4 no, D5 yes. So:
- all four phases go in 0.10.0;
- phase 0's Word round is to be run;
- D3 (b) amends the policy's rules 7 and 8, which the portfolio session is asked to write for all three engines.

**The policy:** `docs/language_policy_across_ports.md` in docx4j-portfolio, decided 23 December 2026 (Jason: "decisions
L1–L8 as recommended"). This CR changes one point of it, by D3. "Rule n" and "Ln" below are its.

**Counterparts:**
- docx4j: none of the policy is built (read at `3378b8612`). Its `default_language` text option is (its CR-046 section 10.1).
- docx4j-python: its CR-047 phase C is rule 4 for an added styles part, built and measured in Word (section 3.2).
- The WD: under L2, REQ-607's "The option reaches only this mapping" and REQ-524's fixed en-US both become "the
  `default_language` option". Draft 0.116 has neither change yet.

## 0. Summary

A document's language is what the document records. Where it records none, every reader uses one stated stand-in for
Word's editing language, never the machine's. An edit states no language the caller didn't ask for. A new document
states one, as Word's do.

This package mostly reads that way already. What's missing:
- one setting every reader takes (`pkg.defaultLanguage`): today a text option reaches two readers, and four more have en-US fixed;
- a styles part added to an existing document states no language;
- a `language` option on `createPackage`, and `w:themeFontLang` with it.

**Three faults turned up in date controls** while this was being written (section 2.1), all in every release since
0.1.1. The first puts wrong text in a customer's document:
1. The month is in the wrong grammatical form in Polish, Russian, Czech, Ukrainian, Finnish, Croatian and Lithuanian:
   `1 luty 2027` where a date field here gives `1 lutego 2027`.
2. A language the runtime has no names for is written in the **machine's** language.
3. In Persian and five other languages the month is another calendar's, beside a Gregorian day and year.

**And one in `styles.ensure`** (section 2.2): adding a hyperlink to a document with no styles part changes the size and
spacing of all its text.

## 1. What the policy asks of this package

| Rule | Here |
|---|---|
| 1. Read what the document records | Done, but for the case switches of a field (section 2.3) |
| 2. One stand-in, everywhere (L2, L3) | Phase 1 |
| 3. The host's locale only when asked for | Phase 1 takes out the one place left. No value for it is offered (D4) |
| 4. An edit states no language (L4) | Phase 2 |
| 5. What is written as a result follows the reading rules | Phase 1, since the fill and the readers share their functions |
| 6. A language the caller sets is written as given | Done: `dateDisplayLocale` is `w:lid` as given. Nothing else here sets one |
| 7 and 8. A new document (L5, L6) | Phase 3 |
| L7. Host reads left in content | Phase 1: `localeCompare` in `Mapper.getDecisions`, and `Intl.Segmenter` with no locale in `search.mts`. Nothing shows a machine's locale changing the second |
| L8. Numbers spelled out | Phase 4, after Word is measured |

## 2. What this package does today

Checked in the code and run, 1 January 2027, at `40049e7`. The policy's section 2 read this package at `5c157ff`, before
`fields: update` (CR-012 section 36), so its "No field evaluation" rows are out of date.

| Reader or writer | Where the document names no language |
|---|---|
| Capitals (`Extractor.mts:2630`) | the `default_language` option |
| A bound date, read (`Extractor.mts:1187`) | the `default_language` option |
| A `\@` picture's names (`FieldContext.mts:113`, `dates.mts`) | en-US, whatever the option says |
| CREATEDATE and SAVEDATE with no picture (`computeField.mts:57`) | en-US, whatever the option says |
| A bound date, filled or set (`bindings.mts:399`, `applyBindings` and `setDate`) | en-US, with nothing to change it |
| The inspector's bound date (`InspectWalk.mts:2501`) | en-US, with nothing to change it |
| DATE, TIME, PRINTDATE | not computed: the stored result stands |
| A new document (`defaultStyles.mts`) | en-US, en-US, ar-SA; no `w:themeFontLang` |
| A styles part added to a document with none (`ensureStyleDefinitionsPart`) | the same three, with the rest of docx4j's old defaults |

So one reading can answer in two languages. With `default_language: 'tr-TR'`, a document that names none has its capitals
and bound dates in Turkish and its date fields in English.

### 2.1 The names in a date control

`formatDate` (`bindings.mts:165`) asks `Intl` for a month's name on its own. `nameOf` (`fields/dates.mts`), written later
for date fields, asks for the form a date has it in, in the Gregorian calendar, from a language the runtime is known to
have. The same date, `dddd d MMMM yyyy`, by each:

| Language | Date control | Date field |
|---|---|---|
| pl-PL | poniedziałek 1 **luty** 2027 | poniedziałek 1 lutego 2027 |
| ru-RU | понедельник 1 **февраль** 2027 | понедельник 1 февраля 2027 |
| cs-CZ | pondělí 1 **únor** 2027 | pondělí 1 února 2027 |
| fi-FI | maanantai 1 **helmikuu** 2027 | maanantai 1 helmikuuta 2027 |
| fa-IR | دوشنبه 1 **بهمن** 2027 (Bahman, a Persian month) | دوشنبه 1 فوریه 2027 (February) |
| co-FR, on a German machine | **Montag 1 Februar 2027** | Monday 1 February 2027 |

- WD REQ-509 already rules it: a bound date is formatted "in the DATE field's picture language". Word's date field in
  Lithuanian has the genitive, `vasario` (REQ-524's NOTE). Its date **controls** were never asked in such a language.
- The third fault reaches 32 of Windows' 574 cultures on Node 24, among them Dhivehi, Guarani, Mohawk, Inuktitut and
  Corsican. A runtime built with less language data has more.
- The calendar reaches fa-IR, lrc-IR, mzn-IR, prs-AF, ps-AF and uz-Arab-AF. th-TH's months have the same names in both.
- **Not known for either:** a picture with a month and no day (`MMMM yyyy`). Polish has `luty 2027` there, and `nameOf`
  gives `lutego 2027`. Word wasn't asked.

### 2.2 The styles part added to a document with none

`ensureStyleDefinitionsPart` adds docx4j's older default part: 11 pt, 10 pt after, its styles and `w:lang` en-US. Every
paragraph then takes those defaults. Read here, with a plain paragraph that nobody edited:

| | Size | After | Line |
|---|---|---|---|
| Before (Word's own defaults, CR-039) | 12 pt | 8 pt | 13.9 |
| After a hyperlink is added to another paragraph, saved and read again | 11 pt | 10 pt | 13.8 |

- The readers don't show it until the document is loaded again. In the same session they still answer 12 pt.
- `styles.ensure`, `insertOoxml` (`fragments.mts:522`), a hyperlink's style and `requireStyles` at a save all go this way.
- Rule 4 asks only for the `w:lang` to go. The rest is D1.

### 2.3 A field's `\* Upper`, `Lower`, `Caps` and `FirstCap`

JavaScript's `toUpperCase` maps by no language, so nothing here depends on the machine, but a Turkish field's `i` becomes
`I`, where a Turkish run under `w:caps` becomes `İ`. L7 has docx4j case by the run's language, "as capitals do". Whether
Word does wasn't measured.

## 3. The change

### 3.1 Phase 1: one stand-in, and date names

- **`pkg.defaultLanguage`** on `OpcPackage`, beside `dateTimeZone`: a BCP 47 tag, `en-US` by default. It is the client's, not the
  document's: no save writes it, and `clone()` copies it. A tag that isn't well formed is refused with a `RangeError` at
  the set, by the grammar `default_language` uses.
- **Every row of section 2's table takes it** in place of its en-US.
- **The text option `default_language` overrides it** for one reading (L3), date fields included. Where the option isn't given, the
  package's setting stands. `TextOptions.toMap()` still says `en-US` for an option nobody gave. A package read inside
  another (a chunk) takes the outer one's.
- **One function for a date's names.** `formatDate` takes `nameOf` and `designator` from `fields/dates.mts`. That
  mends all three faults of section 2.1 (`nameOf` itself by section 9.2's month rule, which phase 0 found), and `en-US` stands in only where the runtime has no names for a language.
  AM and PM become Windows' own for the language, as a field's are; German has none, so `h:mm am/pm` ends at the time.
- **`localeCompare` goes** from `Mapper.getDecisions`: code-point order. `Intl.Segmenter` is given `en`.

### 3.2 Phase 2: a styles part added to an existing document

The part holds (D1) the styles that are added and what they are based on, with no `w:docDefaults`, no latent
styles and no `w:lang`.

- docx4j-python does this (its CR-047 phase C) and Word 365 was asked (its round `cr047-c`, 22 jobs): every file opened
  silently, each added style was drawn and kept, and every other word was where it had been.
- Word's save dropped `w:basedOn` there, since its part doesn't define Normal. `planStyles` here already adds what a style is
  based on, so ours would. Our own output would still go through Word before a release.
- CR-039's readers give Word's defaults for the absent `w:docDefaults`, so no paragraph's effective formatting moves.
- `ensureStyleDefinitionsPart()` is public: on a document with no styles part it would answer an empty part, not one
  with the default styles in it. `styles.ensure` is still the way to add one. The editor would be told first.
- The styles part a save makes for a glossary (CR-002 section 63) is this way already: Placeholder Text, what it is based on, and nothing else.

### 3.3 Phase 3: a new document

```ts
await WordprocessingMLPackage.createPackage({ language: 'en-AU' });
await WordprocessingMLPackage.createPackage({ language: 'en-US', eastAsianLanguage: 'ja-JP' });
await WordprocessingMLPackage.createPackage({ language: null });      // states none
```

| Option | `w:docDefaults` `w:lang` | `w:themeFontLang` |
|---|---|---|
| `language`, `en-US` by default | `w:val` | `w:val` |
| `eastAsianLanguage` | `w:eastAsia`; the language itself where not given | `w:eastAsia`, only where given |
| `complexScriptLanguage` | `w:bidi`; ar-SA where not given | `w:bidi`, only where given |
| `language: null` | no `w:lang` | none |

- **By default one element is new:** `<w:themeFontLang w:val="en-US"/>` in the settings part. `w:lang` is what it is
  today. The settings part stops being docx4j's byte for byte (CR-001 section 17) until docx4j does the same.
- **`w:themeFontLang`'s `w:val` chooses a font here, for some languages.** With `en-US`, `fr-FR`, `ru-RU` or `el-GR`, Latin text in the
  theme's minor font is Aptos, as with none. With others this package's readers, following docx4j's, give the Latin text
  that script's font:

  | `w:val` | ja-JP | zh-CN | ar-SA, he-IL | th-TH | hi-IN |
  |---|---|---|---|---|---|
  | Latin text here | Yu Mincho | DengXian | Arial | Cordia New | Mangal |

  (W1 has since shown that Word does so too, and D6 follows from it: section 9.1.) Word was measured for `et-EE` alone, which has no such font. If Word draws Aptos for these, the fault is the
  readers', in documents of any origin. So it is asked before this phase (section 4, W1).
- A `language` written in an East Asian or a complex script fills that script's slot in both elements, where the caller doesn't
  give one (D3, section 5.1).

### 3.4 Phase 4: case switches and numbers in words

Both wait on section 4. If Word cases a field by its run's language, `applyGeneralSwitch` takes the language that `\@`
already has. `cardinalText`, `ordinalText`, `ordinal` and a field's `\* CardText`, `\* OrdText` and `\* Ordinal` are English only; what other
languages need depends on what Word writes, and is scoped then.

## 4. What to ask Word first (phase 0)

One round of purpose-built documents, and all of it serves docx4j and docx4j-python too. To be run (D5).

| # | Question | Decides |
|---|---|---|
| W1 | `w:themeFontLang` `w:val` in ja-JP, zh-CN, ar-SA, he-IL, th-TH and hi-IN: which font is Latin theme text drawn in? And East Asian text where `w:eastAsia` is en-US? | Phase 3, and the font readers |
| W2 | A bound date control in pl-PL, ru-RU, cs-CZ, uk-UA, fi-FI, lt-LT, fa-IR, co-FR, de-DE, ar-SA, ja-JP and th-TH, in `d MMMM yyyy`, `MMMM yyyy` and `d MMM yyyy` | Phase 1's names; a month with no day |
| W3 | The same pictures in a DATE field | The same, for fields |
| W4 | `\* Upper`, `Lower`, `Caps` and `FirstCap` on runs in tr-TR (`i`, `ı`), de-DE (`ß`) and el-GR (accents) | Phase 4's case switches |
| W5 | Numbers in words and ordinals, in lists and in fields, at 1, 2, 21, 101 and 1000, in fr-FR, de-DE, es-ES, ru-RU, en-GB and en-AU | L8 |

Phase 1 needn't wait for W2: it makes a control agree with a field, as REQ-509 has it, and a field's names were
measured in German and Lithuanian.

## 5. Decisions (Jason, 1 January 2027)

| # | Question | Decided |
|---|---|---|
| D1 | What goes in a styles part added to an existing document? (a) today's default part with its `w:lang` taken out, the least the policy asks; (b) only the styles asked for and what they are based on, as docx4j-python does | **(b).** (a) still changes the size and spacing of every paragraph in the document. (b) is measured in Word |
| D2 | When? | **Decided: all of it in 0.10.0** (Jason, 1 January 2027: "D2: it all goes in 0.10.0"). So 0.10.0 waits for phase 0's round, which phases 3 and 4 need |
| D3 | `createPackage({ language: 'zh-CN' })` and nothing else (section 5.1): (a) as rules 7 and 8 say, state no East Asian font language, and say in the documentation to give both; (b) where the language is itself written in an East Asian or complex script, it fills its own slot in both elements | **(b).** First recommended as (a), and changed after working through what a reader sees. It amends rules 7 and 8, so it goes to the portfolio for all three engines |
| D4 | Offer the machine's locale as a value, `'host'` (rule 3 allows it)? | **No.** A caller who wants it can set `new Intl.DateTimeFormat().resolvedOptions().locale` |
| D5 | Run phase 0's round? | **Yes.** W1 decides phase 3, and L8 asked for W5 |

### 5.1 D3: what one language says by itself

A caller making a Chinese or a Hebrew document will write `language` and stop there. By rules 7 and 8 as they stand:

| `language` alone | What the document says | What follows |
|---|---|---|
| `zh-CN` | `w:lang` zh-CN in both the Latin and the East Asian slot; `w:themeFontLang` `w:val` alone | Nothing says which font Chinese text takes, so each reader's Word chooses. Word on the VM drew Simplified Chinese in Yu Mincho, a Japanese font, with none stated, and in DengXian with zh-CN stated (check 85) |
| `he-IL` | `w:lang` he-IL in the Latin and East Asian slots, and **ar-SA** in the complex-script one | The Hebrew text has no language of its own, so it is Arabic (Saudi Arabia) to a proofing tool |

- Rule 8 leaves a filled-in slot out for a reason: `en-US` in the East Asian slot names no script the theme lists. That
  reason doesn't hold for a language that is East Asian itself.
- **(b)** needs a list: `ja`, `zh` and `ko` fill the East Asian slot; the languages of the scripts Word lays out as complex (Arabic,
  Hebrew, Thai, Devanagari and others) fill the complex-script one. A language with a stated script goes by that (`uz-Arab`). A caller's
  own `eastAsianLanguage` or `complexScriptLanguage` always wins.
- `en-US` and every other language give what rules 7 and 8 give now.
- Under either, `w:val` is the caller's `language`. Whether that changes the font of Latin text is W1.

## 6. Tests

- **The names:** each language of section 2.1's table through a fill, `setDate`, the text model and a date field,
  held to one another, in a child process whose `LANG` is de_DE as well as in the test's own.
- **The setting:** a document that names no language, read by every row of section 2's table with the setting tr-TR, with
  the option over it, and with neither. `clone()`, and the refusals.
- **The added part:** a document with no styles part, given a hyperlink, a heading, a table and an inserted fragment: no
  `w:lang` in the part, and every other paragraph's effective formatting as before, in the session and after a reload.
- **A new document:** each option's `w:lang` and `w:themeFontLang`; `null`; the default output different by the one element.
- **The goldens and the suite** shouldn't move: every fixture with a date names its language or is read as en-US today. The full suite says so or
  shows what does.

## 7. What a caller sees

- Date controls in the languages of section 2.1 change, and date fields whose picture has a month and no day, to Word's form (section 9.2).
- `styles.ensure` and the edits that call it no longer restyle a document that had no styles part.
- `ensureStyleDefinitionsPart()` answers an empty part there (D1).
- A new document's settings part has one more element (phase 3).
- Nothing else moves until a caller sets `pkg.defaultLanguage` or a `language`.

## 8. Outside this CR

- **Slides:** `createPackage` for a presentation writes `lang="en-US"` on its placeholder text (`placeholders.mts`), as docx4j does. The
  policy covers Word documents. If slides are wanted, that is a question for the portfolio.
- **`pkg.fonts.defaultEastAsiaLanguage`** (`ja-JP`, CR-039): it chooses a font by script where `w:themeFontLang` names none, and
  is never a language for text, so it stays as it is.
- **docx4j's Word 365 default styles** (its CR-103), which would change what a new document looks like: a CR of its own.
- **Time zones:** CR-018.

## 9. What Word answered (phase 0, 1 January 2027)

The Word round `core-ts-language`: 26 documents, each run twice with the same text, none refused or repaired. Word 365,
16.0.20326.20440, on a Windows whose region is English (Australia). Read here; nothing is built. The results and the scripts that read them are in
`~/claude-scratch-archive/core-ts/core-ts-language-results/` (`read.py`, `w5.py`).

### 9.1 W1: `w:themeFontLang`'s `w:val` chooses the font of Latin text

With the theme's fonts and `w:val` alone, Word draws English text in the theme's font for that language's script:

| `w:val` | Heading font | Body font |
|---|---|---|
| en-US | Aptos Display | Aptos |
| ja-JP | Yu Gothic Light | Yu Mincho |
| zh-CN | DengXian Light | DengXian |
| ar-SA, he-IL | Times New Roman | Arial |
| th-TH | Angsana New | Cordia New |
| hi-IN | Mangal | Mangal |

- This package's fonts are the same for the Latin lines of all 12 documents.
- With `w:eastAsia="en-US"`, Japanese text goes to MS Mincho and Chinese to a mixture of two fonts, so rule 8 is right to leave that out.
- `w:bidi="he-IL"` draws Hebrew and Arabic in Arial. Without it they are in Times New Roman, whatever `w:val` says.
- **So rule 8, with `w:val` as the caller's `language`, puts a Japanese document's English words and digits in a Japanese font.** Word's own
  files don't do that: of 2,016 different documents saved by Word in the local checkouts, none has an East Asian or complex-script
  language in `w:val`. They have `en-US` or `en-AU` there and `ja-JP`, `zh-CN`, `ar-SA` or `he-IL` in the slot of its own.
- **D6, decided as recommended (Jason, 1 January 2027).** Where `language` is East Asian or in a complex script, `w:themeFontLang` gets it in its own slot, by D3 (b), and
  `en-US` in `w:val`. `w:lang` keeps the language in `w:val` as well, since dates and number words go by that (9.2, 9.5).

### 9.2 W2 and W3: a month's name

- **The genitive goes with a day.** Word writes `1 lutego 2027` and `luty 2027`, in controls and fields alike, in all 15 languages: the
  picture holds `d` or `dd`, or the month stands as it does alone. Neither of ours is right. A control never has the genitive and a
  field always has it, so section 3.1's "a control agrees with a field" isn't enough.
- **Two exceptions to `Intl`:** Finnish never has the partitive (`1 helmikuu 2027`), and Croatian always has the genitive (`veljače 2027`).
- **Names `Intl` gives otherwise:** ru `фев`, hr `vlj.`, ar-SA `شباط` for February, fa-IR `فوريه`, Corsican, which `Intl` lacks, and the Arabic
  comma of ar-SA and fa-IR in place of the picture's.
- **Thai is English** in both, and Japanese in a control but not in a field (`1 February 2027`; a field has `1 2月 2027`).
- AM and PM in a control are Windows' for the language, as in a field: none in German, `odp.` in Czech.
- Scores against Word: controls 34 of 90 now, 60 with the genitive rule and the field's names; fields 51 and 65. The rest needs
  Windows' own names, read from the VM as docx4j read the date patterns.

Measured in February only, and with the day before the month.

### 9.3 `DATE` and `TIME` with no picture

- `DATE` and `TIME` go by the run's language, else the document's: `01.01.2027` in German.
- `CREATEDATE` goes by the document's, whatever the run's: `01.02.2027 15:05:00` in a German document, in an en-US run too.
- With no language stated anywhere, Word uses its own Windows' region (`1/01/2027`, Australia). By L2 this package keeps its stand-in.

### 9.4 W4: a field's case switches

- **By the run's language:** `\* Upper` of `istanbul` is `İSTANBUL` in Turkish and Azeri; `ß` is `SS` in German and stays `ß` in English; Greek
  capitals lose their accents in Greek (`ΑΝΟΙΞΗ`) and keep them in English.
- **`\* FirstCap` changes the first letter alone.** Ours, docx4j's rule, makes the rest small. (Mended in CR-012 section 38.)
- **`\* Caps`** leaves a word in capitals alone in the middle of the text (`Straße GROSS Öl`) but not the last word (`Ijsselmeer Ijmuiden`).
  Three texts show it. More cases are needed before it is a rule. (They were asked in the round `core-ts-numfmt-2`; the rule is in CR-012 section 38, built.)
- `\* Lower` of `İ` is `i`, where JavaScript adds a combining dot.
- **`w:caps`, too, takes Greek accents off** in a run in Greek, in the text save and the PDF. `CaseMapping` keeps them (REQ-607).

### 9.5 W5: numbers in words

- **A list label goes by the paragraph's language**, else the document's; the level's own `w:lang` counts for nothing. A field goes by its run's.
- en-US, en-GB and en-AU are the same (`One hundred one`, no "and").
- **Our English labels are wrong from 21:** Word has a capital on the first word only, `Twenty-one`, `One hundred first`. Ours are `Twenty-One` and
  `One Hundred First`, docx4j's, in every release since 0.1.1.
- French, German, Spanish and Russian have words of their own, and ordinals of their own: `1er`, `2e`; `1.`; `1º`; `1-й`.
- A field's words begin small in English, French and Russian, and with a capital in German and Spanish. `\* DollarText` adds `and 00/100`, in
  French `et 00/`.
- Word's own slips are in the evidence and would be copied, if built: `21000` in Spanish is `Veintiuno mil`, and `300` as an ordinal starts with a space and a small letter.

What each language needs is one table and its rule for joining words, held to Word's 42 values. Which languages to build is a question for Jason.

## 10. Phases 1 and 2, built (1 January 2027)

Jason: "yes" to building both, and to D6: a language that is East Asian or in a complex script goes in its own slot of `w:themeFontLang` alone, with `en-US` in `w:val`, and `w:lang` keeps it in `w:val`. D6 is phase 3's.

**Phase 1.** `pkg.defaultLanguage` is on `OpcPackage`, and every row of section 2's table but the last three takes it. `src/model/language.mts` has the default and the tag's grammar, which the text option shares.
- An option `default_language` given for a reading comes over it, `en-US` too; `toMap()` is unchanged. A package in a chunk is read by the outer one's.
- **Dates.** `formatDate` and a field's picture share `nameOf` and `designator`. The month rule is section 9.2's, not section 3.1's: the genitive only where the picture has the day of the month, never in Finnish, always in Croatian; Thai in English; Japanese in
  English in a control. Against Word: controls 73 of 90 (34 before), fields 72 (51). The 17 that differ in both are ru, hr, fa, ar and co names, section 10.1's; the field's other is Japanese `MMM`.
- Finnish short months are stated here (`helmi`), since Node 18's runtime has other names than the later ones and Word (found by CI after the push; mended with phase 3).
- `Mapper.getDecisions` sorts by code unit, and the search's `Intl.Segmenter` is given `en`.

**Phase 2.** A styles part added to an existing document holds the styles added and what they are based on. `ensureStyleDefinitionsPart()` answers an empty one.
- **Normal Table is the exception (new).** In a document that defines none, Word gives a table with no style cell margins of 10 twips (CR-039). Normal Table added as what Table Grid is based on would make every such table's 108. So `styles.ensure` adds it
  only by name, in a document with a styles part too, and a style that would have been based on it is based on nothing, as Word's save leaves it.
- **`insertOoxml`** needed a rule for it. It copies the styles the source's content uses, Normal among them where the document has none, and Word takes a style named Normal for the document's default: a source whose text is 20 pt would make the
  whole document 20 pt. Where the document defines no default style, the source's now goes in as Word's plain one. (Before, a document with no styles part was given docx4j's Normal first. One with a styles part and no Normal had the fault.) An inserted table style takes Normal Table's margins as its own, since Word gives Word 365's Table Grid none without it (docx4j-python's round `cr047-c`, `grid365`).
- Comments still add no styles part, as before.

**Our own output in Word** (the round `core-ts-styles-added`, 1 January 2027, which section 3.2 asks for): eight documents with no styles part, or with one that has no Normal, each given a heading, a list, a hyperlink, a table or an inserted package. Word opened every one silently and
drew all that was there before in the same place and font as in the document unedited. The one exception was meant: Normal Table added by name moves the tables' text, so the comparison does see a change. Results: `~/claude-scratch-archive/core-ts/core-ts-styles-added-results/`.

**Checked.** `language.test.mjs`: the two date files against Word, the month rule in nine languages and three pictures, a child process on a German locale, every reader and writer of a document that names no language, and six routes that add a style to a document with no
styles part, in the session and after a reload.

### 10.1 Windows' own month and day names aren't Word's

They were read from a Windows 10 on 1 January 2027 (`~/claude-scratch-archive/core-ts/windows-names/`, 574 cultures) to mend the 17 dates that still differ. Against what Word wrote for February and Monday in the 15 languages:

- **The same** in English, Polish, Czech, Lithuanian, Greek, German and Corsican, and the names in Persian.
- **Otherwise:** Russian and Ukrainian (a capital Word doesn't have: `Февраль`, `Лют`), Finnish (`helmikuuta`), Croatian (`veljača` alone, `vlj` with no stop), Arabic (`فبراير` where Word has `شباط`), and Thai and a Japanese control, which Word writes in English.

So the table isn't used. One month in 15 languages can't say which of its names are Word's; a Word round of all twelve months and seven days would.

## 11. Phase 3, built (1 January 2027)

Jason: "yes" to starting it. `createPackage` takes `language`, `eastAsianLanguage` and `complexScriptLanguage` (`DocumentLanguages`; `languageSlotsOf` in `src/model/language.mts`), by section 3.3's table with D3 (b) and D6:

| The caller gives | `w:lang` `w:val`, `w:eastAsia`, `w:bidi` | `w:themeFontLang` |
|---|---|---|
| nothing | en-US, en-US, ar-SA | `w:val` en-US |
| `zh-CN` | zh-CN, zh-CN, ar-SA | `w:val` en-US, `w:eastAsia` zh-CN |
| `he-IL` | he-IL, he-IL, he-IL | `w:val` en-US, `w:bidi` he-IL |
| `en-US`, East Asian `ja-JP` | en-US, ja-JP, ar-SA | `w:val` en-US, `w:eastAsia` ja-JP |
| `null` | none | none |

- **Which languages fill a slot of their own** is the policy's list (its section 8.1, decided the same day): by the script the tag states, else CLDR's likely one, through `Intl.Locale.maximize()`. `EAST_ASIAN_SCRIPTS` and `COMPLEX_SCRIPTS` hold it by ISO 15924 code, for
  docx4j and docx4j-python to copy. The first has the codes a tag for Chinese, Japanese or Korean might state (`Hani`, `Kana`, `Hang`, ...) as well as the usual four, and so takes Cantonese (`yue`), which is written in Chinese characters. A language tagged in Latin letters (`zh-Latn`) fills none.
- `null` with one of the other options states that one alone.
- **The default output has one new element**, `<w:themeFontLang w:val="en-US"/>` in the settings part. docx4j and docx4j-python don't write it yet.
- A tag that isn't well formed is refused with a `RangeError`, before anything is made.
- The scripts that rebuild the inputs of older Word rounds take that element out (`test/created-parts.mjs`), so that those inputs stay the bytes Word was given.
- PresentationML and SpreadsheetML packages are left as they were: the policy is for Word documents.

**Not done:** new documents in these languages through Word. W1's twelve files had the same attributes, written by hand.

**Checked.** `language.test.mjs`: fourteen sets of options against the table, the refusals, 67 languages against the list, and the fonts, dates and capitals a new document is read with.

## 12. Phase 4, built (1 January 2027)

Jason: "yes" to building it with number words in English only.

**Letters, by the language of the field's own runs** (section 9.4): `src/model/letterCase.mts`, which `w:caps` shares.

| | In | Word and here |
|---|---|---|
| `\* Upper`, `Caps`, `FirstCap` of `i` | Turkish, Azeri | `İ` |
| `\* Lower` of `I` | Turkish, Azeri | `ı` |
| `\* Lower` of `İ` | every language | `i` |
| `\* Upper` of `ß` | German | `SS`; in any other language `ß` stays |
| `\* Upper` of `ά` | Greek | `Α`; in any other language `Ά` |
| `\* Lower` of a word's last `Σ` | Greek | `ς`; in any other language `σ` |
| `w:caps` of `ά` | Greek | `Α`, new. `ß` stays under `w:caps` in every language, as before |

- `\* Caps` and `\* FirstCap` keep a Greek word's accent: `Άνοιξη`.
- **The Greek `w:caps` changes text that released versions write**: `ΑΝΟΙΞΗ` where 0.9.0 has `ΆΝΟΙΞΗ`, in plain text and Markdown. REQ-607 doesn't say it yet.

**Two `\*` switches in one field** are applied in order, each to what the one before it gave: `\* CardText \* Caps` is `One Hundred Twenty-One`. Here, as in docx4j, only the first was. A `\* MERGEFORMAT` changes no text, wherever it stands. docx4j's round `caps-w1` (252 fields, the same day) added:
- A number format writes the field's own number, whatever came before it: `\* roman \* Arabic` is `121`.
- `\* ROMAN` is as `Roman`. `\* alphabetic` is `qqqqq` for 121, `ALPHABETIC` `QQQQQ`, and `Hex` `79`.
- A `CREATEDATE` or `SAVEDATE` has its `\*` switches applied: `15 JUNE 2026`. docx4j left them out, and so did this package.
- A `\@` picture after a `\*` gives Word's `Error! Picture switch must be first formatting switch.`, and the switches after it are applied to that text.
- `\* Caps` leaves `the NASA'S` as it is at the end of the text too, where `the O'NEIL` becomes `The O'neil`: a final `'S` counts as coming after the word. The letter apostrophe U+02BC ends a word.
- `\* FirstCap` changes nothing where an apostrophe stands before the first letter, `'usa'`, and passes over an opening curly quotation mark, `‘Usa’`.

**Numbers in words.** `\* CardText`, `\* OrdText`, `\* DollarText` and `\* Ordinal`, in English and in small letters: `one hundred twenty-one and 00/100`. `DollarText` writes the cents (ECMA-376's example: `=9.20+5.35` is `fourteen and 55/100`).

**The field keeps the result Word stored** where its words can't be given:
- in any language but English, so that a French field still reads `cent vingt et un`, and not in English;
- a number Word wasn't asked about: below zero, with decimals (but for `DollarText`), or a million and over.

A **list label** has no stored result, so in another language it is in English words, as before.

**Not asked of Word:**
- Greek: a capital that already has its accent (`Άνοιξη` under `w:caps`, `ΑΝΟΙΞΗ` here), a dialytika (kept here), and the old accents of polytonic Greek (kept);
- French: whether `w:caps` keeps `É`. Word has an option for that, and this package keeps it;
- a number in words below zero, with decimals, or a million and over, and the cents of `DollarText`;
- `Alphabetic` past 780, and `Roman` and `Hex` past 32,766 (the value stays as it is), and any number format after a `\#` picture (docx4j's rule: the picture's text, where it is a plain whole number);
- a `\#` picture after a `\*`, which is applied first here. Word's error may be for it too, but `\* MERGEFORMAT \# "0.00"` is common, so it waits for an answer;
- a possessive with a curly apostrophe, taken as a straight one.

**Checked.** All 45 of Word's case switches (`test/language/w4-case.docx`), all 294 numbers in words and ordinals (`w5-en-us.docx`), all 231 fields of the round `core-ts-numfmt-2`, where 220 were Word's before, and all 252 of `caps-w1`. Of docx4j's answers to 3,000 field codes, 63 (62 with a decimal comma) now differ, each by one of these rules.

## 13. Word's own names, accented capitals and number formats (1 and 2 January 2027)

Section 12's open questions went to Word as the round `core-ts-names`: 30 documents made for it, each run twice with the same text, all opened silently. Jason: "make these fixes, keeping French accents".

### 13.1 Month and day names

Word's own names for 118 languages are in the package, read from Word's saves of twelve dates in six pictures: `src/model/fields/wordDateNames.generated.mts`, made by `scripts/generate-word-date-names.mjs` from `test/language/names/names.tsv`. They replace the runtime's (`Intl`), which were all Word's in 30 of the 118. So a date reads the same in every browser and every version of Node.

| | Word, and now here | Before |
|---|---|---|
| English, every region | `Jun`, `Jul`, `Sep` | `June`, `July`, `Sept` in Australia, `Sept` in Britain, India, South Africa, Ireland and New Zealand |
| German | `Mrz`, `Jun`, `Jul`, `Sep`, `Mo` | `März`, `Juni`, `Juli`, `Sept`, `Mo.` |
| French, Spanish and others | `janv.`, `ene.` | `janv`, `ene`: docx4j 17.1.0's rule, that a short month has no full stop, isn't Word's |
| French, the first of a month | `1er avril 2027`, but `1 avr. 2027` | `1 avril 2027` |
| Arabic, in all seven regions asked | `شباط`, and the comma `،` | `فبراير`, but for Iraq and Lebanon |
| Korean and Chinese date controls | English, as a Japanese one's are; a field's are in the language | the language |

- **A month is in the form it has beside its day only where the day comes before it in the picture**, whatever stands between: Polish `1 2027 lutego`, but `luty 1`. Lithuanian has it on either side. Section 9.2's rule was a day anywhere.
- Word has such a form in Polish, Czech, Slovak, Russian, Ukrainian, Belarusian, Lithuanian and Greek alone. Croatian's months are always in it.
- **Four Belarusian months are misspelt by Word** after a day, and are spelt right here (section 13.6).
- A language Word wasn't asked about has the names of the first one asked that shares most of its tag (`en-SG`, `de`), else the runtime's as they stand alone, else English.
- Windows' own table (section 10.1) is Word's as it stands in 84 of the 118, and in 105 with three rules, so it isn't used.

### 13.2 Capitals

| | Word, and now here | Before (section 12) |
|---|---|---|
| `el-GR`, a small accented letter | without its accent: `άνοιξη` is `ΑΝΟΙΞΗ`, and `café` `CAFE` | the Greek letters so |
| `el-GR`, a letter that is a capital already | keeps its accent: `Άνοιξη` is `ΆΝΟΙΞΗ` | lost it |
| `el` and `el-CY` | not Greece's: accents kept, and a last sigma `σ` | as `el-GR` |
| `ß` in a field's `\* Upper` | `SS` in German but for `de-AT` | `SS` in German |
| `ΐ`, `ΰ` | `Ϊ`, `Ϋ` in every language | unchanged |
| polytonic Greek, Georgian, `ẞ`, `µ`, `ſ`, `ⅷ`, `ꭓ` | unchanged, both ways | by Unicode |
| `ⓐ` | `Ⓐ` under `w:caps`, unchanged in a field | `Ⓐ` |
| `\* Caps` and `\* FirstCap` of `ǆ`, `ǉ`, `ǌ` | `ǅ`, `ǈ`, `ǋ` | `Ǆ`, `Ǉ`, `Ǌ` |
| `\* Lower` in `el-GR` of `ΣΣ`, and of `Σ` alone | `σσ`, `ς` | `σς`, `σ` |

**A departure, Jason's: an accent in France's French is kept.** Word writes `école` as `ECOLE` in `fr-FR`, though not in Canada's, Belgium's or Switzerland's French. Word has a user's option for accented capitals in French, which is taken to be the reason and wasn't tested. Here the text keeps them, since a reader of the plain text or the Markdown couldn't get them back (section 13.6).

### 13.3 Numbers in a format

- Every format but `DollarText` **rounds to a whole number**, a half away from zero: 2.5 is `three`, `iii` and `3rd`.
- A number a format has no form of is **`Error! Number cannot be represented in specified format.`**, and the `\*` switches after it are applied to that text:

| Format | From | To |
|---|---|---|
| `CardText`, `OrdText` | 0 | 999,999 |
| `DollarText` | 0 | 999,999.99 |
| `Roman` | 0, a space | 32,767 |
| `Alphabetic` | 0, a space | 780 |
| `Hex` | 0 | 65,535 |
| `Arabic`, `ArabicDash`, `Ordinal` | below zero too, `-121st` | 2,147,483,647 |

- `ArabicDash` is new: `- 121 -`.
- In a text the number in it counts: `dogs 12` is `twelve`, `$14.55` `fifteen`. A date's numbers are added up: `1 February 2027` is `two thousand twenty-eight`.
- Number words are still in English alone: in any other language the field keeps the result Word stored.

### 13.4 The order of a field's switches

- **A `\#` after any `\*`, `\* MERGEFORMAT` among them, is `Error! Picture switch must be first formatting switch.`**, as a `\@` is.
- A number format after a `\#` writes the field's own number, not the picture's text: `=121.6 \# "0.0" \* CardText` is `one hundred twenty-two`.

### 13.5 `\* Caps` and apostrophes

Section 12's rule, a final `'S`, was too narrow. In a text with a small letter somewhere, a word stays as it is where
- no letter before its first apostrophe is small, and
- a capital after its first letter has something after it that is no letter, which may be what follows the word; or a capital is its only letter.

So `the DON'T`, `the NASA's` and `the 1990S` stay, and `the O'NEIL` is `The O'neil`. It is docx4j's rule, made from this round, and gives all 126 texts of four rounds; the one before gave 117.

### 13.6 What isn't copied from Word

Jason asked whether it was rational to keep French accents and yet copy Word's Belarusian misspellings. It wasn't, and they adopted this policy for all three engines on 2 January 2027 (`docs/words_mistakes_across_ports.md` in docx4j-portfolio):

> We follow Word's choices. We don't copy a plain mistake of Word's, or a choice that loses information the reader can't get back. Each departure is listed.

A plain mistake is one that is measured twice alike, whose right answer isn't in dispute, and whose own answer nobody would want. The policy covers what an engine writes or works out; not how a file is read, nor page layout, nor a number people cite from the page, such as a list's. There is no setting to copy Word's mistakes. `pkg.boundDatesConvertedAsWord` stays as it was.

The departures here:

| | Word | Here |
|---|---|---|
| Capitals in `fr-FR`, a small letter with an accent (information lost) | `ECOLE` | `ÉCOLE` |
| Four Belarusian months after a day (WD-017 in the portfolio's list of Word defects) | `лютыа`, `жнівеня`, `верасеня`, `снежаня` | `лютага`, `жніўня`, `верасня`, `снежня`, as Windows' own table and CLDR have them |
| A number from 0.5 up to 1 in any format of whole numbers | the error | 1, as 1.5 is 2: `one`, `i`, `1st` |
| `DollarText` of 14.999, and of 0.995 | `fourteen and 00/100`, `zero and 00/100` | rounded to the cent first: `fifteen and 00/100`, `one and 00/100` |
| `DollarText` of -0.5 | `zero and 50/100` | Word's own error for an amount below zero |

Word may put its own spelling or amount back when it next updates the field or refreshes the control. Word's answers stay in `test/language/names/` beside these, and `word-names.test.mjs` holds each departure to both.

### 13.7 Not asked of Word, or still to come

- The other 456 languages and regions of Windows, every other letter that has a capital, the other French accents, and which pictures have `1er` (here: a `d` whose next part of the date is `MMMM`): the round `core-ts-names-2`, ordered 2 January 2027.
- Which other languages have their own comma in a picture, and a number format on a text with several numbers and signs between them, where the field keeps its stored result here: `core-ts-names-3`, the same day.
- These formats' words in any language but English.

**Checked.** `word-names.test.mjs`: all 16,992 names, the 560 pictures, the 839 numbers, the 123 cases of switch order and apostrophes, and the 294 of capitals, as Word has them but for section 13.6's departures, each pinned, and `ⓐ` in small capitals under `small_caps: upper`. `language.test.mjs`: all 90 date controls and all 90 date fields of section 9's round, where 73 and 72 were. Of docx4j's answers to 3,000 field codes, 186 (170 with a decimal comma) now differ, each by one of these rules. The full suite passes on Node 24 and on Node 18 in UTC.
