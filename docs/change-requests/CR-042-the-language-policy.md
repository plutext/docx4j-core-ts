# CR-042: A document's language, read and written by the portfolio's policy

**Status:** Decided 2027-01-01, not built. Proposed the same day (Jason: "write a CR for implementing the language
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
  mends all three faults of section 2.1, and `en-US` stands in only where the runtime has no names for a language.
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

  Word was measured for `et-EE` alone, which has no such font. If Word draws Aptos for these, the fault is the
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

- Date controls in the languages of section 2.1 change, to the form a date field here already gives.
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
