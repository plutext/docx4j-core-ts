# CR-037: a relationship to a binary part the package doesn't hold, read and saved as docx4j does

**Status:** Proposed 2026-12-02, docs only (Jason: "write it up", 2026-12-02). D1 to D8 are open, each with a
recommendation. Nothing is built. Word's opens of seven shapes are measured (docx4j-76's bridge round `dx17-mp-w1`,
section 3); phase 0, check 83 (section 3.1), measures the rest and Word's saves.

**Counterparts:**
- docx4j, the reference:
  - `198f7b7ae` (`VERSION_17_3_8`, local and unpushed when this was written; Jason: "yes to all 3", "yes to both"):
    a binary part named by a relationship but absent from the zip is not written on save, and its relationship is kept
    as the input had it, where the whole save failed before. Its oracle is `MissingPartSaveTest`
    (`docx4j-core-tests/.../openpackaging/io3/MissingPartSaveTest.java`).
  - `6c6952f8c` (`VERSION_17_3_8`): reading such a part's bytes throws `PartContentMissingException`, where it threw a
    `NullPointerException` (section 2, D4).
  - `ContentTypeManager.getPart`'s older rule: a relationship of the image type whose target has no content type is an
    `ImageBrokenPart`. Its comment quotes the shape `Target="NULL"`.
- docx4j-python: its behaviour isn't known here (section 8).
- The WD: no statement covers a part other than the main part that a relationship names and the package lacks.
  REQ-321 refuses a package whose main part is missing, and this CR leaves that alone. REQ-207 and REQ-208 decide at
  which values of `repair` a reading applies once Word's reading is known (D6).

## 0. Summary

Today this package refuses any package with an internal relationship whose target isn't in the container:
`Load.createPart` throws `Docx4JException` "For source …, cannot find part … from rel …" (`src/opc/Load.mts:304-307`),
whether the part would be XML or binary. Two files outside the tests are refused so:

- the inspector corpus's `da5a9731…` (CR-036 section 5.5), whose footnotes' relationships hold an image relationship to
  `Target="NULL"`;
- neurotic_docx_bench's `d72fd74138` (`corpus/word/clean/docx/`), whose `_rels/.rels` names `docProps/thumbnail.jpeg`,
  which the zip lacks. Word opened it: Word 16.0 on macOS compared it and printed it to PDF in the bench's own corpus.

docx4j loads both and, since `198f7b7ae`, saves both (section 2). docx4j-python refuses all seven of section 1's probes, as this package does
(section 1.2). Of 50,000 random catalogue documents, 7 have such a relationship: 1 to a binary part and 6 to XML parts,
the six from one producer (section 1.1).

Proposed (section 4):
- A binary part a relationship names and the container lacks is loaded as **absent**, said once on `pkg.warnings`.
- Reading its bytes throws a named exception. Every reader here that reads a binary part treats it as absent.
- A save doesn't write it, keeps its relationship as the input had it, and writes no content type override for it.
- A missing XML part stays refused at the load for now. Word opens one that nothing refers to silently, and offers a
  repair where a note or header reference needs it (section 3), so D2 now recommends reading the first as absent too,
  in its own section here, and refusing the second at `refuse`.

Check 83 decides the rest: Word's opens of the shapes `dx17-mp-w1` didn't try (an image with no content type, an OLE
binary, an unknown relationship, the backslash names), and so at which values of `repair` the reading applies; and
Word's save of every shape: the relationship kept or dropped, the content type, and what Word's repair of a needed XML
part leaves.

## 1. What happens today

`OpcPackage.load` follows relationships from `/_rels/.rels`. For each internal one, `Loader.getPart` resolves the target
and `createPart` asks the store whether it holds the entry. It asks as written and percent-decoded; the store's
`EntryIndex` ignores case since CR-024. If the entry isn't there, it throws before the registry is asked what the part
would be. The refusal comes before every `repair` value and every other check, so nothing about the package is
readable.

Measured on 2 December 2026 (`dist/` at `428b1a6`) on seven probes built from `createPackage()`'s output. Each adds one
relationship to a part the zip lacks, and a content type where the shape needs one:

| Probe | Relationship (source) | Content type | Here |
|---|---|---|---|
| `thumb` | thumbnail (`/_rels/.rels`) → `docProps/thumbnail.jpeg` | `Default jpeg` | refused at load |
| `img-png` | image (document) → `media/missing.png` | `Default png` | refused at load |
| `img-null` | image (document) → `NULL` | none | refused at load |
| `ole-bin` | oleObject (document) → `embeddings/oleObject9.bin` | `Default bin`, the OLE type | refused at load |
| `custom-bin` | `http://example.com/rel/x` (document) → `foo.bin` | none | refused at load |
| `footnotes` | footnotes (document) → `footnotes.xml` | `Override`, the footnotes type | refused at load |
| `header-xml` | header (document) → `header9.xml` | `Default xml` only | refused at load |

No probe has content that refers to the relationship: no `w:drawing`, `w:object`, `w:footnoteReference` or
`w:headerReference`. Check 83 adds that.

Over neurotic_docx_bench's 6,827 documents (`corpus/`), the load refuses one, `d72fd74138`'s clean source above, and
for this reason. Its `docProps/app.xml` names Microsoft Macintosh Word 14.0. Its `_rels/.rels` has a single-quoted XML
declaration, which Word doesn't write, so a tool other than Word wrote at least that part.

### 1.1 In the wild (the portfolio's count, 2 December 2026)

Over CR-089 round 9's 50,000 random catalogue documents (kept, docx, loaded by docx4j), the portfolio read every
relationships part and counted each internal relationship whose target, resolved and unescaped, the zip lacks in any
case. 7 documents have one (0.014%):
- **1 binary:** an image relationship to `Target="NULL"` in `word/_rels/header2.xml.rels`, whose `docProps/app.xml`
  says Word 12.0000. This is `da5a9731…`'s shape.
- **6 XML:** `word/_rels/document.xml.rels` names footnotes and endnotes, and the zip holds neither part. All six come
  from one producer the portfolio can't name. They share one fingerprint: an `app.xml` with `Template`, `TotalTime`
  and `DocSecurity` but no `Application` or `AppVersion`, a directory entry (`docProps/`) first in the zip, and 18 to 27
  entries. docx4j loaded all six, as section 2's `footnotes` probe would predict.
- **No missing thumbnail.**

Read in place, read-only, on 2 December 2026 (paths from the portfolio; nothing copied):
- **The six:**
  - none has a `w:footnoteReference` or `w:endnoteReference`, and neither the settings nor any section has a
    `w:footnotePr` or `w:endnotePr`: the two relationships name parts nothing uses;
  - this package refuses each at the load ("cannot find part /word/footnotes.xml");
  - docx4j at `e63f59a84` loads each and fails each save ("Failed to add parts from relationships of /"), as with the
    `footnotes` probe.
- **The `NULL` image (`16480794…`):**
  - a picture in `word/header2.xml` names it (`a:blip r:embed="rId4"`, one of the header's five);
  - this package refuses it at the load;
  - docx4j loads and saves it.

So in the wild a missing XML part is more common than a missing binary one, 6 to 1 here, and all six come from one
generator. That bears on D2, and on Jason's rule for broken producers: `repair: all` is "aimed at a class of documents
which should be very small", whose producer "ought to be fixed" (WD REQ-208's NOTE).

### 1.2 docx4j-python

docx4j-python (main `261a646`, read on 2 December 2026, nothing changed) refuses all seven probes at the load, under
every `LoadOptions`: the default, `strict=True`, `repair="word"` and `repair="all"`. It throws its base `Docx4JException`,
"For source …, cannot find part … from rel …", from `openpackaging/load.py` `_Loader._create` (:546-555), before any
content type is looked up. No CR records it; the check has been there since its engine's first commit. Its session
has put a counterpart CR to Jason.

## 2. What docx4j does

Measured on 2 December 2026 on the same seven probes, against docx4j-core built from `VERSION_17_3_8`'s head
`e63f59a84`, which holds `198f7b7ae` (jar SHA-256 `949234a5434f82de…`). The load is the same at `4a59d6fe9` (jar
`493e89ea4275dd3f…`), from before `198f7b7ae`. The scratch harness and its output are in section 7.

| Probe | docx4j's part | Load | `getBytes()` / `getContents()` | Save at `e63f59a84` | Save at `4a59d6fe9` |
|---|---|---|---|---|---|
| `thumb` | `ImageJpegPart` | loads | `NullPointerException` | saved | fails |
| `img-png` | `ImagePngPart` | loads | `NullPointerException` | saved | fails |
| `img-null` | `ImageBrokenPart` | loads | `NullPointerException` | saved | saved |
| `ole-bin` | `OleObjectBinaryPart` | loads | `NullPointerException` | saved | fails |
| `custom-bin` | none | refused: "cannot find part word/foo.bin" | | | |
| `footnotes` | `FootnotesPart` | loads | `getContents()` returns `null` | fails | fails |
| `header-xml` | none | refused: "Failed to getPart" | | | |

"Fails" is `Docx4JException` "Failed to add parts from relationships of /". In each saved package the missing part
has no zip entry, its relationship is written as the input had it, and `[Content_Types].xml` doesn't name it. No probe
had an `Override` for a missing binary part, so whether docx4j keeps one is not measured.

Since `6c6952f8c` (`VERSION_17_3_8`, Jason: "commit the named exception"), `getBytes()`, `writeDataToOutputStream` and
`isContentEqual` on such a part throw `PartContentMissingException`, which names the part and why, in place of the
`NullPointerException`. It is a new unchecked `Docx4JRuntimeException` and a `FlawedPackage`. docx4j-76 reports the same
reading of `dx17-mp-w1`'s probes (section 3) at `e63f59a84`:
- the footnotes pair (`mp-01`, `mp-02`) loads, reads `null` and fails the save;
- the header pair (`mp-03`, `mp-04`) is refused, "Failed to getPart";
- the images and the thumbnail (`mp-05` to `mp-07`) load and save without the part.

So docx4j's rule follows from the part class `ContentTypeManager` makes, not from an XML or binary test:
- a `BinaryPart` (any image, OLE, embedded or font class) is read lazily, so it loads with no bytes;
- a target with no content type is an `ImageBrokenPart` under an image relationship, and is otherwise refused (a `null`
  part);
- a `JaxbXmlPart` is read lazily too, so a missing footnotes part loads, reads as `null` and fails the save;
- other XML parts (`header-xml`, read through `Default xml`) are refused at the load.

docx4j-76 described an XML part missing so as "still refused at load". That holds for `header-xml` and not for
`footnotes`. It is reported to docx4j-76 with this CR (section 8).

## 3. What Word does

**Word's opens, measured.** docx4j-76's bridge round `dx17-mp-w1` was run through the portfolio on 2 December 2026, on
Jason's word in its session. It ran from 12:35 to 12:40 AEDT, VM go 589, with Word 16.0.20326.20318 on Windows and
bridge `958f35f`. Each file was opened
read-only and closed; nothing was saved. Each probe is docx4j's `createPackage` output with one paragraph and one
missing part. I read the results in place (`~/vbShares/Office 2016/bridge/portfolio/dx17-mp-w1-*/`, `result.json` and
`dialog-*.png`), and checked each probe's entries, content types, relationships and references against its description:

| Probe | Shape | Section 1's probe | Word's open |
|---|---|---|---|
| `mp-00` | the control | | silent |
| `mp-01` | footnotes relationship and `Override`, part missing, no reference | `footnotes` | silent |
| `mp-02` | as `mp-01`, with a `w:footnoteReference w:id="1"` | | repair offered ("Word found unreadable content …"), Yes; Show Repairs lists "Footnotes 1" |
| `mp-03` | header relationship, `Default xml` only, part missing, no reference | `header-xml` | silent |
| `mp-04` | as `mp-03`, with a default `w:headerReference` | | repair offered, Yes; no Show Repairs |
| `mp-05` | image relationship, `Default png`, part missing, no reference | `img-png` | silent |
| `mp-06` | as `mp-05`, with an inline picture whose `a:blip r:embed` names it | | silent |
| `mp-07` | thumbnail relationship in `_rels/.rels`, `Default jpeg`, part missing | `thumb` | silent |

So Word refuses none of them:
- A missing part that nothing needs, XML or binary, opens silently.
- So does a missing image that a picture names.
- A missing XML part that a note or header reference needs is repaired, after Word's prompt.

The round measured opens only. It didn't record what Word shows in place of the picture, what its repair leaves, or
what its save writes. Section 1.1's six documents have `mp-01`'s shape plus an endnotes relationship to a missing
part; check 83 tries that pair.

**Before that round, only `d72fd74138`.** Word opened it, compared it and printed it to PDF. That is the bench's
`word/tracking_without_comments` redlines, whose `docProps/app.xml` names Microsoft Office Word 16.0000, and
`word/clean/pdf`, written through macOS's Quartz. The bench's `AGENTS.md` says everything under `corpus/word` is Word's. Whether Word opened it silently is not recorded, and
neither is what Word's own save of it writes. The redlines are new documents, not saves of it, and name no thumbnail.

### 3.1 Check 83 (phase 0)

A Word 365 round, through the portfolio's bridge as check 82 was (D8):
- **Files:** the shapes `dx17-mp-w1` didn't try:
  - section 1's `img-null`, `ole-bin` and `custom-bin`;
  - a `w:drawing` whose `a:blip r:embed` names the `NULL` image;
  - a `w:object` naming the missing OLE binary;
  - section 1.1's shape: the footnotes and endnotes relationships with neither part, and no reference to either;
  - section 8's backslash-named entries, two forms: every entry, and the `word/` entries only.
- **Recorded for each of these:** whether Word opens it silently, offers a repair, or refuses it.
- **Recorded for these and `dx17-mp-w1`'s seven:**
  - what Word shows where the content refers to the part (a PDF);
  - Word's save after the open: the relationship kept or dropped, the part written or not, and the content type;
  - for `mp-02` and `mp-04`, what Word's repair left: the reference, the note, and the section's header.

## 4. Proposal

### 4.1 The load

Where `createPart` finds no entry, it asks the registry what the part would be, as it does for a present one. The
registry decides by the relationship type where one is registered (a header or footnotes relationship is an XML part
whatever the name), then by the content type the package gives the name (an `Override`, else a `Default` by
extension). With neither, it decides by the image relationship type, else an `.xml` extension, else binary
(`PartRegistry.createPart`). A part that isn't there is decided the same way. docx4j decides through
`ContentTypeManager.getPart` the same way, except where no content type is given (D7).
- A `BinaryPart` of any class, an `ImagePart` for an image relationship with no content type included, is created and
  marked **absent**. Its relationships part is not looked for, since a part that isn't there has none.
- An `XmlPart` or a `DefaultXmlPart` is refused as today, pending D2: Word opens one that nothing refers to silently
  (section 3). Refusing it also keeps REQ-321's refusal of a missing main part.
- A target with no content type under any other relationship: the registry makes a `BinaryPart` here, where docx4j
  refuses. D7 decides it.

The relationship is kept, as now. A second relationship to the same absent part finds it as for any part. The store's
lookup already ignores case, as docx4j's `absentFromSource` does.

Each absent part is one warning on `pkg.warnings` (D3), once per part name, with no address, like
`package.duplicate_entry`:
- its selector is the resolved part name (`/docProps/thumbnail.jpeg`, `/word/NULL`);
- its detail is each source part and relationship id that names it, with the relationship's type and target as written.

A reader that then needs the bytes says so at its own level: for an image, the text model's `image.not_described`.
It doesn't reuse `part.absent`, because there the reading supplies nothing.

### 4.2 Reading

- **`BinaryPart.absent`** (D4): `true` for such a part, `false` otherwise.
- **`getBytes()`** on an absent part throws `PartContentMissingException`, docx4j's name since `6c6952f8c`, naming the
  part and the relationship (D4).
- **`setBytes()`** makes the part present; a save then writes it.
- **Each reader here that reads a binary part's bytes**, of those `getBytes()` reaches today, treats an absent part as
  absent rather than failing:
  - `InlinePicture` (its base64);
  - `MarkdownExporter`'s images;
  - `insertOoxml` and the flat OPC export (`ooxml.mts`): an absent part is no `pkg:part`, and its relationship is kept;
  - the picture passes (`pictures.mts`, `picturePlaceholder.mts`);
  - `TextContext`;
  - the inspector's store (`InspectStore`), held to docx4j's inspection of the same probes;
  - `WordprocessingMLPackage`.

  Each such site gets a test on the probes.

### 4.3 The save

- **The part:** an absent part that no caller has given bytes isn't written, in a zip or in flat OPC.
- **Its relationship:** written as the input had it. An untouched relationships part is copied as now.
- **Content types:** `[Content_Types].xml` gets no `Override` for it (D5). An `Override` the source had for it is left
  out; a `Default` stays. docx4j-python's save already drops an `Override` naming a part the package doesn't hold (its
  CR-032 section 11). Its CR-039 section 9.7 records that Word opens such a file silently.
- **Reporting:** nothing is lost, since nothing was read, so CR-025's gate isn't involved. `pkg.lastSave` lists the
  parts left out (`absent`).
- **`clone()`:** it goes through a save, so the clone has the same absent part.

### 4.4 At which values of `repair`

docx4j applies its rule at every `RepairMode`. Word opened three binary shapes silently (section 3): the thumbnail,
and the PNG with and without a picture naming it. That is Word's reading, not a repair, so for those shapes the rule
applies at every value, `refuse` included. For the shapes check 83 tries:
- if Word opens one silently, the same;
- if it offers a repair, the shape is read under `word` and `all` and refused at `refuse` (REQ-207);
- if it refuses it, it is refused at `refuse` and `word` and may be read under `all` (REQ-208).

D6.

## 5. Decisions

| | Question | Options | Recommended |
|---|---|---|---|
| D1 | A binary part the container lacks | (a) read as absent, as docx4j; (b) refuse, as today | (a), for whichever values D6 gives |
| D2 | An XML part the container lacks | (a) refuse at the load, as today; (b) read as absent where nothing refers to it, which Word opens silently (`mp-01`, `mp-03`), and refuse at `refuse` where a note or header reference needs it, which Word repairs (`mp-02`, `mp-04`), reading it under `word` as Word's repair does once check 83 has Word's save; (c) read as absent always, as docx4j loads a missing JAXB part | (b), as its own section here, which would read section 1.1's six. Each reader of notes and headers would need an absent part of that kind (CR-012 section 28's absent property parts are the model), and the load has to find the references to tell the two cases apart. Until that section is written, (a) |
| D3 | What says so | (a) a warning on `pkg.warnings`, a new code `package.missing_part` beside `package.duplicate_entry` and the other load findings, agreed with docx4j and docx4j-python through the portfolio before it is minted; (b) nothing, as docx4j (a log line). Not `part.absent`: in the WD (0.76) that is a part a reading needed and supplied a default for, such as the numbering part (CR-012 section 28) | (a), as the portfolio and docx4j-python recommend (2 December 2026), shaped as section 4.1 has it; the name in the WD is Jason's |
| D4 | The API | (a) `BinaryPart.absent` and `getBytes()` throwing `PartContentMissingException`, docx4j's exception since `6c6952f8c`; (b) `getBytes()` giving empty bytes | (a): empty bytes would read as a broken image or an empty font rather than a missing one |
| D5 | Content types on save | (a) no `Override` for an absent part; (b) keep the source's | (a): docx4j's measured saves name none, though no probe had one, and docx4j-python's save already drops such an `Override`, which Word opens silently (its CR-039 section 9.7) |
| D6 | Which `repair` values | as section 4.4 | every value for the shapes Word opened silently (`mp-05` to `mp-07`); check 83 for the rest, and until then every value, as docx4j |
| D7 | No content type, a relationship other than image (`custom-bin`) | (a) absent, like any binary part; (b) refused, as docx4j | (a) if check 83 shows Word opening it silently, else (b) |
| D8 | Check 83 | (a) the portfolio's bridge; (b) by hand | (a) |

## 6. Tests and phases

**Phase 0:** check 83 (section 3.1). Word's saves and results go into `test/missing-parts/` with a SHA-1 manifest, as
check 82's do. `dx17-mp-w1`'s eight inputs and dialog screenshots go there too, copied unedited as `toggle-w1`'s were.
docx4j-76, whose probes they are, agreed on 2 December 2026. Its map (`~/claude-scratch-archive/docx4j/bridge-sets/
dx17-mp-w1.map.csv`) gives each file's description and SHA-256, and the bridge's copies match all eight. The round was
open-only, so there are no Word outputs. Each
`result.json` is cut to the fields this CR reads:
- the open (`opened`);
- each dialog's kind, text, buttons and the button pressed;
- any COM error;
- the bridge version and the Word build.

The VM's work paths are left out. Check 83's probes are built by a `build.mjs` there, and their bytes are recorded.

**Phase 1:** about a day once phase 0 is in.
- **The tests (`missing-parts.test.mjs`):**
  - docx4j's `MissingPartSaveTest` mirrored;
  - each probe's load, warning, reads and save held to section 2's table, except where a decision departs;
  - each reader of section 4.2 on the probes. Section 1's seven refer to nothing, so this needs `mp-06` and check 83's
    probes whose content names the part, reaching the readers: the image description, the inspector, the picture passes
    and REQ-522's OLE names;
  - a part given bytes after the load written;
  - flat OPC;
  - `clone()`;
  - Word's saves of check 83 read as Word's text.
- **Outside the tests:**
  - the inspector corpus's `da5a9731…` inspected and held to docx4j's findings for it, which would make 833 of the 835
    agree;
  - the bench's `d72fd74138` loaded and saved;
  - the full suite.

## 7. Scratch (2 December 2026)

`/tmp/claude-1001/-home-jharrop-git-docx4j-core-ts/f79d5f73-9c26-461b-a11d-88ab9ee7c953/scratchpad/`:
- `missing-build.mjs`: the seven probes, written to `missing/`;
- `missing-ts.mjs`: this package's loads;
- `missing-java/Probe.java` and `Probe2.java`: docx4j's loads, reads and saves;
- `d4j-head/`: docx4j at `e63f59a84`; `cp-head.txt` is its classpath;
- `missing-sweep.mjs` and `missing-sweep.txt`: the bench's 6,827.

## 8. Not in scope, and owed

- **Not in scope:**
  - a missing main part, which REQ-321 refuses;
  - an `External` relationship, which is never fetched;
  - a part present with no content type, which the registry already reads;
  - a relationships part missing, which means no relationships;
  - the zip limits, which the portfolio's defence policy covers;
  - **entry names written with backslashes** (`word\_rels\document.xml.rels`), found on the way. The portfolio's count
    excluded 5 such zips of the 50,000, which docx4j loads. Measured on 2 December 2026 on `createPackage()`'s output
    with a paragraph:
    - every entry renamed with backslashes: this package refuses it ("_rels/.rels appears to be missing");
    - the `word/` entries only: refused ("cannot find part /word/document.xml");
    - docx4j at `e63f59a84` loads both, with the paragraph; where it maps the names wasn't traced;
    - docx4j-python loads both under every `LoadOptions`, with no warning. Its store folds `\` to `/` in its key
      (`openpackaging/stores.py` :57-60, since its engine's first commit), and its save writes every name with `/`;
    - the portfolio's five, read in place: each is a FAT-platform zip whose names all use `\` but one, a stored
      `[trash]/0000.dat`, dated 1980. This package refuses each at the load ("cannot find part /docProps/app.xml"),
      and docx4j loads and saves each.
    
    Word's reading is unmeasured (section 3.1). It is a container question, not a missing part, so it is its own section
    or CR, on Jason's word.
- **Sent to docx4j-76 (2 December 2026):**
  - the `footnotes` probe (a missing JAXB part loads, reads as `null` and fails the save);
  - `getBytes()`'s `NullPointerException` on a missing binary part (at `ByteBuffer.rewind`).

  docx4j-76 confirmed both on `e63f59a84`. The second is answered by `6c6952f8c`, `PartContentMissingException`
  (section 2). The first waits on Word's answer, which docx4j-76 puts to Jason with options for docx4j's side.
- **Asked of the portfolio (2 December 2026):**
  - The registry entry `core-ts/CR-037` (portfolio `16e7020`, proposed, no dependencies: `198f7b7ae` belongs to no
    docx4j CR). Its Status line is baselined when this CR is committed.
  - docx4j-python's reading of the seven probes: answered (section 1.2).
  - A count: section 1.1. The portfolio can list the six XML documents by path. They are corpus documents, so a Word
    round on them needs Jason's own word.
  - D3's code: the portfolio recommends `package.missing_part`, and docx4j-python agrees; docx4j-76 is to be asked.
  - Word's opens: docx4j-76's round `dx17-mp-w1` (section 3), which covers part of check 83.
  - Check 83 as the bridge round `core-ts-missing-parts`, after the current round, once Jason says go.
  - After check 83, a WD statement for REQ-3xx.

## 9. Sources

- This package:
  - `src/opc/Load.mts` (`getPart`, `createPart`);
  - `src/parts/PartRegistry.mts` (`createPart`'s image rule with no content type);
  - `src/parts/BinaryPart.mts`;
  - `src/opc/Save.mts` (`saveRels`, `savePart`).
- docx4j, read in `../docx4j`:
  - `docx4j-core/.../openpackaging/io3/Load3.java` (`getRawPart`, the lazy `BinaryPart` at :730-737, the refusal at
    :871-873);
  - `.../contenttype/ContentTypeManager.java` (`getPart`, :327-335);
  - `.../parts/WordprocessingML/ImageBrokenPart.java`;
  - `198f7b7ae`'s `ZipPartStore.absentFromSource` and `notWritten`.
- The portfolio:
  - `docs/text_extraction_specification_wd.md`: REQ-207, REQ-208 and REQ-321 (WD 0.108);
  - `docs/repair_policy_across_ports.md` section 4.6's counts: 438 documents whose main part's target is missing.
- neurotic_docx_bench: `corpus/word/documents.csv` row `d72fd74138` and `AGENTS.md`'s "The oracle".
- The bridge round `dx17-mp-w1` (`~/vbShares/Office 2016/bridge/portfolio/dx17-mp-w1-mp-*/`): each probe, its
  `result.json` and its dialogs, read in place.
