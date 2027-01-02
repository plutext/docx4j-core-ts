# CR-037: a relationship to a binary part the package doesn't hold, read and saved as docx4j does

**Status:** Proposed 2026-12-02, docs only (Jason: "write it up", 2026-12-02). D3 (`package.missing_part`) was
decided on 2 December 2026, and D1, D2, D4 to D7 and D9 as recommended (Jason: "as recommended", 4 December 2026).
D10 (which missing part is XML, raised by WD 0.109's draft) is decided (c), the relationship type alone (Jason:
"decisions as recommended", 15 December 2026), after check 84 (sections 3.3 and 3.4, 13 December 2026) found Word goes by
the relationship type alone; REQ-209's draft changing to it is the portfolio's. A missing XML part stays refused
until D2's own
section is written. Phase 1 is implemented and released in 0.10.0 (2027-01-02) (section 10, 2026-12-23; Jason: "fix the parity workflow, then build CR-037 phase
1"). Phase 0 is done: Word's opens
and saves of every shape are measured, by docx4j-76's bridge round `dx17-mp-w1` and by check 83, the bridge round
`core-ts-missing-parts` run on 2 December 2026 (sections 3 and 3.2; the results in `test/missing-parts/`). Word opened
every binary shape and every unused XML part silently, and repaired only a missing XML part that a note or header
reference needs.

**Counterparts:**
- docx4j, the reference:
  - `198f7b7ae` (`VERSION_17_3_8`, local and unpushed when this was written; Jason: "yes to all 3", "yes to both"):
    a binary part named by a relationship but absent from the zip is not written on save, and its relationship is kept
    as the input had it, where the whole save failed before. Its oracle is `MissingPartSaveTest`
    (`docx4j-core-tests/.../openpackaging/io3/MissingPartSaveTest.java`).
  - `6c6952f8c` (`VERSION_17_3_8`): reading such a part's bytes throws `PartContentMissingException`, where it threw a
    `NullPointerException` (section 2, D4).
  - `6e937442f` (`VERSION_17_3_8`), after check 83: a missing XML part is handled as a missing binary part is. It
    loads as the part its content type makes it, with no content (`Part.isContentMissing()`), and `getContents()` throws
    `PartContentMissingException`. A save leaves it out and keeps its relationship and its `Override` as the input had
    them (section 2).
  - `ContentTypeManager.getPart`'s older rule: a relationship of the image type whose target has no content type is an
    `ImageBrokenPart`. Its comment quotes the shape `Target="NULL"`.
- docx4j-python: it refuses all seven of section 1's probes, as this package does (section 1.2).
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
- A save doesn't write it, and keeps its relationship and any content type `Override` as the input had them.
  Word's own save drops such a relationship where nothing refers to it, and keeps it as `Target="NULL"` elsewhere
  (section 3.2). Keeping the relationship as the input had it, as docx4j does, writes a form Word opens silently (D9).
- This applies at every value of `repair`, since Word opens every binary shape silently (D6).
- A missing XML part stays refused at the load for now. Word opens one that nothing refers to silently, and offers a
  repair where a note or header reference needs it (sections 3 and 3.2). So D2 decides reading the first as absent
  too, in its own section here, and refusing the second at `refuse`.

Check 83 also found that Word reads zip entry names written with backslashes as if they used forward slashes (section
8), which this package refuses.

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

**Since `6e937442f`** (after check 83; as docx4j-76 reports it, not measured here), a missing XML part loads as the
part its content type makes it, with no content:
- `footnotes` is a `FootnotesPart`;
- `header-xml`, typed only by the `xml` `Default`, is a `CustomXmlDataStoragePart`, as a present one so typed is.
- `getContents()`, `getDocument()`, `getData()` and `getBinder()` throw `PartContentMissingException`.
- `getJaxbElement()` stays `null`, which the PDF and HTML exports and the fonts-in-use scan read as no content.
- A save (zip, directory or Flat OPC) leaves the part out and keeps its relationship and its `Override` as the input
  had them, so the saved package reloads as the same part class.

This applies at every `RepairMode`, whether or not a reference needs the part.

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

A Word 365 round, the bridge round `core-ts-missing-parts`, through the portfolio's bridge as check 82 was (D8). Jason
gave the go-ahead on 2 December 2026 ("go-ahead for Word check 83"). `test/missing-parts/build.mjs` builds the probes
from `createPackage()`'s parts and the paragraph "Missing part probe.", the same bytes on every build, and writes the
staging set. Every job is a save with no code: Word opens the file, then saves it as docx, PDF and UTF-8 text.
- **Files:** the shapes `dx17-mp-w1` didn't try:
  - `83-00-control`: nothing missing;
  - `83a-img-null`, `83d-ole-bin` and `83f-custom-bin`: section 1's `img-null`, `ole-bin` and `custom-bin`;
  - `83b-img-null-ref`: a `w:drawing` in the body whose `a:blip r:embed` names the `NULL` image;
  - `83c-img-null-header`: the shape found in the wild (section 1.1), a header's picture naming an image relationship
    to `NULL` in the header's relationships;
  - `83e-ole-ref`: a `w:object` naming the missing OLE binary, its preview image present;
  - `83g-notes-pair`: section 1.1's six, footnotes and endnotes relationships and `Override`s (as all six have them),
    neither part, and no reference to either;
  - `83h-backslash-all` and `83i-backslash-word`: section 8's backslash-named entries, every entry and the `word/`
    entries only.

  With the missing part supplied, `83b`, `83c` and `83e` load here with no warning, so a repair Word offers is the
  missing part's, not the markup's.
- **Recorded for each of these:** whether Word opens it silently, offers a repair, or refuses it.
- **Recorded for these and `dx17-mp-w1`'s seven** (`83-mp-01` to `83-mp-07`, its files from `test/missing-parts/
  dx17-mp-w1/`):
  - what Word shows where the content refers to the part (the PDF);
  - Word's save after the open: the relationship kept or dropped, the part written or not, and the content type;
  - for `mp-02` and `mp-04`, what Word's repair left: the reference, the note, and the section's header.

### 3.2 Check 83's results

Run on 2 December 2026 from 13:45:06 to 13:49:33: Word 16.0.20326.20318 (Windows, en-AU), bridge `958f35f`, the VM's go
593 (to-vm 628). All 17 jobs completed, between the portfolio's two controls, which both opened silently. Each file was
opened once per format, with the same outcome each time. The inputs were the staged set's bytes. I read Word's saves,
PDFs and texts in place; they are copied into `test/missing-parts/check83/` with a SHA-1 manifest.

**Opens.** Every file opened silently except `83-mp-02` and `83-mp-04`. Those two offered the repair `dx17-mp-w1`
recorded, with the same dialogs.

**Saves.** Read from each `.word.docx` (its relationships parts, `[Content_Types].xml` and the references):

| Job | Shape | Word's save |
|---|---|---|
| `83a` | image → `NULL`, unused | relationship dropped |
| `83b` | image → `NULL`, a body picture embeds it | relationship kept, `Target="NULL"`, the `a:blip r:embed` naming it; no content type for it |
| `83c` | the same in a header | the same, in the header's relationships |
| `83d` | OLE → missing `.bin`, unused | relationship dropped |
| `83e` | OLE → missing `.bin`, a `w:object` names it | the object became a picture: a `w:pict` `v:shape` showing the preview (saved as `media/image1.png`); no `w:object`, no OLE relationship |
| `83f` | unknown type → `foo.bin`, no content type | relationship **kept, its target rewritten to `Target="NULL"`** |
| `83g` | footnotes and endnotes, unused, with `Override`s | both relationships and both `Override`s dropped |
| `83h`, `83i` | backslash entry names | read as the control; saved with forward slashes |
| `83-mp-01`, `83-mp-03`, `83-mp-05`, `83-mp-07` | footnotes, header, PNG, thumbnail, unused | relationship dropped |
| `83-mp-02` | footnotes, a `w:footnoteReference` needs it (repaired) | footnotes and endnotes parts created, with their relationships and `Override`s; the reference kept |
| `83-mp-04` | header, a `w:headerReference` needs it (repaired) | relationship and `w:headerReference` dropped |
| `83-mp-06` | PNG, a picture embeds it | relationship dropped; the picture kept with an empty `<a:blip/>` |

None of Word's saves gives a missing part a content type.

So Word writes `Target="NULL"` for a relationship it keeps but has no part for: `83f`'s target was `foo.bin`. That is
presumably how the `NULL` relationships in the wild came about. Section 1.1's was in a Word 12 document. A picture
naming such a relationship keeps it. A picture naming a missing file by name loses the reference instead (`83-mp-06`).

**What Word shows** (its PDFs):
- `83b` and `83c`: a box, captioned "The image part with relationship ID rIdX was not found in the file."
- `83-mp-06`: a box, captioned "The picture can't be displayed."
- `83e`: the preview image.
- Every text is the probe's paragraph, with these exceptions:
  - `83c`'s is followed by "Header.";
  - `83-mp-02`'s reads "Missing part probe.1", followed by the note separator and an empty note, the note Word's repair
    made.

### 3.3 Check 84 (D10)

A Word 365 round, the bridge round `core-ts-missing-xml-or-binary`, through the portfolio's bridge as check 83 was. It
measures D10's three shapes, where WD 0.109's REQ-209 and the registry disagree on whether a missing part is XML.
- **Approval:** Jason, 13 December 2026: "yes to all 4", the fourth being "Check 84: should I write about 8 Word probes to
  settle CR-037's D10, whether a missing part counts as XML or binary?".
- **Probes:** `test/missing-parts/build.mjs 84` builds them the way check 83's are built (createPackage()'s parts and the
  paragraph "Missing part probe."), the same bytes on every build.
- **Jobs:** every job is a save with no code. Word opens the file, then saves it as docx, PDF and UTF-8 text.

| Probe | Shape | The part | REQ-209 | The registry |
|---|---|---|---|---|
| `84-00-control` | | nothing missing | | |
| `84a-header-bin-ref` | 1 | a header relationship to `header1.bin`, `Default bin` `application/octet-stream`; a default `w:headerReference` names it | XML | binary |
| `84b-header-bin-present` | 1 | `84a` with the part present, a header | (present) | binary |
| `84c-header-none-ref` | 1 | a header relationship to `header1`, no content type at all; a `w:headerReference` names it | XML | binary |
| `84d-footnotes-bin-ref` | 1 | a footnotes relationship to `footnotes.bin`, `application/octet-stream`; a `w:footnoteReference w:id="1"` needs it | XML | binary |
| `84e-chunk-xhtml-ref` | 2 | an `aFChunk` relationship to `chunk.xhtml`, `Override` `application/xhtml+xml`; a `w:altChunk` names it | XML | binary |
| `84f-chunk-xhtml` | 2 | `84e` with nothing naming it | XML | binary |
| `84g-chunk-rtf-ref` | 2's binary twin | an `aFChunk` relationship to `chunk.rtf`, `application/rtf`; a `w:altChunk` names it | binary | binary |
| `84h-custom-xml-none` | 3 | a relationship of type `http://example.com/rel/x` to `custom.xml`, the `xml` Default removed, so no content type; unused | binary | XML |
| `84i-custom-xml-default` | 3's XML twin | `84h` under `Default xml` `application/xml` | XML | XML |

`83f` (the same unknown type to `foo.bin`, no content type) is `84h`'s binary twin. Word kept that relationship and
wrote its target as `NULL`. `mp-02` and `mp-04` are the shape 1 probes' XML twins: their names had XML content types,
and Word offered a repair for each.

**Checked here** on 13 December 2026:
- Each missing part is refused at the load today, as section 1 says, except `84-00` and `84b`, which hold every part.
- Each part given to its probe where content names it (`84a`, `84c`, `84d`, `84e`, `84g`), and `84b` as built, loads
  with no warning. So any repair Word offers is the missing part's, not the markup's.
- Given the part, the registry makes the class the table says:
  - `BinaryPart` for `84a` to `84d`;
  - `AlternativeFormatInputPart`, a `BinaryPart`, for `84e` and `84g`;
  - `DefaultXmlPart` for `84h` and `84i`.
- `84b`'s header is a `BinaryPart` here, so its text is not read. Word's PDF and text say whether Word reads it.

**What decides D10:**
- **Shape 1:** if Word treats `84a`, `84c` and `84d` as it treated `mp-04` and `mp-02` (a repair offered), Word goes by
  the relationship type, as REQ-209 does.
- **Shape 2:** if Word treats `84e` as it treats `84g`, the altChunk relationship decides, as the registry does.
- **Shape 3:** if Word treats `84h` as `83f` (kept, `Target="NULL"`) and `84i` the same, the name's `.xml` doesn't
  make the part XML to Word, as under REQ-209.

Results go into `test/missing-parts/check84/` with a SHA-1 manifest, as check 83's do.

### 3.4 Check 84's results

**The run:**
- **When:** 13 December 2026, 17:24:18 to 17:29:03, on Word 16.0.20326.20440 (Windows) with bridge `958f35f`.
- **Approval:** the VM's go 833. The VM flagged `84b`'s `.bin` part (a `w:hdr`, served as `application/octet-stream`),
  and Jason said "Run it" in the VM's session.
- **Outcome:** all 10 jobs completed between the portfolio's two controls, which both opened silently. Each file was
  opened once per format, with the same outcome each time.
- **Inputs:** the built probes, byte for byte.
- **Where:** I read Word's saves, PDFs and texts. They are copied into `test/missing-parts/check84/` with a SHA-1
  manifest.

| Probe | Open | Word's save |
|---|---|---|
| `84-00` | silent | as built |
| `84a` header → `header1.bin`, `octet-stream`, referenced | repair offered, Yes | the relationship and the `w:headerReference` dropped |
| `84b` the same, the part **present** (a valid `w:hdr`) | repair offered, Yes | the same: the header, its relationship and the reference dropped |
| `84c` header → `header1`, no content type, referenced | repair offered, Yes | the relationship and the reference dropped |
| `84d` footnotes → `footnotes.bin`, `octet-stream`, referenced | repair offered, Yes; Show Repairs lists "Footnotes 1" | footnotes and endnotes parts created (`footnotes.xml`, `endnotes.xml`, their relationships and `Override`s); the reference kept |
| `84e` altChunk → `chunk.xhtml`, `application/xhtml+xml`, referenced | repair offered, Yes | the `w:altChunk` and its relationship dropped |
| `84f` the same, unused | silent | the relationship dropped |
| `84g` altChunk → `chunk.rtf`, `application/rtf`, referenced | repair offered, Yes | the `w:altChunk` and its relationship dropped |
| `84h` unknown type → `custom.xml`, no content type | silent | the relationship kept, its target rewritten `Target="NULL"` |
| `84i` the same under `Default xml` | silent | the same |

Every text is the probe's paragraph. `84d`'s adds "Note.1" and the note separators, the note Word's repair made, as
`83-mp-02`'s did.

**What it says about D10.** In all three shapes Word goes by the relationship type, and neither the content type nor
the name changes what it does:
- **Shape 1:** a header or footnotes relationship whose target's content type isn't XML (`84a`, `84d`) or isn't given
  (`84c`), referenced, is repaired as `83-mp-04` and `83-mp-02` were. Their names had XML content types. `84d`'s repair
  is `83-mp-02`'s to the part.
- **Shape 2:** an altChunk whose type is XML (`84e`) is repaired exactly as one whose type is RTF (`84g`). Unused
  (`84f`), it goes silently, as check 83's unused binaries did.
- **Shape 3:** an unknown relationship type is kept with its target `NULL` whether the name has no content type
  (`84h`), the XML Default's (`84i`), or is `foo.bin` with none (`83f`).

So REQ-209's first clause, the relationship type ISO gives to an XML part, draws Word's line in shape 1. Its second
clause, a content type that is an XML type, puts `84e` and `84i` on the XML side, where Word treats them as it treats
`84g` and `84h`. The registry's `.xml` name rule puts `84h` with `84i` and apart from `83f`, where Word treats all
three alike. D10 now recommends (c), the relationship type alone (section 5).

**Found on the way, outside D10:** `84b`'s header, present and well formed but served as `application/octet-stream`,
is refused by Word's repair as a missing one is. Word reads a header relationship's target as a header only under
the header content type. Here the registry makes it a `BinaryPart` (section 3.3), loaded with no warning. How this
package's header readers and docx4j treat it isn't checked. Whether to say so (a warning) is for a later section.

## 4. Proposal

### 4.1 The load

Where `createPart` finds no entry, it asks the registry what the part would be, as it does for a present one. The
registry decides by the relationship type for the five types it registers that way: altChunk, an embedded package, an
OLE object, custom XML and SpreadsheetML custom data. Otherwise it decides by the content type the package gives the
name (an `Override`, else a `Default` by extension): a registered content type, an image type, an XML type or an
`.xml` name, else binary. With no content type, it decides by the image relationship type, else an `.xml` extension,
else binary (`PartRegistry.createPart`). A header or footnotes relationship is typed by its content type, like any
other. A part that isn't there is decided by its relationship type alone (D10 (c)): XML where the type is on section
4.1.1's list, binary otherwise, whatever its content type or name says. docx4j decides a missing part through
`ContentTypeManager.getPart` by the content type, as for a present one, and refuses where no content type is given (D7).
- A part whose type is binary is created and marked **absent**. Its class is the one the registry makes where that is
  a `BinaryPart` (an `ImagePart` for an image relationship, with a content type or without), else a plain `BinaryPart`
  (an XML-typed altChunk, `84e`; an unknown type's `.xml` target, `84i`). Its relationships part is not looked for,
  since a part that isn't there has none.
- A part whose type is XML is refused as today, until D2's section is written: Word opens one that nothing refers to
  silently (section 3). Refusing it also keeps REQ-321's refusal of a missing main part.
- A target with no content type under any other relationship is binary by its type, and absent like any binary part
  (D7), where docx4j refuses.

The relationship is kept, as now. A second relationship to the same absent part finds it as for any part. The store's
lookup already ignores case, as docx4j's `absentFromSource` does.

#### 4.1.1 Which relationship types are XML (D10)

The list is REQ-209's in WD 0.109's draft (the portfolio, 15 December 2026; uncommitted, and its commit is Jason's).
The portfolio drew it from ECMA-376 5th edition Part 1, the text of ISO 29500-1, and from Part 4's §9.2 to §13.2 for the
transitional forms. A missing part is XML where its relationship's type is on the list, and binary otherwise. The type
alone decides. Neither the content type (an `Override` or a `Default`) nor the name's extension changes it.

Under `http://schemas.openxmlformats.org/officeDocument/2006/relationships/`:
- **WordprocessingML (§11.3):** `comments`, `endnotes`, `fontTable`, `footer`, `footnotes`, `glossaryDocument`,
  `header`, `numbering`, `officeDocument`, `settings`, `styles`, `webSettings`.
- **SpreadsheetML (§12.3):** `calcChain`, `chartsheet`, `comments`, `connections`, `dialogsheet`, `drawing`,
  `externalLink`, `officeDocument`, `pivotCacheDefinition`, `pivotCacheRecords`, `pivotTable`, `queryTable`,
  `revisionHeaders`, `revisionLog`, `sharedStrings`, `sheetMetadata`, `styles`, `table`, `tableSingleCells`,
  `usernames`, `volatileDependencies`, `worksheet`, `xmlMaps`.
- **PresentationML (§13.3):** `commentAuthors`, `comments`, `handoutMaster`, `notesMaster`, `notesSlide`,
  `officeDocument`, `presProps`, `slide`, `slideLayout`, `slideMaster`, `slideUpdateInfo`, `tags`, `viewProps`.
- **DrawingML (§14.2):** `chart`, `chartUserShapes`, `diagramColors`, `diagramData`, `diagramLayout`,
  `diagramQuickStyle`, `tableStyles`, `theme`, `themeOverride`.
- **Shared (§15.2):** `customXml` (custom XML data, bibliography, additional characteristics and content parts),
  `customXmlProps`, `custom-properties`, `extended-properties`.

Two more types come from ISO 29500-2, because Part 1 takes their parts from it (§15.2.8, §15.2.12.1):
- `http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties`;
- `http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature`.

Everything else is binary. That includes `aFChunk`, `control`, `customProperty`, `oleObject` and `package`, whose parts
ISO lets hold any content type. It also includes `image`, `audio`, `video`, `font`, `printerSettings`, `thumbnail`,
`vmlDrawing` (Part 4 only) and any vendor's extension type. A Strict package's types take these forms on conversion;
only `extendedProperties` and `customProperties` change their names. This package doesn't read Strict.

The portfolio's three drafting choices, and this package's view:
1. **Every part type in ISO 29500-1, SpreadsheetML's and PresentationML's included.** Agreed: this package reads
   pptx and xlsx through the same load.
2. **The two ISO 29500-2 types.** Agreed. Nothing refers to either by `r:id`, so until D2's section a missing core
   properties part is refused as today, and after it read as absent.
3. **Microsoft's extension types for XML parts are binary** (`commentsExtended`, `people`, `diagramDrawing`, ...).
   Agreed for now, though Word hasn't been measured on one missing. Such a part is then read as absent at every value
   of `repair`, and a reader that looks for it has to take an absent `BinaryPart` as no part.

**The mail merge recipient data part is binary** (the portfolio, 15 December 2026, answering this package's question).
Its root is `w:recipients`, and the settings part names it through `w:mailMerge`'s `w:recipientData`, an `r:id`.
- ISO 29500-1 §16.1 lists the part, but §11.3 gives it no content type.
- §17.14.28 names the type `.../relationships/mailMergeRecipientData` and lets it target a part "of an application-defined
  content type". So it is an open-content type, like `aFChunk` and `control`, and binary.
- Word writes another type, `http://schemas.openxmlformats.org/officeDocument/2006/relationships/recipientData`, which
  neither Part 1 nor Part 4 defines. All 296 corpus documents the portfolio read have that type. 288 give the part
  `application/vnd.ms-word.mailMergeRecipientData+xml`, and 8 give it the `openxmlformats` form. A type neither defines
  is binary too.

REQ-209 names `mailMergeRecipientData` in its binary list and notes Word's `recipientData`. So a missing one is read as
absent at every value of `repair`. Unmeasured: whether Word repairs a missing one that a `w:recipientData` names, as it
repairs a missing header. That would be one probe in a later Word round, which needs Jason's word.

Each absent part is one warning on `pkg.warnings` (D3), once per part name, with no address, like
`package.duplicate_entry`:
- its selector is the resolved part name (`/docProps/thumbnail.jpeg`, `/word/NULL`);
- its detail is each source part and relationship id that names it, with the relationship's type and target as written.
  How the entries join is open in WD 0.109's draft. The portfolio recommends one entry per relationship in load order,
  the source part, Id, Type and Target separated by spaces with Target last, and the entries separated by a line feed.
  This package agrees, for docx4j and docx4j-python to agree too.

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
- **Its relationship:** written as the input had it (D9). An untouched relationships part is copied as now, byte for
  byte. Word's own save does otherwise (section 3.2): it drops the relationship where nothing refers to it, keeps it
  as `Target="NULL"` where a picture embeds it or its type is one Word doesn't know, and drops it with the picture's
  reference where a picture names a missing file. Every form Word met, the input's included, opened silently.
- **Content types:** an `Override` the source had for it is kept, as docx4j's `6e937442f` keeps it, and a `Default`
  stays (D5). The saved package then reloads as the same part class: for an XML part the `Override` is often all that
  types it. Word opened the input form, `Override`s included, silently (`mp-01`, `83g`). Word's own saves drop such an
  `Override` (`83g`). docx4j-python refuses a missing part at the load today. Its save writes every `Override` it read,
  an orphan's included, and drops one only for a part that a cut relationships part or a second main part left
  unreached (its CR-032 section 11.2 and CR-033). Its CR-039 section 9.7 records that Word opened a save holding an
  orphan's `Override` silently (`main-orphan-override`). An absent part never gets an `Override` the source didn't
  have.
- **Reporting:** nothing is lost, since nothing was read, so CR-025's gate isn't involved. `pkg.lastSave` lists the
  parts left out (`absent`).
- **`clone()`:** it goes through a save, so the clone has the same absent part.

### 4.4 At which values of `repair`

docx4j applies its rule at every `RepairMode`. Word opened every binary shape silently (sections 3 and 3.2):
- the thumbnail;
- the PNG, with and without a picture naming it;
- the `NULL` image, alone, in the body and in a header;
- the OLE binary, with and without a `w:object` naming it;
- the unknown relationship.

That is Word's reading, not a repair, so the rule applies at every value, `refuse` included (D6). Only a missing XML
part that a reference needs made Word offer a repair. That is D2's: refused at `refuse` and read under `word` and `all`
(REQ-207).

## 5. Decisions

D1, D2, D4 to D7 and D9 were decided as recommended (Jason: "as recommended", 4 December 2026), D3 and D8 on
2 December 2026. D10 came after, from WD 0.109's draft, and was decided as recommended (Jason: "decisions as
recommended", 15 December 2026).

| | Question | Options | Decision |
|---|---|---|---|
| D1 | A binary part the container lacks | (a) read as absent, as docx4j; (b) refuse, as today | **Decided (a)**, at every value (D6) |
| D2 | An XML part the container lacks | (a) refuse at the load, as today; (b) read as absent where nothing refers to it, which Word opens silently (`mp-01`, `mp-03`), and refuse at `refuse` where a note or header reference needs it, which Word repairs (`mp-02`, `mp-04`), and under `word` read as Word's repair does (section 3.2: a missing notes part read as empty notes holding the referenced note, empty; a missing header dropped with its reference); (c) read as absent always, at every value, as docx4j does since `6e937442f` | **Decided (b)**, as its own section here, which would read section 1.1's six (`83g`'s shape, opened silently). Each reader of notes and headers would need an absent part of that kind (CR-012 section 28's absent property parts are the model), and the load has to find the references to tell the two cases apart. (b) differs from docx4j only for a part a reference needs, at `refuse`, where Word offers a repair (REQ-207). Until that section is written, (a) |
| D3 | What says so | (a) a warning on `pkg.warnings`, a new code `package.missing_part` beside `package.duplicate_entry` and the other load findings, agreed with docx4j and docx4j-python through the portfolio before it is minted; (b) nothing, as docx4j (a log line). Not `part.absent`: in the WD (0.76) that is a part a reading needed and supplied a default for, such as the numbering part (CR-012 section 28) | **Decided (a), `package.missing_part`** (Jason: "yes to the warning name, package.missing_part", 2 December 2026), as the portfolio and docx4j-python recommended, shaped as section 4.1 has it |
| D4 | The API | (a) `BinaryPart.absent` and `getBytes()` throwing `PartContentMissingException`, docx4j's exception since `6c6952f8c`; (b) `getBytes()` giving empty bytes | **Decided (a)**: empty bytes would read as a broken image or an empty font rather than a missing one |
| D5 | Content types on save | (a) no `Override` for an absent part, as Word's own save (`83g`); (b) keep the source's, as docx4j's `6e937442f` | **Decided (b)**, the recommendation changed from (a) after `6e937442f`. It follows D9: the save writes the package as it came, which Word opened silently with its `Override`s (`mp-01`, `83g`), and a reload reads the same part class. This CR first said docx4j-python drops such an `Override`; the portfolio found that wrong (4 December 2026). Python refuses a missing part today, and its save keeps every `Override` it read, an orphan's included (section 4.3), so its counterpart would most likely keep it too. Should the ports still differ, Jason's ruling given in the portfolio's session holds: "Leave them different" |
| D6 | Which `repair` values | as section 4.4 | **Decided:** every value. Word opened every binary shape silently (section 3.2), and docx4j applies its rule at every `RepairMode` |
| D7 | No content type, a relationship other than image (`custom-bin`) | (a) absent, like any binary part; (b) refused, as docx4j | **Decided (a)**: Word opened `83f` silently and its save kept the relationship (as `Target="NULL"`) |
| D8 | Check 83 | (a) the portfolio's bridge; (b) by hand | **Decided (a)** (Jason: "go-ahead for Word check 83", 2 December 2026); run 2 December 2026 as the bridge round `core-ts-missing-parts` (section 3.2) |
| D9 | The relationship on save | (a) written as the input had it, as docx4j's `198f7b7ae`; (b) as Word's save writes it (section 3.2): dropped where nothing refers to it, kept as `Target="NULL"` where a picture embeds it or its type is unknown, dropped with a picture's reference where the picture names a missing file | **Decided (a)**: an untouched relationships part is then copied byte for byte, as every other untouched part is, and Word opened every input form silently. (b) would rewrite parts nobody edited and drop content references, which Word does only on its own save |
| D10 | Which missing part is XML and which binary | (a) the WD's rule (REQ-209 in WD 0.109's draft, the portfolio, 4 December 2026, uncommitted): XML where ISO 29500-1 gives the relationship type to an XML part or the content type is an XML type, else binary; (b) the class the registry makes (section 4.1); (c) the relationship type alone: XML where ISO 29500-1 gives the relationship type to an XML part, else binary, whatever the content type or the name | **Decided (c)** (15 December 2026), recommended since check 84 (section 3.4). The three differ in three shapes, none in section 1.1's count. Check 84 measured all three: Word goes by the relationship type in each, and neither the content type nor the name changes what it does. (a)'s content-type clause puts an XML-typed altChunk (`84e`) and an unknown relationship's XML-typed target (`84i`) on the XML side, where Word treats them as their binary twins (`84g`, `84h`). (b)'s `.xml` name rule splits `84h` from `83f`, which Word treats alike. (c) needs ISO 29500-1's table of relationship types whose target is an XML part. REQ-209's draft has stated it since 15 December 2026 (section 4.1.1) |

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

The VM's work paths are left out. That copy is in `test/missing-parts/dx17-mp-w1/` with its `manifest.json`.

Check 83's probes are built by `test/missing-parts/build.mjs` (section 3.1). Its results are in
`test/missing-parts/check83/`: each job's trimmed `result.json`, Word's save, PDF, UTF-8 text and dialogs, copied
unedited and renamed `<job>.<file>`. Its `manifest.json` records each file's SHA-1 and each input's: the inputs are
not copied, since `build.mjs` writes them byte for byte and `dx17-mp-w1/` holds the rest. Phase 0 is done
(2 December 2026).

**Phase 1:** about a day.
- **The tests (`missing-parts.test.mjs`):**
  - docx4j's `MissingPartSaveTest` mirrored;
  - each probe's load, warning, reads and save held to section 2's table, except where a decision departs;
  - each reader of section 4.2 on the probes. Section 1's seven refer to nothing, so this needs `mp-06` and check 83's
    probes whose content names the part, reaching the readers: the image description, the inspector, the picture passes
    and REQ-522's OLE names;
  - a part given bytes after the load written;
  - flat OPC;
  - `clone()`;
  - Word's saves of check 83 read as Word's text (`check83/*.utf8.txt`), and the probes' saves here opened in Word's
    forms (D9's input form, which Word opened silently).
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

- **Owed here:** D2's section, a missing XML part read as D2's (b) has it. Until it is written, such a part is
  refused at the load, as today.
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
    
    Word reads both forms silently, as the control, and its save writes every name with `/` (check 83's `83h` and `83i`,
    section 3.2). So this package is the only one of the four that refuses them. It is a container question, not a
    missing part, so it is its own section or CR, on Jason's word. The recommendation would be the store keying an
    entry's name with `\` read as `/`, as docx4j-python's does, said once on `pkg.warnings`, and a save writing `/`.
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
  - D3's code: the portfolio recommended `package.missing_part`, and docx4j-python agreed; Jason decided it on
    2 December 2026.
  - Word's opens: docx4j-76's round `dx17-mp-w1` (section 3), which covers part of check 83.
  - Check 83 as the bridge round `core-ts-missing-parts`, after the current round: Jason's go-ahead given on
    2 December 2026; run the same day (to-vm 628, the VM's go 593), the results in section 3.2.
  - After check 83, one WD statement: the rule at each value of `repair`, and `package.missing_part` added to REQ-801
    with section 4.1's selector and detail. The portfolio drafts it for Jason; the bare name doesn't go in before then.
    The decisions went to the portfolio on 4 December 2026. It drafted WD 0.109 (REQ-209, uncommitted there) and put
    two questions to Jason in its session. His answers, as it reports them: the XML case waits for D2's section
    ("Wait for core-ts"), and on D5 "Leave them different". The portfolio also found that D5's premise misread
    docx4j-python (section 4.3), and REQ-209 carries D10's three shapes as an Open item.
    On 15 December 2026, after D10 was decided, the portfolio redrafted REQ-209 to (c), with the list in section 4.1.1,
    and closed that item. This is still uncommitted there.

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

## 10. Phase 1 (2026-12-23)

Built on Jason's word ("fix the parity workflow, then build CR-037 phase 1", 23 December 2026), as sections 4 and 5 have it.

**The load** (`src/opc/Load.mts`, `createPart`):
- A part the container lacks is XML or binary by its relationship's type alone (D10 (c)). The type is looked up in
  section 4.1.1's list, `XML_PART_RELATIONSHIP_TYPES` (`src/opc/xmlPartRelationships.mts`, exported from `./opc` with
  `isXmlPartRelationship`): 58 types, 56 from Part 1 and 2 from Part 2.
- An XML part is refused as before ("cannot find part"), until D2's section. So is a main part named by any of the
  package's main relationship types (REQ-321), `graphicFrameDoc` included, which isn't on the list.
- A binary part gets the class the registry makes where that is a `BinaryPart`, else a plain `BinaryPart` with the
  content type the package gives the name, or `application/octet-stream`. It is marked absent (`markAbsent()`), at every
  value of `repair`.
- Its relationships part isn't looked for.
- It gets no shortcut. Every binary relationship type that sets one (`commentsExtended`, `commentsIds`,
  `commentsExtensible`, `people`) types it as an XML part, which an absent `BinaryPart` isn't, so a reader finds no part,
  as section 4.1.1's third choice asks.
- A second relationship to the same name finds the same part and joins its warning's detail.

**The warning:** `MissingPartWarning` (`package.missing_part`) on `pkg.missingParts` and `pkg.warnings`, after the
load's other findings, once per part name:
- `partName`, the selector;
- `relationships` (`source`, `id`, `type`, `target`), in the order the load met them;
- `detail`, those relationships, one per line, each with its fields separated by spaces, as agreed with the portfolio;
- a `message`.

`repaired` doesn't count it. The text model raises `TextWarning.PACKAGE_MISSING_PART` with the same selector and
detail, no address. docx4j's text model doesn't raise it yet; it waits for WD 0.109.

**Reading (D4):** `BinaryPart.absent`, true until `setBytes`. `getBytes()` throws `PartContentMissingException`
(`./opc`, a `Docx4JException` carrying `partName`). Its message is docx4j's ("… has no content: the package doesn't hold
it (…, but the package's source has no entry …)"), and it names the relationship: "rIdX in
/word/_rels/document.xml.rels names it". Of section 4.2's readers:
- **`InlinePicture`:** an absent image is no image part. `imagePart()` is `undefined`, `imageFormat` is `Unsupported`, and
  `getBase64()` refuses as for a linked image.
- **The picture pass:** `updateFromPictureControl` skips a control whose image is absent, as for no image.
- **`insertOoxml` and Word fragments:** `copyReferencedParts` copies an absent part as an absent part, under its
  relationship, and removes the `Override` that `addPart` gives it. So the target's save leaves it out and keeps the
  relationship. The target's `missingParts` doesn't list it, since it isn't a load finding.
- **The flat OPC export:** the save, below.
- **`MarkdownExporter`:** already wrote a picture whose bytes it can't read as `![alt]()`, REQ-703's form. Tested.
- **`InspectStore`:** already read around a part it can't read. Held to docx4j below.
- **`TextContext`, `WordprocessingMLPackage` and `picturePlaceholder.mts`:** unchanged.
  - `TextContext` reads the core and extended properties and the custom XML stores, all on section 4.1.1's list, so all
    still refused when missing.
  - `seedAnnotationIds` reads only `XmlPart`s.
  - The placeholder reads only the image part it added itself.
- **The text model:** keeps an absent image's part on its `TextImage`, as docx4j's model gives it. Its default describer
  reads no bytes.

**The save** (`src/opc/Save.mts`): an absent part is not written (zip, directory or flat OPC) and is listed on
`lastSave.absent`. `dropDoctypes` no longer counts an absent part as an edit. Before this, an untouched save of a package
holding one would have rewritten every part with a DOCTYPE. `clone()` goes through the save, so the clone reads the
same absent part.

**Corrections to the sections above:**
- **Section 4.1** named `84e`'s missing altChunk as a plain `BinaryPart`. The registry decides an altChunk by its
  relationship, so it is an `AlternativeFormatInputPart`, as section 3.3 says of the part present. `84f` and `84g` are
  too. Only `84h` and `84i`, the unknown type's `.xml` targets, are plain `BinaryPart`s, where the registry would make a
  `DefaultXmlPart`.
- **Section 4.3 and D9** said an untouched relationships part is copied byte for byte. It isn't, and never was here:
  every relationships part is marshalled on save, its attributes in this package's order (`Id`, `Target`, `Type`). What
  D9 asks holds: each relationship is written with the `Id`, `Type`, `Target` and `TargetMode` the package gave it,
  which the test compares.

**Departures from docx4j, as decided:**
- D2: the XML shapes (`mp-01` to `mp-04`, `83g`, `84a`, `84c`, `84d`, a custom XML store's missing properties part) are
  refused here, where docx4j reads them since `6e937442f`.
- D7: `83f` is read here, where docx4j refuses it.
- D10: `84a` (docx4j: an absent `BinaryPart`) is refused here as a header. `84i` (docx4j: an absent
  `CustomXmlDataStoragePart`) is an absent `BinaryPart` here.

**Tests:** `test/missing-parts.test.mjs`, 25 tests:
- **The rounds:** each round's manifest; `build.mjs`'s probes are the bytes Word was given.
- **The load:** section 4.1.1's list; every probe at every value of `repair` (14 binary probes read as absent, 8 XML ones
  refused, the controls, the backslash names still refused); the exception.
- **docx4j's `MissingPartSaveTest`:** mirrored, its XML cases as D2's departure.
- **The save:** relationships, `Override`s, an edited save, the DOCTYPE case, `clone()`, a second relationship, the
  shortcut.
- **Each reader above.**
- **Word's saves:** all 27 jobs of checks 83 and 84 read with Word's text, the notes Word's repair made (`83-mp-02`,
  `84d`) aside. The five that keep a relationship to `Target="NULL"` (`83b`, `83c`, `83f`, `84h`, `84i`) were refused
  before and now read `/word/NULL` as absent.

Each reader test was checked by taking its guard out of `dist/` and seeing it fail.

**Held to docx4j outside the tests.** docx4j's `Inspect.of` and this package's were run on every probe, and on section
0's two files read in place. docx4j was `VERSION_17_3_10` at `8697542b6`, built for CR-001 section 28.
- **Field for field the same** (kinds and parts) wherever both read the file: `83a` to `83d`, `84i`, `mp-05` to `mp-07`,
  the controls, `84b`, the inspector corpus's `da5a9731…` (its 2,723 characters of findings identical) and the bench's
  `d72fd74138`. Both files load here now, save without the part and reload with the same text.
- **docx4j throws `PartContentMissingException`** from `Inspect.of` on `83e` (a `w:object` whose OLE binary is missing)
  and on `84e`, `84f` and `84g` (an altChunk whose chunk is missing): its inspector reads those bytes unguarded. Here
  `83e` gives `object.embedded` at the missing part, `COMPLETE`. Each altChunk gives `altchunk` with the chunk skipped as
  `unreadable`, `PARTIAL`. Owed: a report to docx4j-76, through the portfolio.
- **The 835-document run** of CR-036 section 5.5 isn't repeated. Its one load difference of this kind, `da5a9731…`, now
  agrees.

**Still owed:** D2's own section (a missing XML part). The registry entry went to the portfolio after the commit
(`a056251`, 23 December 2026), and the docx4j inspector report above with it, for docx4j-76. docx4j fixed it the same day,
at Jason's word ("fix, as an ordinary fix, the inspector throwing when an OLE object's binary or an altChunk's part is
missing"), in `85368cfb7` (local, its push Jason's): `InspectPackage.bytes()` reads a missing part as none, so `83e` gives
`object.embedded` and the chunks `altchunk` skipped as `unreadable`, as here. To check once pushed: these probes against
docx4j's build. docx4j's text model has no `package.missing_part` yet, a change of its own for Jason.
