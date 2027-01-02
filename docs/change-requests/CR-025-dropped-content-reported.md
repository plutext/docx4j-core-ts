# CR-025: Content a read drops is reported, and a save doesn't lose it unasked

**Status:** Proposed 2026-11-05, at Jason's "we'd better draft those CRs please", after the portfolio session's question on the
repair policy's P7. Measured here the same day (section 1). D1 to D8 decided 2026-11-05, all as recommended (Jason: "CR-025 decisions as
recommended"; section 5), D1's code agreed with python the same day (its CR-033 Q9, `f96f463`); D2 is P7 for this package. D4, which waited for Word check 76 (run 2026-11-05), decided the same day as recommended (Jason: "CR-025 D4 as recommended"): what a read drops stays dropped. D9, raised afterwards, decided the same day as recommended (Jason: "CR-025 D9 as recommended"): CR-021's pass reports what it removes. Its wording decided 2026-11-06, python's narrower reading (Jason: "CR-025 D9's wording: take python's narrower version"): what goes with its content. Docs only, nothing implemented. Its sibling is docx4j-python's CR-033 (phase B, proposed), whose names this CR follows where the two packages'
shapes allow. D7 changed 2026-11-06 at Jason's word: this CR goes in 0.7.0. Implemented 2026-11-06, phases 1 to 3 (sections 2.8 to 2.10), released in 0.7.0 (2026-11-09). CR-026 depends on this CR. Section 8, a follow-up proposed 2026-11-08 (Jason: "rn-06/rn-07: CR-025 follow-up"): a relationships part in a wrong namespace, which loses parts past this CR's report and gate. D10 to D13 decided 2026-11-08 as recommended (Jason: "yes, build it as recommended"), built (section 8.5) and committed at his "commit section 8". Section 9, a fault in the copy step after objects 0.8.0, fixed 2026-11-09 (`c65032e`). Section 10, a follow-up proposed 2026-11-09 (Jason: "commit, then read python's CR-033 then draft the CR-025 follow-up"): what Word's own save drops written without it and listed, not refused, as python's CR-033 now has it. D14 to D19 decided the same day as recommended (Jason: "section 10.6 decisions as recommended. please implement"), and implemented (section 10.7), released in 0.7.0. Section 11, a fault in section 10's classes, fixed 2026-12-29 (Jason: "yes, push, then make the password fix"), released in 0.10.0 (2027-01-02): a protection element's ISO password was written away as `dropped`. Section 12, the same day (Jason: "yes"): a custom number format lost, not dropped. Section 13, the same day: objects 0.11.0 binds both, so they are kept and the two rules are gone. Sections 15 and 16, 2027-01-02 (Jason: "yes to both"), released in 0.10.0 (2027-01-02): a tree from `readContents()` given back by `setContents` is held to what its read dropped, and ONLYOFFICE's `pic:nvPr` is dropped, as Word's save drops it, not refused.

## 0. Summary

When a part is unmarshalled, the runtime drops what the model has no place for: every attribute it doesn't map, and an unknown
element in 12 of the 32 hosts tried (in the other 20 the element fails the part, which is CR-026). Nothing is said. The tree no
longer holds them, so a save that re-marshals the part writes it without them. An untouched save is safe, but the loss needs
no edit: `getContents()` then `save()` is enough.

jsonix has been able to report all of this since its CR-006. This package has never asked. The proposal:

1. Ask, in `XmlPart.unmarshal`, and keep each dropped item as a `part.skipped` warning.
2. At save, copy the source bytes of a part that holds skipped content and was read but not changed, so that reading costs nothing.
3. Refuse the save of a part that was changed and would lose skipped content (`SaveLossException`, `save.content_lost`), unless
   the caller has said the loss doesn't matter (`pkg.checkLossOnSave = false`).

The case is rare in what we hold: 1 package of 720, one Word 2010 setting. Step 2 is what stops that file's readers being
refused. The model can lose more than that corpus shows, a password hash among it (section 1).

## 1. Here today (measured 2026-11-05, `b07134f`, objects 0.7.0, `@docx4j/jsonix` 3.11.0)

| Dropped by the read | Untouched save | `getContents()`, then save | Said |
|---|---|---|---|
| An attribute the model doesn't map | kept, byte for byte | **lost** | nothing |
| An unknown element in `w:document`, `w:pPr`, `w:rPr`, `w:tblPr`, `w:tblGrid`, `w:tcPr`, `w:sdt`, `w:sdtEndPr`, `w:sectPr`, `w:style`, `w:lvl`, `w:settings` | kept, byte for byte | **lost** | nothing |

- **The attributes tried:** on the first `w:p` and `w:r` of `loadAndSave.docx`, one each in the `wordml201011` namespace, in a
  private namespace (both listed in `mc:Ignorable`), and an unknown name in the `w:` namespace. All six went.
- **"Nothing" means:** `part.warnings` and `pkg.warnings` empty after the read and after the save, `pkg.lastSave`'s three lists
  empty, and no console output.
- **What survives:** `mc:Ignorable` and the `xmlns` declarations, so the saved part can declare prefixes it no longer uses.
- **A private read doesn't count:** `readContents()` leaves a part to be copied, and `getPropertyResolver()` alone left the
  attributes below in place. The loss follows `getContents()`.

**A real file.** `test/fixtures/parity/NumberingImplicitNumId.docx` (Word 2010, `AppVersion` 14.0000) has a
`w:stylePaneFormatFilter` holding `w:val="3F01"` and 15 more attributes (`w:allStyles`, `w:customStyles`, ...). The model maps
only `w:val`, so a re-marshal writes `<w:stylePaneFormatFilter w:val="3F01"/>`. Objects CR-019 finds the 15 repeat `w:val`'s bits,
so this is a loss of form rather than state.

**The corpus.** Every package committed under `test/`, through the real load path with the callbacks attached in memory:

| | |
|---|---|
| Packages | 724: 720 unmarshalled in full, 4 refused at the load (check 75's duplicate entries) |
| Attributes dropped | 15, all the file above |
| Elements dropped | 0 |
| Text dropped | 1: check 72's `72m`, already reported as `target.misplaced` (CR-016) |

This corpus was gathered for other reasons, so it says the case is rare in what we hold and no more. docx-platform-tests' four
content-control inputs, read as data (CR-023 section 1), hold both shapes. python reports its samples' `part.skipped` empty too.

**What the model can lose beyond the corpus.** Objects CR-019 compared `wml.xsd` with ISO 29500's transitional schema. Each of
these was then measured through the facade here. None is in the 724 packages, and how often they occur in the wild isn't known:

| Element | Dropped | What's left |
|---|---|---|
| `w:documentProtection` | `w:algorithmName`, `w:hashValue`, `w:saltValue`, `w:spinCount` | `w:edit` and `w:enforcement`: **the restriction stays and the password hash goes**, a loss of state |
| `w:writeProtection` | The same four | An empty element |
| `w:cnfStyle` | Its on/off attributes | `w:val` |
| `w:numFmt` | `w:format`, and `w:val="custom"` is refused too | `<w:numFmt/>` |
| `w:tc` | `w:id` | The cell |

The older `w:hash`, `w:salt` and `w:crypt*` attributes round trip.

**The other ports.**

| | The read | Reported | A re-marshal |
|---|---|---|---|
| docx4j 17.3.5 | drops (measured: 24 of 26 hosts, CR-026 section 1) | no (the repair policy's P7; `broken_producer_repairs_across_ports.md` section 4 item 4) | loses it |
| docx4j-python | drops | `part.skipped` (`SkippedNode`) | loses it, nothing on `last_save`, until its CR-033 phase B refuses |
| this package | drops | nothing | loses it |

**Word.** Check 36: Word 2010's saves drop what it doesn't know, declared or not (`w15:appearance`, `w16du:dateUtc`), and Word
365's saves keep those two, which it knows. Check 76 (CR-026 section 4) has Word 365 the same: its saves drop what it doesn't know,
attribute or element and all the element held, with no message, or it refuses the file. The exception is what an unknown `w:` element
holds in a content host, which it reads (CR-026 section 4.4, D7).

## 2. Proposal

### 2.1 The report

`XmlPart.unmarshal` passes `onUnexpectedAttribute`, `onUnexpectedElement` and `onUnexpectedText` beside its three existing
callbacks. They stay at that one call: objects CR-007 keeps them per call because a drop is sometimes the mechanism
(`recordPPrChange`'s `deepCopyAsSync` drops what `CT_PPrBase` doesn't declare, on purpose), so nothing changes for a deep copy.

Each dropped item is one warning on the part, gathered by `pkg.warnings`:

```ts
interface ContentSkippedWarning {
  code: 'part.skipped';
  partName: string;
  kind: 'element' | 'attribute' | 'text';
  name: string;         // 'ext:opaque'; for text, its first 80 characters
  parentName: string;   // 'w:sdtPr'
  parentClass?: string; // 'org_docx4j_wml.SdtPr'; absent for what CR-021's pass removes
  path: string;         // '/w:document/w:body/w:sdt/w:sdtPr/ext:opaque'; an attribute's last step '@ext:a'
  ignorable: boolean;   // its namespace is listed in the part's mc:Ignorable
  line?: number;        // where the parser gives one, as target.misplaced
  column?: number;
  message: string;
}
```

`kind`, `parentClass`, `path` and `line` are python's `SkippedNode`, with `qname` and `parent_qname` as `name` and `parentName`.
`ignorable`, `column` and the `text` kind are this package's. A string CR-016's walk already reports as `target.misplaced` isn't
reported twice. Parts are unmarshalled lazily, so a part never read reports nothing, and has lost nothing.

**One route doesn't reach the callbacks (D9).** CR-021's pass runs first, so an element in a `w:t`, `w:instrText`, `w:delText` or
`w:delInstrText` is gone before the runtime sees it: `<w:t>a<ext:opaque/>b</w:t>` becomes `<w:t>a</w:t><w:t>b</w:t>`. All that shows
is `br.outside_run`'s `textElements` count, which names nothing, and the gate can't see it. Phase 1 has the pass add a `part.skipped`
for each element that goes with all it holds, where `givesItsText` says no, so the report and the gate cover it. An element that gives its text
isn't listed, as in python's report, since `part.skipped` is shared: no words go with it. Check 76 raises the
stakes: Word drops such an element with its text, and since CR-026's D6 so does the pass, so words go here with only a count to show for them.
Reported so, such a part comes under 2.2: read and not changed, it's copied with the element still in it, where a save today writes it
repaired. If Word refuses that file (`76v`), it stays refused until the caller gives the part its tree back, as 2.4 says of `76e`.
An element in no namespace gives its text and isn't listed, so a read part holding one is written without it, as a save does today.

### 2.2 A part read and not changed is copied (D3)

The save re-marshals every unmarshalled part because it can't tell a part that was read from one that was changed. For a part
holding `part.skipped` warnings, and only such a part, it can afford to find out: unmarshal the source bytes again and compare
that tree's marshal with the current tree's. If they're equal, nothing changed, so the source bytes are copied as for an untouched
part, with nothing lost and nothing refused. Like an untouched part it then skips what a marshal does: the normalising (CR-015) and
the checks for values past Word's range and for misplaced content, so `lastSave` lists nothing for it.

Tried on the settings part of the real file above: equal after a read, unequal after setting `zoom`, about 15 ms including a
package load. That is one part. Phase 2 has to hold it over every fixture with skipped content injected.

### 2.3 The gate (D2, the repair policy's P7)

A part that holds skipped content and was changed would lose that content. Beside CR-016's check, before anything is written, the
save throws `SaveLossException` (`code: 'save.content_lost'`, `losses`: one `{ partName, kind: 'skipped', count }` per part), with
python's message and this package's way out:

> Saving would lose content: /word/document.xml holds 1 item the load skipped (part.skipped). Set pkg.checkLossOnSave = false to write the part without it.

What the gate never refuses: a part not re-marshalled, a part 2.2 copies, a part given new contents with `setContents` (the caller
replaced the tree).

The gate asks more than Word does. Where Word 365 opens such a file, its own save drops this content with no message (check 76). `checkLossOnSave` is
how a caller takes Word's behaviour.

### 2.4 Saving anyway (D8)

A caller who doesn't care about the loss sets `pkg.checkLossOnSave = false` (on by default). The part is written without the items,
and each goes to a new `pkg.lastSave.lost`, so the save still says what went. It is a package property like `normaliseOnSave`,
`checkContentOnSave` and `writeTimesOnSave`: copied by `clone()`, settable after a refusal, and reaching `save`, `saveFlatOpc` and
`saveTo` alike, where a per-call flag would have to go on all three. 2.2 still runs, so a part read and not changed is copied
whatever the setting: the switch only decides what happens to a part that really would lose something.

It is deliberately not the `repair` switch python's CR-033 uses here. In CR-033 section 4.4 that switch is the caller's Yes to Word's
prompt, given in advance, and decides only whether a lossy save may be written, the load reading the same either way. This package
has its own switch for three reasons:
- A caller here is accepting a loss, not a Word repair. Check 76 bears this out: Word repaired none of this content. It dropped it
  with no message, or refused the file and couldn't repair it (`76e`), so in no case measured is there a prompt for a Yes to stand for.
- The policy's switch is wider than this one question: R2 leaves `duplicate_entries: first` to fold into it, which would change what
  a load reads (CR-024 section 2.7).
- `...OnSave` is this package's form for what a save does.

So this CR builds no `repair`; if core-ts builds that switch, turning it on turns this check off too. It's a recorded difference
between the ports: python keeps `repair` (its CR-033 Q5, Jason's ruling of 2026-11-05), to be looked at again if P4 folds
`duplicate_entries` into that switch.

**A file Word refuses.** `76e` will read here under CR-026, and a read and a save leave it as it was: 2.2 copies the part, element and
all, so Word goes on refusing it. Nothing is made worse, and `part.skipped` has said what's there. For the save to be the fix, the
caller gives the part its tree back, `part.setContents(await part.getContents())`, and the part is written without the element. So 2.2
has to pass over a part given new contents, as 2.3 does.

### 2.5 Keeping instead of dropping (D4)

An attribute could be kept: recorded against its typed object on the read and written back on the marshal, which the facade's
source-binding records and CR-006's binder suggest is possible, though nothing here has tried it. The portfolio's
`benchmarking.md` has this as an open question for Jason (keep, or drop as Word drops unknown ignorable content on save). Check 76
answers the second half for Word 365: it drops the markup, ignorable or not, or refuses the file. Kept content would give the gate nothing to refuse, but it
would last only until the next Word save, so it stays dropped (D4, decided 2026-11-05; Jason: "CR-025 D4 as recommended").

### 2.6 Not here

- An element that fails its part today: CR-026.
- A single-valued child given twice in one parent: the runtime keeps the last with no callback, so the report can't see the first, and the gate can't refuse its loss. jsonix traces it to each child being its own `unmarshalProperty` call, so its `Value already set.` never meets the second. None of the 997 packages read here holds it: comparing each source with its save, the only children lost are CR-021's repairs. Measured by the objects session 2026-11-06, 13 cases, two runs each, Word 16.0.20326.20232, every file opening silently: Word keeps the later value of a repeated property (`w:jc`, `w:sz`, `w:b`), which is what this package reads, but merges the containers: `w:body` and `w:sdtContent` keep both copies' words in order, `w:txbxContent` keeps both reversed (a VML text box only, unexplained), and `w:pPr` and `w:rPr` with different properties merge. So in those five this package reads less than Word, and in the first three loses words. Not all of it is outside the schema: ISO 29500-4 allows a repeated `w:b` or `w:sz` in a `w:rPr`, though docx4j's `wml.xsd` doesn't. On docx-tool-identifier's `10-body.docx`, two `w:body` read and saved leave only the second's words, with `lastSave.lost` empty and no warning. CR-028, after 0.7.0, takes this and the next item, and may be deferred indefinitely (Jason, 2026-11-06). Since 2026-11-18 it's read as Word reads it, through the objects package's 0.9.0 (CR-028 section 12).
- `mc:AlternateContent` as the root of `word/document.xml`: Word reads the taken branch and joins two `w:document` in it, the portfolio's `text_extraction_behaviour_model.md` section 7.15. Here `Texts.of` and `Body.text` read nothing, with `mce.branches_differ` on `pkg.warnings` only, and a save keeps every word of the source, though a write through `Body` goes nowhere (CR-028 section 2.2). None of the 11,548 XML parts in the 1,045 packages read here has that root.
- `w:stylePaneFormatFilter`'s attributes in the model: objects CR-019 (D6), docx4j first, with the other gaps in section 1 left to
  its D4.
- `mc:MustUnderstand` and `mc:ProcessContent`: nothing under `src/` reads them, and neither of this CR's measurements involves them.
- A `DefaultXmlPart`, which has no model to drop anything.

### 2.7 The CHANGELOG lines

- **Changed:** a save that would lose content the read dropped is refused with `SaveLossException` (`save.content_lost`) unless
  `pkg.checkLossOnSave` is false. Previously the content was lost with nothing said. A part read but not changed is now copied byte for byte
  where it holds such content.
- **Changed:** `clone()` is refused the same way, since it goes through a save. Under `mcePreprocess: true`, a part read and not changed that holds such content is saved in its source form, its `mc:AlternateContent` kept.
- **Added:** `ContentSkippedWarning` (`part.skipped`) on the part and on `pkg.warnings`; `pkg.checkLossOnSave`,
  `pkg.lastSave.lost`; `SaveLossException`, `ContentLoss`.
- **To expect:** a changed part holding attributes the model doesn't map is refused, so a Word 2010 file's `settings.xml` with `w:stylePaneFormatFilter`'s extra attributes refuses a save once `changeTrackingMode` is set, until objects CR-019 lands. `checkLossOnSave` is the way past it.

### 2.8 Phase 1 as built (2026-11-06)

Built at Jason's "after checks 78 and 79, you can start CR-025 phase 1": `src/opc/skipped.mts` holds the warning and its three makers, `XmlPart.unmarshal` passes the three callbacks, and CR-021's pass reports what goes with all it holds. A save is unchanged, since the gate is phase 2.

Five things the build settled:

- **`parentClass` is optional.** No class meets what CR-021's pass removes, so it's absent there, as in python's `skipped_node`. Every other warning has a `message`, so this one does too.
- **A text's path ends `text()`,** which 2.1 left open.
- **`mc:Ignorable` off a root** is itself reported, where its class has no place for it, because a re-marshal loses it. That includes a chartsheet's root (`p2-chartsheet.xlsx` in docx4j's `charts/`, with its `xr:uid`, both measured lost).
- **A prefix that no longer resolves counts by its name.** `mcePreprocess` takes content out of the `mc:Choice` declaring its prefix, and such content would otherwise read `ignorable: false`.
- **A Choice taken can report what a kept load doesn't.** `cr022-checkbox-linked.xlsx` under `mcePreprocess: true` reports `a14:legacySpreadsheetColorIndex` and `mc:Ignorable` on two `a:srgbClr`, which is CR-004 section 7's binding gap, silent until now. Phase 2's gate will refuse such a part if it's changed.

`test/content-skipped.test.mjs` holds it. Three tests that pinned a whole warning list were narrowed: `br-placement.test.mjs`'s `w:t` files, as D9 said they would be, which now name what went, and two in `mce.test.mjs`, one of whose files puts a `w:txbxContent` straight in a `w:drawing`.

### 2.9 Phase 2 as built (2026-11-06)

Built at Jason's "commit then do CR-025 phase 2". `XmlPart.isUnchangedSinceRead` is 2.2's test, and `bytesRead` the bytes it holds the tree to. `Saver.settleLosses` is the gate, `SaveLossException` its refusal, and `pkg.checkLossOnSave` the way past it.

Six things the build settled:

- **The gate runs before anything is written, over the parts the save reaches.** `sink.put` writes as it goes on a directory sink, so a refusal in the middle of the walk wouldn't have held to "nothing written". So the gate walks the relationships first, which is also how `losses` can name every part at once, and how a part no longer reached can't refuse a save.
- **A part given bytes is held to those bytes.** `getContents` drops `this.bytes`, so the part keeps them for 2.2 (`parsedBytes`). `setBytes` leaves the old warnings in place until the next read, so the gate reads `skippedByRead`, which is empty for a part not unmarshalled.
- **`clone()` is refused as a save is,** since it goes through one. That's CR-016's behaviour too.
- **What can't be compared counts as changed,** so the gate decides it. A tree that won't marshal is CR-016's anyway.
- **A part `mcePreprocess` resolved, read and not changed, is saved in its source form,** `mc:AlternateContent` and all, if it holds skipped content. `cr022-checkbox-linked.xlsx`'s drawing keeps its two `a14:legacySpreadsheetColorIndex` attributes through a resolved load, where they used to go with nothing said, and `sml-extensions.test.mjs` pinned that loss. Parts with nothing skipped are resolved as before.
- **A package setting on `settings.xml` is the case to expect.** `NumberingImplicitNumId.docx` with `changeTrackingMode` set is refused for its 15 `w:stylePaneFormatFilter` attributes, which repeat `w:val`'s bits, until objects CR-019 lands. The way past is `checkLossOnSave`. It's pinned in the test.

Over all the fixtures, each with an attribute injected into its first paragraph, unmarshalled, its paragraphs read and `Texts.of` run, the part is copied byte for byte, so a read changes nothing a marshal shows. Made to answer "unchanged" always, six tests fail. Made to answer "changed" always, six more do. npm test passes 1,884 of 1,884.

### 2.10 Phase 3 as built (2026-11-06)

The records, at Jason's "commit, then CR-025 phase 3: go": CLAUDE.md's status, key mechanics, layout and tests list, `test/README.md`, and the index. This repository keeps no CHANGELOG file, so section 2.7's lines are for the 0.7.0 release's notes, which go on the GitHub release.

## 3. Tests and oracles

`test/content-skipped.test.mjs`:
- section 1's six attributes and twelve hosts, each with its warning's fields, held to the source;
- `deepCopyAsSync` and `recordPPrChange` reporting nothing (objects CR-007's rule);
- an untouched save byte for byte; a part read and not changed copied byte for byte, attributes kept;
- a part changed: refused with nothing written, the message and `losses`; with `checkLossOnSave` off written, with
  `lastSave.lost`, through `save`, `saveFlatOpc` and `saveTo`; `clone()` carrying it; a part read and not changed copied with it off too;
- an element in a `w:t` that goes with all it holds reported by CR-021's pass, the gate counting it, and one that gives its text not reported (D9);
- `NumberingImplicitNumId.docx` reporting its 15 and no other fixture reporting any, a count guard that holds on a clean checkout,
  since git-ignored built fixtures aren't on CI. Objects CR-019 takes those 15 to 0 when it lands, so this is the only test that may
  rest on that file: the fields and the gate use injected attributes.

The gate re-runs CR-016's corpus: every file saves unrefused after unmarshalling, the real file through 2.2. `test/nodenext` names
the new types. The oracle for the fields is python's `SkippedNode` output on the same files, compared once by hand.

## 4. Phases and size

| Phase | What | Size |
|---|---|---|
| 1 | 2.1: the report | ½ day |
| 2 | 2.2 and 2.3: the unchanged test, the gate, `checkLossOnSave` | 1 day |
| 3 | The records: CHANGELOG, CLAUDE.md's key mechanics, `test/README.md`, the index | ¼ day |
| 4 | Section 8, proposed: a relationships part in a wrong namespace refused | ¼ day |

No dependency on another repository. Phase 1 is additive and could ship alone.

## 5. Decisions (taken 2026-11-05, all as recommended; D7 changed 2026-11-06)

| | Question | Recommendation |
|---|---|---|
| D1 | The warning's code. `part.skipped` is python's member name, not yet a shared code. | `part.skipped`, settled with python first, as `target.misplaced` was. Agreed: python's CR-033 Q9 (`f96f463`) |
| D2 | P7 for this package: does a save refuse, or only report? | Refuse, as python's CR-033 does and CR-016 does for misplaced content. With 2.2 only a changed part can be refused. The cost is a `Changed` line: a save that worked today throws |
| D3 | Copy a part read but not changed (2.2)? python's gate had no such step. | Yes, and python took it too (its CR-033 Q8). Without it the real file's readers are refused for a style pane filter they never touched |
| D4 | Keep the content rather than drop it (2.5)? | Not now: decide after check 76. Check 76 is in and Word drops it, so: no, drop. Decided 2026-11-05 as recommended (Jason: "CR-025 D4 as recommended") |
| D5 | The `text` kind: python reports elements and attributes only. | Keep it. Only `72m`'s string is dropped in the corpus, and CR-016 already reports that, so it costs nothing and closes the gap for text elsewhere |
| D6 | An objects CR to map `w:stylePaneFormatFilter`'s attributes? It's the only real loss measured. | Yes, small, and separate from this CR. Written as objects CR-019 (2026-11-05, proposed): its route is docx4j first |
| D7 | Which release? | In 0.7.0, with CR-026 (Jason, 2026-11-06: "CR-025 D7 and CR-026 D5 both say 'after 0.7.0'; please correct to in 0.7.0"). Decided after 0.7.0 on 2026-11-05, because this changes what `save()` does. 0.7.0 holds CR-016's refusal already, so a caller meets both in one release |
| D8 | The way past the gate: this package's own `pkg.checkLossOnSave`, or python's `repair: 'word'`? | Its own (2.4), reported on `lastSave.lost`. A caller who doesn't care is accepting a loss, not a Word repair, and the policy's switch is wider than this one question |
| D9 | Raised after D1 to D8: should CR-021's pass report what it removes as `part.skipped` (2.1)? | Yes. Otherwise this CR's report and gate have a hole at `w:t`, the one place an element can go with only a count to show for it. Since CR-026's D6 its text goes too. Decided 2026-11-05 as recommended (Jason: "CR-025 D9 as recommended"). Which elements: only what goes with its content, python's reading (its CR-030 section 11), since `part.skipped` is shared. The first wording, every element but a `w:br` or a nested text element, also listed what gives its text, which would have left a file Word refuses (`76x`, `76y`) as it was and refused a changed part though no words went. Decided 2026-11-06 (Jason: "CR-025 D9's wording: take python's narrower version") |

## 6. Registry

`core-ts/CR-025`, no dependency on another repository. docx4j-python's CR-033 is its sibling; the repair policy's P7 and
P4 are the portfolio's. Done follows phase 3's commit.

## 7. Sources

- Measured with read-only probes outside the repository: the attributes through a re-marshal, the element hosts, the corpus (the
  runtime's callbacks attached in memory to the real load path), and 2.2's comparison.
- jsonix `nodejs/scripts/types/main.d.ts`: `UnmarshalCallbacks`, its CR-006 and CR-013.
- objects CR-007 (why the callbacks are per call), its `src/index.mts` `recordingOptions`.
- docx4j-python: CR-033 sections 1.2 and 4.3; `docx4j-xsdata` `parsers/skipped.py`.
- Portfolio: `repair_policy_across_ports.md` (R1, R4, P4, P7), `broken_producer_repairs_across_ports.md` section 2 row 3,
  `benchmarking.md`.
- `test/README.md` check 36; CR-016; CR-023 section 1.

## 8. Follow-up: a relationships part in a wrong namespace (proposed 2026-11-08)

Jason, 2026-11-08: "rn-06/rn-07: CR-025 follow-up". D10 to D13 decided the same day as recommended (Jason: "yes, build it as recommended"), and built (section 8.5).

### 8.1 Measured

The portfolio's `rels-namespace` round (`rn-*`, 10 files, each opened twice, the runs equal, Word 16.0.20326.20232; docx4j's probes, in its `package-wiring/`), each file read here on 2026-11-08, on CR-029's working tree over `e202c4c`:

| File | In a wrong namespace | Word | Here |
|---|---|---|---|
| `rn-00`, `rn-01` | Nothing: the controls | Silent | Reads, and a save keeps every entry |
| `rn-02`, `rn-03` | A part's root and its children | Repaired, every `Relationship` read | Refused, `PartUnmarshalException` |
| `rn-04` | The same, in no namespace | The same | The same |
| `rn-05` | Its root alone | The same | The same |
| `rn-06` | Every `Relationship`, under a right root | The same | **Loads, `pkg.warnings` empty, and a save goes from 6 entries to 3** |
| `rn-07` | One `Relationship` | The same | **Loads, `pkg.warnings` empty, and a save goes from 6 entries to 5** |
| `rn-09` | `_rels/.rels` | The same | Refused, `PartUnmarshalException` |

`rn-08`, with no relationships part at all, is an orphan's case and not this section's: Word loses the header, the style and the note there too.

In `rn-06` and `rn-07` the read is wrong as well as the save. `pkg.parts` holds 1 and 2 of the control's 3, since what the lost relationships name was never loaded.

This is a loss of this CR's kind that neither its report nor its gate sees. Each `x:Relationship` is a `part.skipped` on the relationships part, but `pkg.warnings` gathers `pkg.parts`, which holds no relationships part, and `settleLosses` visits parts and never one of these. Widening the report and the gate wouldn't mend it. Copying the relationships part unchanged would keep a relationship to a part the walk never reached, so the save would name a part it doesn't hold. The fix belongs in the read.

The corpus: 2,141 packages, 5,770 relationships parts, 21,581 relationships (this repository's `test/` and docx4j's test resources). Outside the `rn-*` probes none holds a wrong namespace. None holds a child other than `Relationship`, or an attribute other than `Id`, `Type`, `Target` and `TargetMode`.

Elsewhere:

- **The WD**, its NOTE of 7 November: the repair tier. A default refusal fits, and under a repair switch the reading is all the relationships by local name, not none and not a prefix. A wrong local name is unmeasured. WD 0.102 (`4c81f10`, REQ-207) names that switch: the reading is `repair: word`'s, beside REQ-206's first copy and the last of several main parts.
- **docx4j** (`598fe9212`, CR-075; Jason in its session: "Wrong-namespace relationships: build the fix as recommended"): refused, naming the part. Under `RepairMode.WORD` every `Relationship` is read by its local name, recorded as `package.relationships_namespace`, selector the part, `detail` how many, and a save writes the right namespace with nothing lost.
- **docx4j-python** (`6ed4b9a`, CR-031): refused, on the root or a child. Its CR-031 says a repair switch would read them all; that isn't built.

### 8.2 Proposal

The check runs at the load, ahead of unmarshalling, at the two places a relationships part is read from a store: `loadPackage` and the walk. A part is in a wrong namespace if its root's local name is `Relationships` and the root, or any child whose local name is `Relationship`, has another namespace or none.

- **By default it's refused.** `RelationshipsNamespaceException`, an `InvalidFormatException`, with `code` `package.relationships_namespace` and `partName`, the message naming the part. It replaces `PartUnmarshalException` for `rn-02` to `rn-05` and `rn-09`, and is new for `rn-06` and `rn-07`.
- **Under `repair: 'word'`, once this package has it (D11),** every `Relationship` is read by its local name, and the walk goes on as for any part. `RelationshipsNamespaceWarning` (`code`, `partName`, `count`, the relationships read, `message`) goes on `pkg.relationshipsNamespaces` and on `pkg.warnings`, after any `MultipleMainPartsWarning` and ahead of the parts' warnings. The text model raises `TextWarning.PACKAGE_RELATIONSHIPS_NAMESPACE`, selector the part, `detail` the count. A save writes the right namespace with nothing lost, so the gate has nothing to refuse.
- **Left as they are:** a root with another local name, which fails as today, and a child with another local name, a `part.skipped` on the relationships part (D12). Word is unmeasured on both. A part that isn't well formed is refused as today.

The CHANGELOG line, for the release's notes:

- Changed: a relationships part in a wrong namespace, on its root or any `Relationship`, is refused at the load, naming it (`RelationshipsNamespaceException`). One holding a `Relationship` in a wrong namespace used to load, and a save lost what it named.

### 8.3 Tests and oracles

docx4j's `rn-*` files and Word's saves copied unedited into `test/rels-namespace/` with their SHA-1s, at `598fe9212`. Each form refused, naming the part, `_rels/.rels` and flat OPC too, the controls silent, and the mutants. With the reading (D11), each read as its control: the parts, the text, the warning and its count, and a save holding every entry with every relationship in the right namespace.

### 8.4 Decisions

| | Question | Recommendation |
|---|---|---|
| D10 | Refuse by default, or read such a part without the switch? | **Decided** (Jason, 2026-11-08, as recommended). Refuse, as docx4j and python do, and as the WD's NOTE says fits: Word reads it only through a repair. A package like `rn-06` that loads today stops loading, and the corpus holds none |
| D11 | Which switch? This section first said `duplicateEntries: 'first'`, but WD 0.102 (REQ-207) puts the reading under `repair: word`, a load option this package doesn't have | **Decided** (Jason, 2026-11-08, as recommended). Build the refusal here, which is what stops the loss, and leave the reading to a CR of its own for `repair`, now CR-031 (REQ-207, REQ-208, `repaired`, `package.external_main_part` at `all`), whose D5 builds the two together. Until then such a file is refused with no way past it. Reading it under `duplicateEntries: 'first'` meanwhile would ship a spelling the WD doesn't give it, which would have to move |
| D12 | A relationships part's other `part.skipped`, a child of another local name or an unmapped attribute: report it? | **Decided** (Jason, 2026-11-08, as recommended). Report it on `pkg.warnings`, which closes the gap section 8.1 found, and leave it out of the gate. It names no part, docx4j and python ignore it, and a relationships part is always re-marshalled, so a gate would refuse every save of such a package. The corpus holds none |
| D13 | Which release? | **Decided** (Jason, 2026-11-08, as recommended). 0.7.0. It needs nothing from another repository, and it mends a silent loss of parts |

### 8.5 Built (2026-11-08)

- **The refusal (D10).** `RelationshipsPart.readRoot`, which `XmlPart` runs on the DOM before anything else, so at the two places a relationships part is read from a store and wherever else one is parsed: a root whose local name is `Relationships`, in another namespace or none, or a `Relationship` under it in one, throws `RelationshipsNamespaceException` (an `InvalidFormatException`, `code`, `partName`, `namespace`, the namespace found or `null`). A root with another local name goes to the runtime as before. The exception is on `./opc`.
- **The report (D12).** `pkg.warnings` gathers each relationships part's own warnings after the parts': what its read dropped, a child of another local name or an attribute the model doesn't map. `settleLosses` still visits parts only, so no save is refused for them.
- **Measured.** Each of `rn-02` to `rn-07` and `rn-09` refused, naming the part, by zip and by flat OPC; the controls and `rn-08` as before. Word's save of each refused file reads as its control does, so Word read every relationship after its repair. Across the corpus nothing else changes, since no other relationships part holds the shape (section 8.1).
- **Tests.** `test/relationships-namespace.test.mjs`, over `test/rels-namespace/`: the manifest; each form's refusal with its part and namespace; Word's saves against the controls; the controls and `rn-08`; flat OPC; D12's report for a document's and the package's relationships part, and the save going through; a root with another local name left to the runtime. Six mutants of the check and the report each failed a test.
- **Not here:** the reading under `repair: 'word'`, CR-031's (D11).

## 9. The copy step after objects 0.8.0 (fixed 2026-11-09)

Found while probing python's CR-033 question for Jason, the engines' views on which `repair` value opens the gate. Since the raise to objects 0.8.0 at `0b4be29`, section 2.2's copy step failed for an unknown element in route B's hosts (CR-026). `isUnchangedSinceRead` read the source a second time with no options. Without `onUnexpectedElement`, the runtime refuses an unknown element in the twenty hosts where route B skips it, `w:body`, `w:p`, `w:r`, `w:tc` and the rest, and the check counts what it can't compare as changed. So a part read and not changed that held such an element was refused on save (`save.content_lost`), where 2.2 copies it byte for byte. An attribute, and an element in section 1's twelve hosts, were unaffected, since the runtime drops those with or without the callback. So the tests passed: they inject only those two shapes. CR-030's `ui-05` and `ui-06` show the fault on real files, and its tests had recorded the refusal as the gate's work.

The second read now passes the read's six callbacks, their reports discarded, so it reads as the first read did. Unchanged, such a part is copied; changed, it's refused, as section 2.3 has it. `test/content-skipped.test.mjs` adds route B's hosts (`w:body`, `w:p`, `w:r`, `w:hyperlink`, `w:tbl`, `w:tr`, `w:tc`, `w:sdtContent`), ignorable and not: each read and not changed is copied, and changed is refused. `test/undeclared-ignorable.test.mjs` holds `ui-05` and `ui-06`'s main part to its source on an untouched save, and a changed one to the gate. Both tests fail with the fix taken out. Nothing was pushed or released with the fault.

## 10. Follow-up: what Word's own save drops is written without it, not refused (proposed 2026-11-09)

Jason, 2026-11-09: "commit, then read python's CR-033 then draft the CR-025 follow-up". D14 to D19 decided the same day as recommended ("section 10.6 decisions as recommended. please implement"), and built (section 10.7).

### 10.1 Why

This CR's gate (D2, the repair policy's P7) refuses a save of any changed part that holds an item the read skipped, unless `pkg.checkLossOnSave` is off. Section 2.3 already said the gate asks more than Word does: where Word 365 opens such a file, its own save drops the same content with no message (check 76).

python's CR-033 has since been decided (`62a9a6e`, Jason in python's session, 2026-11-09), after the question of which `repair` value opens the gate went to the three engines and the portfolio:

| | Portfolio | docx4j | core-ts |
|---|---|---|---|
| What Word's own save drops with no message | Not gated | Not gated | Under `word` |
| A foreign element not ignorable (Word won't open the file) | Gated | Gated | Gated |
| A repeat Word hasn't measured | Gated until measured | Gated until measured | Gated until measured |

Jason chose not to gate tier 1 for python (CR-033's option C), with this package's three refinements: (a) the class is per measured shape, not the `ignorable` flag; (b) a shape nobody has measured counts as lost; (c) an unmeasured repeat is gated. In python, what Word's own save also drops is written without it and listed on `last_save.dropped`, never refused. What Word's save keeps, or what has no Word reading, is refused (`save.content_lost`) unless `check_loss_on_save` is off. python took this package's switch for that, `checkLossOnSave`, and `repair` opens the gate at no value, as CR-031 D6 has it here.

So the engines now differ on tier 1. python writes a changed part holding an unmodelled ignorable extension, as Word's save does. This package refuses it, and the only way past is `checkLossOnSave = false`, which also lets through what Word keeps or won't open. This section brings the gate here into line with python's.

### 10.2 Measured (2026-11-09, `ef1adfb`)

Every `part.skipped` item across 2,385 word-processing packages (this repository's `test/` and docx4j's test resources), each loaded under `repair: 'word'` and unmarshalled: 114 packages hold 127 items, and every one is a probe (check 76, `main-part-root/`, `mc-root/`, `undeclared-ignorable/`, `repeated/nd-*`). No other document in the corpus holds one. Sorted by 10.3's table:

| Class | Items | What |
|---|---|---|
| Dropped | 74 | An unknown `w:` element's tags, read through by CR-026's pass or dropped by route B where check 76 measured Word reading past it (rounds 1 to 11) |
| Dropped | 11 | An element in a namespace Word doesn't understand, ignorable where it stands (`76a` to `76d`, `76k`, `76l`, `76m`, `76n`, `76w`, `ui-06`) |
| Dropped | 8 | Text held directly by an unknown `w:` element (WD REQ-314: absent in Word's reading) |
| Dropped | 3 | An attribute in a namespace Word doesn't understand, ignorable or not (`76h`, `76i`), and an unknown `w:` attribute (`76j`) |
| Dropped | 4 | A `w:sectPr` Word's reading takes no effect from: in an unknown root (`mr-11`), in a `w:pPr` beside a run read through (`76t50`, CR-026 D10); a `w:tab` in a `w:t` (`76z`) |
| Lost | 9 | An element in a namespace Word doesn't understand, not ignorable: Word won't open the file (`76e`, `76o` to `76s`, `76v`), and `ui-05`, whose prefix is declared only below the list |
| Lost | 4 | A run held by an unknown `w:` element in a `w:rPr`, a block `w:sdtPr`, a `w:trPr`, a `w:tcPr` or a `w:tblPr`: Word won't open the file (`76t28`, `76t46` to `76t49`) |
| Lost | 4 | A `w:document` inside a `w:document` (`nd-10` to `nd-12`): Word won't open the file (CR-028 section 1.3) |
| Lost | 10 | What an unexpected root held (REQ-320; `or-*`, `mr-22`). Moot: such a part is copied as written, `body` refuses its writes, and `setContents` clears the warnings, so no changed part holds one |

So 100 of the 127 items are tier 1 by a measured Word file, and 87 of the 114 packages hold nothing else. Under this section, once the part holding the items is changed, a save of any of those 87 writes, its items on `lastSave.dropped`, where today every one is refused. The other 27 are refused as now. Untouched, all 114 are copied as they are today. Nothing in an understood namespace that the model lacks (python's 1b) turns up here, as python found on Word's 373 saves (its CR-033 section 3.5).

### 10.3 Proposal

- **The class, on each item.** `ContentSkippedWarning` gains `onSave: 'dropped' | 'lost'` and `measured`, the Word file or statement that decides it (`'76i'`, `'REQ-314'`), absent for a lost item nobody measured. It gains `namespace` too, the item's namespace URI, which the class needs and the report lacks today. The runtime's items are classed where `skippedElement` and `skippedAttribute` make them, by kind, namespace, `UNDERSTOOD_NAMESPACES` and `ignorable`. The passes' items carry the class their pass gives them: CR-021's, CR-026's and CR-028's, each naming its Word file beside the call, as python's `breaks.skipped_node` does.

| The item | Word | Class |
|---|---|---|
| An element or attribute in a namespace outside `UNDERSTOOD_NAMESPACES`, ignorable where it stands | No message; its save drops it (`76a` to `76d`, `76h`, `76k`, `76l`, `ui-06`) | Dropped |
| An attribute in such a namespace, not ignorable | The same (`76i`) | Dropped |
| A `w:` attribute the model doesn't hold | The same (`76j`) | Dropped |
| An unknown `w:` element's tags, read through (CR-026 D7 to D11) or dropped by route B in a host check 76 measured | Word's own reading, its save the same (rounds 1 to 11; REQ-308 to REQ-313) | Dropped |
| What CR-021's pass takes from a `w:t`: an element and what it holds (`76m`, `76n`, `76u`, `76w`, `76z`) | Gone in Word's save | Dropped |
| Text held directly by an unknown `w:` element (REQ-314), or a string in a run (`72m`) | Absent in Word's reading; Word's save drops it | Dropped |
| A `w:sectPr` in an unknown root (`mr-11`) or beside a run read through in a `w:pPr` (`76t50`) | No effect in Word's reading | Dropped |
| An element in a namespace outside the understood set, not ignorable, or in no namespace | Word won't open the file (`76e`, `76o` to `76s`, `76v`, `76x`, `76y`): tier 3 | Lost |
| A run held by an unknown `w:` element in a `w:rPr`, a block `w:sdtPr`, a `w:trPr`, a `w:tcPr` or a `w:tblPr` | Word won't open the file (`76t28`, `76t46` to `76t49`) | Lost |
| An element or attribute in an understood namespace the model doesn't hold (python's 1b) | Its save keeps it | Lost |
| What an unexpected root held (REQ-320) | No reading to copy | Lost (and moot, 10.2) |
| Anything else: a known element out of place, an item under an `mc:Ignorable` below the root | Unmeasured | Lost (refinement (b)) |

- **The save.** `Saver.settleLosses` keeps its order: a part read and not changed is copied byte for byte (D3, now with every item in it), and a changed part's items are split. Dropped items are written without, each on a new `lastSave.dropped`, and never refuse. Lost items refuse the save as now (`SaveLossException`, `save.content_lost`), its `losses` and message counting only them. With `checkLossOnSave` off they're written without, each on `lastSave.lost`. A part holding both is refused for its lost items alone, and with the check off its items go to the two lists by class.
- **Unchanged:** the report itself (every item still a `part.skipped` on the part and on `pkg.warnings`), the copy step, the switch and its name, `repair` (which opens the gate at no value, CR-031 D6), and the text model.

### 10.4 Not here

- **A repeat Word hasn't measured** (refinement (c)). This package keeps the last copy of a single-valued child given twice and reports nothing (section 2.6), so the gate can't see it at all. python keeps the first and gates it as lost; docx4j keeps the last. Reporting it is CR-028's repeated containers (its D2 and D6, REQ-322), after 0.7.0. Until then this package says nothing about such a loss, at every setting.
- **python's `last_save.introduced`** (its P6 walk on every save). That is CR-016's ground here, whose save gate already refuses what the session misplaced.
- **A Word check.** Nothing is written that Word hasn't written: each dropped class is Word's own save's.

### 10.5 Tests and oracles

- One probe per row of 10.3's table, with its Word file: check 76's sources (`test/fixtures/check76/`'s build and docx4j's `unknown-elements/` copy), `ui-05` and `ui-06`, `mr-11` and `nd-*`. Dropped: an edited save writes, `lastSave.dropped` names each item, and the save reloads with nothing skipped; where Word's save exists (`test/check76/`), the two read the same. Lost: refused, the message counting only those; with the check off, written, `lastSave.lost` naming them.
- A part holding both classes, at each setting of the check.
- `content-skipped.test.mjs`'s gate tests, which inject an ignorable `ext:opaque` and so become dropped, held to the new rule, and a not-ignorable one beside them kept refused. The route-B hosts test (section 9) the same, ignorable and not.
- Every field of the class on every item the corpus scan meets (10.2), held to a table, so that a pass that forgets its class fails.
- The copy step unchanged: a part read and not changed is copied byte for byte, whatever its items' classes.

### 10.6 Decisions

| | Question | Recommendation |
|---|---|---|
| D14 | Write a changed part without what Word's own save drops, listed and never refused? It reverses D2 for tier 1 | **Decided** 2026-11-09 as recommended (Jason: "section 10.6 decisions as recommended"). Yes, as python's CR-033 now does at Jason's word, and as the portfolio and docx4j recommended. Word's save makes the same drop with no prompt, so refusing it refuses a save Word makes without asking, and the only way past, `checkLossOnSave`, also lets through what Word keeps |
| D15 | A class per measured shape, with an unmeasured one lost? | **Decided** 2026-11-09 as recommended (Jason: "section 10.6 decisions as recommended"). Yes: this package's own refinements, which python took (its Q12). A new measurement then moves one row |
| D16 | The fields: `onSave`, `measured` and `namespace` on each `part.skipped`? | **Decided** 2026-11-09 as recommended (Jason: "section 10.6 decisions as recommended"). Yes, on the item, so a caller reading `pkg.warnings` sees what a save would do with each before saving. The code and the other fields don't change |
| D17 | The record's name? | **Decided** 2026-11-09 as recommended (Jason: "section 10.6 decisions as recommended"). `lastSave.dropped`, python's, beside `lastSave.lost` |
| D18 | Which release? | **Decided** 2026-11-09 as recommended (Jason: "section 10.6 decisions as recommended"). 0.7.0. The gate first ships in 0.7.0, and shipping it stricter than the design both engines now hold means a later release turning refused saves into written ones. That's no break, but the engines would disagree in between. About half a day |
| D19 | The portfolio's P7? | **Decided** 2026-11-09 as recommended (Jason: "section 10.6 decisions as recommended"). Ask the portfolio to record the amendment for this package as for python: the gate covers what Word's save keeps or has no reading for, not what it drops |

### 10.7 As built (2026-11-09)

Jason, 2026-11-09: "section 10.6 decisions as recommended. please implement". On `ef1adfb`.

- **The class (D15, D16).** `ContentSkippedWarning` has `namespace`, `onSave` and `measured` (`src/opc/skipped.mts`). `skippedElement`, `skippedAttribute` and `skippedText` class each item by its shape, as the table in 10.3 has it, with the Word file named in the code beside each rule: an element by its namespace, the understood set, `ignorable`, and for an unknown `w:` element its host and whether it holds a run; an attribute by its namespace; text by what holds it. A pass that knows better gives the class itself, through `skippedElement`'s fourth argument. CR-026's read-through pass gives its tags `dropped` (`REQ-308`), a run it moves to a paragraph's head `76t27` and the `w:sectPr` beside it `76t50`. CR-028's unknown root gives what stands beside a held `w:body` `UNMEASURED`. So an unknown `w:` element the pass leaves whole in a content host, a shape Word refuses (`76t53` to `76t59`) or nobody measured, is lost.
- **One departure from 10.3.** The table read as if an unknown `w:` element in a content host were dropped wherever it stands. The build found that `76t53`, `76t54`, `76t55`, `76t57` and `76t59`, which Word refuses, hold such an element, left whole by the pass because Word refuses the shape. So the class of one in a content host comes from the pass, which reads through only what Word reads through, and not from its host.
- **The hosts** the pass reads through moved to `src/opc/repair/hosts.mts`, so that the report can name them without importing the pass, which imports the report.
- **The save (D14, D17).** `Saver.settleLosses`: a changed part's dropped items go to `lastSave.dropped` and never refuse. Its lost items refuse as before, `losses` counting those alone, or under `checkLossOnSave` off go to `lastSave.lost`. `SaveLossException`'s message says it counts what Word's own save keeps or isn't measured on (`onSave lost`).
- **An ignorable element in a host check 76 didn't measure** is dropped, `measured: 'mc:Ignorable'`: Word ignores ignorable content it doesn't understand wherever it stands (ISO/IEC 29500-3), and python's row is the same. A not-ignorable one there is lost with no file.
- **Measured.** Every check 76 file Word opened with no message holds no lost item, but `76t71`, where Word keeps words this package drops (CR-026's known difference). Every one Word refused that holds an item holds a lost one. Across the corpus, 115 packages hold skipped content. An edit and a save of each: 73 go from refused to written, their items on `lastSave.dropped`; 24 are refused as before; 13 have no body to edit (REQ-320's roots); 5 hold the item in a part the edit doesn't touch, which is copied, as before. Untouched, every one is copied as before.
- **Tests.** `test/save-classes.test.mjs`: check 76's 98 files held to Word's verdicts, the refusals listed held to the bridge's own results for rounds 6 to 11, each row of 10.3's table in memory with its `measured`, text in an unknown element, a nested `w:document`, a part holding both classes at each setting of the check, and the copy. The gate's tests in `content-skipped.test.mjs`, `unknown-elements.test.mjs`, `main-part-root.test.mjs` and `undeclared-ignorable.test.mjs` hold the new rule: an ignorable element or one read through written and listed, a not-ignorable one refused.
- **Mutants.** Fifteen, each failing a test: the save's dropped list left empty, every item treated as lost, an ignorable foreign element not dropped, a `w:` attribute or a not-ignorable foreign one lost, a run in a property host not refused, an unknown `w:` element left whole in a content host dropped, text in one lost, a nested `w:document` dropped, `mr-11`'s `w:sectPr` lost, an understood namespace's item not lost, a property in a `w:pPr` lost, and each of the read-through pass's three classes lost. Two first written didn't build under TypeScript's narrowing and were rewritten.

`npm run typecheck` passes, and `npm test` passes 1,971 of 1,971 on Node 18, 20 and 22; the 1,224 saves compared with the raise's build are the same byte for byte.

## 11. A protection element's ISO password is lost, not dropped (fixed 2026-12-29)

Found 2026-12-29, when docx4j's CR-088 part 1 (`6ba991b67`) bound ISO's password attributes there. Jason: "yes, push, then make the password fix".

### 11.1 The fault

Section 10 classed every `w:` attribute the model doesn't hold as `dropped`, by `76j`. That file's attribute is one Word doesn't know, `w:madeUp`. ISO/IEC 29500 has `w:` attributes that Word does know and the model lacks, which section 1 had listed, and the class took them in with the rest.

The four on `w:documentProtection` and `w:writeProtection` matter: `w:algorithmName`, `w:hashValue`, `w:saltValue` and `w:spinCount`. Once the settings part was changed, which switching change tracking on does (`w:trackRevisions`), a save wrote the restriction without its password and refused nothing. The four were only listed on `lastSave.dropped`, which says Word's own save drops them too. Released in 0.7.0, 0.8.0 and 0.9.0. An untouched settings part, or one read and not changed, was always copied with its password.

### 11.2 What Word does

- **It reads them.** Word 365 opened four files docx4j had read and saved, three with a password in ISO's form (two on `w:documentProtection`, one on `w:writeProtection`), and took the password in each (docx4j CR-088 D4, measured by Jason, 2026-12-29).
- **It writes them.** Of the 132 documents in the portfolio's count with this form, 111 name Word 16 as their producer (docx4j CR-088's phase 0 findings, section 1).
- **Not settled:** what a save of such a file keeps. In docx4j's Word round `cr088-w1` (2026-12-29), a script's save of a protected file came back with `w:enforcement="0"` and no password, in ISO's form (p01) and with both forms there (p02). docx4j's findings leave open whether Word or the round's save step lifted the protection. It isn't Word dropping an attribute it doesn't know, since the older form went as well, so it's no ground for `76j`'s class.

### 11.3 The fix

`attributeClass` (`src/opc/skipped.mts`) is given the attribute's owner and local name. The four, on those two elements, are `lost`, `measured: 'docx4j CR-088 D4'`. So a save of a changed settings part holding them is refused (`SaveLossException`, `save.content_lost`), unless `pkg.checkLossOnSave` is off, when they're on `lastSave.lost`. Any other `w:` attribute the model lacks is `dropped` as before, on those elements too.

What a caller meets: a document protected in this form can be edited and saved as before, and refuses a save only where the settings part changed too. The portfolio counted the form in 132 of 3,242,806 documents, against 49,906 with the older `w:hash` form, which the model holds and which round trips. None of the 132 has both (its scan of 2026-12-29), so for each the hash refused here is the only one the file has.

### 11.4 The other ISO attributes

| Attribute | Documents (of 3,242,806) | Class | Why |
|---|---|---|---|
| `w:cnfStyle`'s twelve | 41,958 | `dropped`, as before | Word writes them beside a `w:val` with the same bits, which the model keeps. To class them lost would refuse the save after any edit to such a document's body |
| `w:cnfStyle`'s twelve with no `w:val` | 178 | `dropped`, as before | The element is written empty. Nothing Word draws goes with it: Word draws a table by position whatever its `w:cnfStyle` says, and its save writes both forms afresh (`cr088-w1`'s p03, p04 and p09) |
| `w:numFmt w:format` | 1,131 (2,111 levels) | `lost`, since section 12 | Word writes it inside a `w:lvl`'s `mc:AlternateContent`. At the default load that element is skipped whole and was already `lost`, so a changed numbering part is refused. Under `mcePreprocess: true`, or bare in the `w:lvl`, only `w:format` is skipped |
| `w:tc w:id` | 0 | `dropped`, as before | |

A reading fault beside the second: the read leaves such a `w:cnfStyle` empty, and `TableStyleConditions.resolve` took an empty one as a cache saying "no conditions", so the first cell of a table lost its first-row and first-column formats where Word draws them. Fixed the same day (CR-007 section 9).

The cure for all of them is the binding: docx4j CR-088's schema, regenerated in the objects package and raised to here. Then nothing is skipped, and the class has nothing to act on.

### 11.5 Tests

`test/save-classes.test.mjs`: the four on each element `lost`; an attribute Word doesn't know there, and the same names on a `w:p`, `dropped`; the older form skipping nothing; `w:cnfStyle` unchanged; a body edit saving with the settings part byte for byte; tracking switched on refused, naming the settings part and four items, and written without them with the check off. Six mutants of the rule each failed one. The tests assert that the model lacks the four, so the raise that binds them fails here and says so.

`npm run typecheck` passes, and the full suite passes 2,414 of 2,414 (Node 24, 2026-12-29).

## 12. A custom number format is lost, not dropped (fixed 2026-12-29)

Section 11.4 left this one for Jason, who said yes the same day. docx4j's CR-088 part 3 (`6ccfaaa53`) binds it there.

**The fault.** A list numbered `001, 002, 003, ...` or in Greek numerals has `w:numFmt w:val="custom"` with the format in `w:format`. The model has neither. At the default load Word's `mc:AlternateContent` around it is skipped whole and is lost, so a changed numbering part was refused already. Where the `w:numFmt` itself was read, under `mcePreprocess: true` or where a producer wrote it bare, the save went through: `<w:numFmt/>`, with no `w:val`, which the schema doesn't allow, and only `w:format` on `lastSave.dropped`.

**What Word does.** It numbers by the formats it knows and its save writes them back (docx4j's CR-088 phase 0 findings, section 3: p05, and round `cr088-w2` for the alphabets). A format it doesn't know it numbers as decimal, and saves as `decimal`.

**The fix.** `w:format` on a `w:numFmt` is `lost`, `measured: 'docx4j CR-088 p05'`, whatever its value: the formats Word doesn't know aren't told apart, since the class goes by shape (D15). The save of a changed part holding one is refused unless `pkg.checkLossOnSave` is off. A body edit copies the numbering part as before.

**A gap left.** `custom` with no `w:format`, `bahtText` and `dollarText` skip nothing: the value is one the model's type refuses (`value.kept.invalid`), and the gate doesn't weigh those. An edited save still writes `<w:numFmt/>`, where Word writes `decimal`. The portfolio's count has one document with the first and none with the others. A test asserts it as a known gap.

The labels are still decimal (`1.` where Word draws `001.`). They, and the save of an edited part, need the binding, as section 11.4 has it.

**Tests** (`test/save-classes.test.mjs`): Word's form by both loads and the bare form by both, each classed, its numbering part copied through a body edit, refused once changed, and written without with the check off; the same name on a `w:p`, `dropped`; the gap. Two mutants of the rule each failed one.

`npm run typecheck` passes, and the full suite passes 2,418 of 2,418 (Node 24, 2026-12-29).

## 13. Objects 0.11.0 binds them: kept, not refused (2026-12-29)

Jason: "proceed in the order suggested", the raise being the third step. Objects 0.11.0 (its CR-027) is regenerated from docx4j's CR-088, so the model now holds what sections 11 and 12 classed as lost, and section 11.4's others:

| | Before | On 0.11.0 |
|---|---|---|
| A protection element's `w:algorithmName`, `w:hashValue`, `w:saltValue`, `w:spinCount` | A changed settings part refused | Kept through the change |
| `w:numFmt w:val="custom"` with its `w:format`, bare or in Word's `mc:AlternateContent` in a `w:lvl` | A changed numbering part refused | Kept, the `mc:AlternateContent` with both branches, `w14` declared for its `Requires`; under `mcePreprocess: true` the Choice's |
| `custom` with no `w:format`, `bahtText`, `dollarText` | Written back as `<w:numFmt/>`, and nothing refused | Kept |
| `w:cnfStyle`'s twelve | Dropped, and listed on `lastSave.dropped` | Kept, and read (CR-007 section 9.1) |

So the two rules in `attributeClass` could no longer fire, and are gone: an unknown `w:` attribute is `76j`'s, dropped, with no exception. The four tests that asserted the loss were turned round, and hold each to the round trip through a change to its own part.

Checked before the release over this repository's documents: 31 of 38,562 parts are written differently than on 0.10.0, 28 for `w:cnfStyle` and 3 for `w:numFmt`, each now as its source has it.

A custom format is still numbered in decimal here. That is the numbering port, CR-001 section 29.

## 14. Attribute values the read couldn't read (2026-12-30, CR-035 D5)

The gate now covers `value.refused` too, where Word wasn't measured to refuse the document for the value: `onSave: 'lost'` on
the warning, a `values` loss on `SaveLossException`, and `pkg.lastSave.lostValues` with `checkLossOnSave` off. It is D15's rule,
that a shape nobody measured is lost, applied to an attribute's value. CR-035 section 6.2 has the list and the checks.

## 15. A tree from `readContents()`, changed and given back (2027-01-02)

Asked for by the editor's session; Jason: "yes to both", to making it for 0.10.0.

**The gap.** `setContents` forgets what the part's read dropped, since new contents are the caller's own (section 2.3). But an editor reads a part privately, `readContents()`, so that a part nobody
changes is copied as it was, changes that tree, and gives it back with `setContents`. The tree lacks what the read dropped, as the part's own would, and nothing said so. Of 3,389 edited saves of its sample files, 32 lost
content with `lastSave.lost` empty. This package did it too: `NumberingDefinitionsPart.makeLive()`, which every change to a list goes through, gives the part its private tree the same way.

**The rule.** A part remembers each private tree it gives out, with what that read dropped and the bytes it came from (a `WeakMap`, so a tree nobody holds is forgotten). Given back, the tree is the part's source, changed:

| Given to `setContents` | What a save does |
|---|---|
| A tree this part gave out by `readContents()` or `readTypedElement()`, changed | As for the part's own contents changed: refused for what Word keeps (`SaveLossException`), and the rest listed on `lastSave.dropped` |
| The same, not changed | The source's bytes copied (section 2.2) |
| The tree `getContents()` gave, a copy of any tree, a tree of the caller's own | As before: never refused. This is how a file is mended (section 2.4) |

It holds each time the tree is given back, since an editor does so at every save. Once a part holds a tree that came from `readContents()`, `getContents()` gives that tree, so mending such a part takes a copy of it, or `checkLossOnSave` off.

Two reads of one part at once now keep their own lists: each read's warnings were gathered on the part, where the later read's replaced the earlier's. A private read that ends after the part was
given contents leaves their list alone.

**A caller holding the part's own contents** (`getContents()`) has nothing to give back: changes to them are saved, and held to the rule, as they are. Giving them back says the loss is accepted. The editor did so in a shared room, for another person's change to a style or a list, and was told.

**What a caller sees.** A save that lost content without a word can now throw. That is the same refusal a change made through the content API has had since 0.7.0, with the same way out.

**Deleting what holds the unread content doesn't lift the refusal.** The rule goes by what the read dropped, and the tree doesn't say where that was, so a save is refused for content whose paragraph has gone since. Undoing the edit does lift it. The editor's session found both; it has been so since 0.7.0.

**The editor's run** over this change and section 16's, 2027-01-02, one edit in the body of each of 3,405 sample documents: 31 refused, all test files, each saving with `checkLossOnSave` off and naming its items; section 16's document saved; no loss unreported; none newly failing for another reason.
With headers, footers and notes edited too, two more test files, rightly.

Tests: `content-skipped.test.mjs`, eight.

## 16. ONLYOFFICE's `pic:nvPr` is dropped, not lost (2027-01-02)

Found by the editor's session while section 15 was being decided; Jason: "yes to both", to a Word check and then the change for 0.10.0.

**The fault.** ONLYOFFICE and its Russian edition, R7-Office, write a `pic:nvPr` in a picture's `pic:nvPicPr`, after `pic:cNvPicPr`. The schema has no such element there (it is PresentationML's `p:nvPr`, by its look), and the model no place for it. `pic` is a namespace Word understands, so
section 10's rule called it lost, and every save of such a document after an edit has been refused since the check came in, in 0.7.0 (tried on 0.9.0). The portfolio counted it over its 3,242,806 documents the same day: at most 548 have one, all from those two programs, 304 of ONLYOFFICE's 353 documents with a picture among them. In 483 it's
empty. In 65 it holds something, and in 64 of those only the attributes `isPhoto` and `userDrawn`.

**Word 365** (the round `core-ts-nvpr`, 2 January 2027, build 20326.20440, six documents twice each) opens it with no prompt, and its save drops it and keeps the picture: empty, with those attributes on or off, with an `a:extLst` in it, and in an `mc:Choice` as ONLYOFFICE writes it.

**The rule.** A `pic:nvPr` in a `pic:nvPicPr` is `dropped`, `measured: 'nvpr-v1'`, with whatever it holds, as an element Word doesn't know goes whole. A save writes the part without it and lists it on `lastSave.dropped`. Anywhere else it's lost, as before.

What the one document whose element holds something else has in it wasn't looked at.

Tests: `save-classes.test.mjs`, over `test/picture-nvpr/` (the six documents, Word's saves, a SHA-1 manifest). docx4j's `OpenDoPE boolean semantics.docx`, where it was found, saves after an edit.
