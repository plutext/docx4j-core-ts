# docx4j's readings of the suite's faces (CR-036 phase 3)

`docx4j-faces.json` is what docx4j's `InspectFace` reads of each TrueType face the suite holds, and what docx4j's
inspection finds of the faces `extraction-probe-inspect.docx` embeds. `test/java`'s `FaceHarness` wrote it, against the
docx4j release the pom resolves (17.3.6, `4afcf4be8`, Maven Central's jar, `jar` in the file), whose `InspectFace` is the
same as at 9296d18b0, the reference of CR-036 section 2.6. Regenerate by hand, as test/java/README.md says, never by editing.

- `faces`: the suite's 11 probe faces (`text-extraction/suite/support/inspect-fonts/*.ttf`, as they are) and the fixture's
  10 embedded faces (`/word/fonts/font<n>.odttf`, de-obfuscated by their `w:fontKey` as docx4j's walk does). For each:
  `unitsPerEm`, the glyph count, `held()`, whether one byte less than that allowance throws `OverBudget`, every code
  point mapped and its glyph, each glyph's code points in the map's order, the outlines (one character a glyph), the
  advances, the `post` names and `named()` of each, the `GSUB` features its DFLT and latn scripts name, and each glyph's
  substitutions under each feature alone and under all of them together; or `refused`, `NotTrueType` or `unreadable`.
- `inspection`: docx4j's font findings of the fixture, in its order (kind, location, excerpt, subject and summary), and its
  skipped entries.
- `named`: `InspectFace.named()` of 50 glyph names, the lists' and their edges.

`inspect-faces.test.mjs` holds this package's `InspectFace`, `named()` and font findings to it, field by field.

The faces themselves are the suite's, not copied here: docx4j's probes, Liberation Sans 2.1.5 cut down and altered by
`make_fonts.py` (SIL Open Font License 1.1, `OFL.txt`), as `support/inspect-fonts/README.md` says.
