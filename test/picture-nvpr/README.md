# picture-nvpr

Word round core-ts-nvpr, 2 January 2027 (CR-025 section 16). ONLYOFFICE and its Russian edition, R7-Office, write a `pic:nvPr` in a picture's `pic:nvPicPr`, after `pic:cNvPicPr`. The schema has no such element there. Word 365 opens each form
with no prompt, and its save drops the element and keeps the picture.

| File | The `pic:nvPr` |
|---|---|
| `v0-control` | none |
| `v1-empty` | empty |
| `v2-on` | with `isPhoto="1" userDrawn="1"` |
| `v3-off` | with `isPhoto="0" userDrawn="0"` |
| `v4-child` | holding an `a:extLst` |
| `v5-in-choice` | empty, the drawing in an `mc:Choice` with a Fallback, as ONLYOFFICE has it |

Each `-word365.docx` is Word's save. Don't edit any of them: `manifest.json` holds each one's SHA-1.
