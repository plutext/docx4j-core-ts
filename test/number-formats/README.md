# Word's labels in the number formats of other scripts (CR-001 section 32)

The Word round `core-ts-number-formats` (2027-01-01, Word 365 build 20326.20440): eight documents made for it, no text in them but
format names and numbers, each copied unedited with Word's text save of it (`*-word365.txt`). Each was run twice with the same text, and
Word opened each with no prompt.

| Files | Formats | Counts |
|---|---|---|
| `nf1-counting-a`, `nf2-counting-b` | the 14 that count in words or digits | 0 to 230, 299 to 301, 398 to 411, and threes to 32766 |
| `nf3-letters-a` to `nf6-letters-d` | the 16 alphabets, cycles and enclosed characters | 0 to 420, threes at each 30 to 1862, and threes to 32766 |
| `nf7-control` | six written here before the round: `decimal`, `lowerLetter`, `japaneseCounting`, `chineseCounting`, `hebrew1`, `thaiLetters` | 0 to 130, and threes to 32766 |
| `nf8-sample` | the 30, printed | 12 each; the PDF has the same characters |

Each label is in square brackets, so that a space in one shows. `SHA1SUMS` says what each file is. `number-formats.test.mjs` reads them.
