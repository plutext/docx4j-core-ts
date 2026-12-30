# Equations as LaTeX (CR-012 phase 5b)

`cases.tsv` is docx4j's answer for 250 equations, a line each: the LaTeX the equation was read from (none for one written as Office math
here), its `m:oMath`, and docx4j's `OmmlToLatex` for it, `!` where docx4j refuses it. The first 114 are the strings of docx4j-markdown's
four `MarkdownMath...Test`, read by its `LatexToOmml`; the other 136 are written here, one or more for each branch of the converter.

Made by `LatexCases.java` from `cases.in.tsv`, against docx4j `4f78b9c15` (docx4j-core and docx4j-markdown on the class path):

    java -Dfile.encoding=UTF-8 -cp <classes> LatexCases cases.in.tsv cases.tsv

`omml-to-latex.test.mjs` reads it.
