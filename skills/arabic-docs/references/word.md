# Word (.docx)

## What each level needs

| Level | XML | Effect |
|---|---|---|
| Section | `<w:bidi/>` in `w:sectPr` | Page furniture and columns run from the right |
| Table | `<w:bidiVisual/>` in `w:tblPr` | First column on the right |
| Paragraph | `<w:bidi/>` in `w:pPr` | Base direction, bullets, indents |
| Run, Arabic | `<w:rtl/>` in `w:rPr` | Shapes and orders the run as Arabic |
| Run, font | `w:cs="Cairo"` in `w:rFonts` | Font used for Arabic letters |
| Run, size and bold | `<w:szCs/>`, `<w:bCs/>` | Size and weight used for Arabic letters |
| Run, language | `<w:lang w:bidi="ar-SA"/>` | Spelling and digits |

Element order inside `w:pPr`, `w:rPr` and `w:tblPr` is fixed by the schema. Word can refuse a file with the right elements in the wrong order. The helpers insert them in order.

## Alignment

`w:jc` is relative to direction in RTL paragraphs. `right` means the end of the line, so the text shows on the left. For ordinary Arabic text, remove `w:jc` or use `left`.

With python-docx, `WD_ALIGN_PARAGRAPH.RIGHT` is therefore the common mistake. `CENTER` and `JUSTIFY` behave as expected.

## Numbers and Latin words

Word orders the text by runs. Put the Arabic in runs with `w:rtl`, and the Latin words with their digits (`ISO 9001:2015`) in runs without it. Leave a space with the Arabic run, or it moves to the wrong side of the number.

A run without `w:rtl` also keeps its digits Latin. With `w:rtl`, Word may show Arabic-Indic digits, depending on the reader's settings.

## Before delivery

- Set the title and the author in the file properties. python-docx leaves its own name there.
- Do not add `w:updateFields` to `settings.xml`: Word then asks the reader a question at each opening.
- Table rows: `w:cantSplit`. Header row: `w:tblHeader`.
