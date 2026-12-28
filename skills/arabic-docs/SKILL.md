---
name: arabic-docs
description: Create, fix or check Arabic (RTL) Word, PowerPoint and PDF files so that direction, alignment, fonts, numbers, percentages and brackets come out right. Use it whenever a .docx, .pptx or PDF contains Arabic, Persian or Urdu text, when mixed Arabic and Latin text looks scrambled, when a percent sign or bracket jumps to the wrong side, when Arabic falls back to the wrong font, when boxes appear in Word, or when an Arabic document must be checked before delivery.
---

# Arabic documents

Arabic breaks in Office files for a few precise reasons. Text that looks right in code or in a browser can still be wrong in Word. Set direction in the file itself, then check the file, then look at it.

## Choose the path

| Output | Read | Use |
|---|---|---|
| Word `.docx` | `references/word.md` | `scripts/arabic_docx.py` |
| PowerPoint `.pptx` | `references/powerpoint.md` | `scripts/arabic_pptx.py` |
| PDF made from HTML | `references/pdf.md` | `scripts/arabic_html.py` |
| Any existing `.docx` or `.pptx` | | `scripts/check_arabic.py` |

The scripts need `python-docx` for Word and `python-pptx` for PowerPoint. The checker and the HTML helper use the standard library; pass `--font` to the checker and it also needs `fonttools`.

## Steps

1. **Choose a font that has Arabic.** Cairo, Tajawal, Amiri, Noto Naskh Arabic and IBM Plex Sans Arabic are free. If the reader may not have it installed, say so, or export a PDF as well.
2. **Build with the helpers**, or apply the same settings by hand from the reference file.
3. **Run the checker.** Fix every error. Read each warning and decide.
   ```bash
   python scripts/check_arabic.py report.docx --font Cairo-Regular.ttf
   ```
4. **Look at the result.** Open the file in the real application, or export it to PDF and view the pages. A check on the XML cannot see a bad line break.
5. **Look closely at** percentages, ranges such as 2024-2026, phone numbers, brackets next to Latin text, and the first and last word of each heading.

## Rules that prevent most errors

- Direction belongs to the paragraph **and** to each run, table and section. Setting one is not enough.
- In Word, `right` alignment in an RTL paragraph displays on the **left**. Use `start` or `left`, or leave alignment out.
- Arabic uses the *complex script* font slot. A font set only for Latin leaves Arabic in the default font.
- Bold and size have separate complex script settings in Word: `w:bCs` and `w:szCs`.
- Never put invisible direction marks (U+2066 to U+2069, U+200E, U+200F) in Office files. Many Arabic fonts lack them, and Word may draw a box. Split the text into runs instead. In HTML, isolation is the right tool.
- Keep brackets in the Arabic run. Keep Latin words and their digits together in one Latin run.
- Do not reshape or reverse Arabic text (`arabic_reshaper`, `python-bidi`) before writing it to a file. Office and browsers shape it themselves. Reversed text looks right once and can never be searched or edited.
- Keep one digit style in the document. Ask which one if the user has not shown a preference.

## Fixing an existing file

Work on a copy. Run the checker first, repair with `fix_document()` or `fix_presentation()`, and run the checker again. Tell the user what changed. Do not alter wording, and do not turn a genuinely left-to-right paragraph, such as code or an English abstract, into RTL: the helpers decide by the first strong letter of each paragraph.
