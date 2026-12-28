# arabic-docs

[![test](https://github.com/mustashar-dz/arabic-docs-skill/actions/workflows/test.yml/badge.svg)](https://github.com/mustashar-dz/arabic-docs-skill/actions/workflows/test.yml)

A Claude skill that gets Arabic right in Word, PowerPoint and PDF files: direction, alignment, fonts, numbers and brackets.

![The same page in Word and PowerPoint, before and after](examples/before-after.png)

Both files hold the same text. The pages were exported from Word and PowerPoint for Mac. The "before" files are what `python-docx` and `python-pptx` write by default.

## Install

In Claude Code:

```
/plugin install arabic-docs --marketplace mustashar-dz/arabic-docs-skill
```

Then ask for the document as usual: "Write the quarterly report in Arabic as a Word file."

For another agent, copy the folder `skills/arabic-docs`.

## What it handles

- Direction on every level: section, table, paragraph and run
- The Arabic font slot, with its own size and bold settings
- Percentages, ranges, phone numbers and Latin names inside Arabic sentences
- Brackets and full stops that jump to the wrong side
- Invisible direction marks that Word can show as boxes
- "Reshaped" Arabic that cannot be searched or edited

## Use the scripts without Claude

```bash
pip install -r requirements.txt
cd skills/arabic-docs/scripts

python check_arabic.py report.docx            # list the problems, change nothing
python arabic_docx.py in.docx out.docx --font Cairo
python arabic_pptx.py in.pptx out.pptx --font Cairo
python arabic_html.py page.html page-rtl.html # isolate numbers before printing to PDF
```

The checker returns exit code 1 when it finds an error, so it can run in CI. `--json` gives the same list as data.

## Limits

- The direction of a paragraph comes from its first strong letter. An Arabic sentence that starts with a Latin word is treated as left-to-right; set it by hand.
- Charts, SmartArt and equations are not changed.
- Word text boxes are checked but not repaired.
- Fonts are named in the file, not embedded. The reader needs the font, or a PDF.
- Look at the final pages. No script sees a bad line break.

<div dir="rtl">

## بالعربية

مهارة لـ Claude تضبط العربية في ملفات Word وPowerPoint وPDF: الاتجاه والمحاذاة والخط والأرقام والأقواس. تعمل الأدوات أيضًا دون Claude: فاحص يعرض المشكلات دون تعديل الملف، وأدوات تصلحها في نسخة جديدة.

</div>

## License

MIT. Made by [Mustashar](https://mustashar.org), Algiers.
