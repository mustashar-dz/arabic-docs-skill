# PowerPoint (.pptx)

## What each level needs

| Level | XML |
|---|---|
| Paragraph | `<a:pPr algn="r" rtl="1">` |
| Run, language | `<a:rPr lang="ar-SA">` for Arabic, `lang="en-US"` for Latin |
| Run, font | both `<a:latin typeface="Cairo"/>` and `<a:cs typeface="Cairo"/>` |
| Table | `<a:tblPr rtl="1">` |

Unlike Word, `algn="r"` really is the right side.

python-pptx's `font.name` writes only `a:latin`. Without `a:cs`, Arabic falls back to another font with no warning.

## Mixed text

In an RTL paragraph, split Latin words with their digits into `en-US` runs and leave the rest in `ar-SA` runs. Brackets stay with the Arabic.

A line that must read from left to right, such as a formula or an English quote, is a paragraph with `rtl="0"` and one single run.

Avoid breaking a Latin term across two lines. PowerPoint then scatters its brackets. Give it its own paragraph, or shorten the line.

## Line spacing

Some Arabic fonts have a tall natural line. Cairo's is about 1.87 times its size. Set the spacing in points (`Pt(size * 1.3)`), not as a multiple, so boxes hold what you measured.

## Fonts on another computer

PowerPoint does not embed the font by default. Tell the user which font the deck needs, or deliver a PDF next to it.
