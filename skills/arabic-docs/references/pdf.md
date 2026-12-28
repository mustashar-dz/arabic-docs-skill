# PDF from HTML (Chrome)

## Base

```html
<html lang="ar" dir="rtl">
```

Wait for the fonts before printing: `await document.fonts.ready`.

Use logical CSS (`margin-inline-start`, `text-align: start`), so nothing has to be mirrored by hand.

## Numbers and Latin inside Arabic

The browser follows the Unicode algorithm, and some fragments still come out in an order the reader does not expect:

| Written | Problem |
|---|---|
| `بنمو 46%` | The percent sign moves to the left of the number |
| `2024-2026` or `1–2` | The range reads backwards |
| `0550 12 34 56` | The groups swap places |
| `02 / 12` | The two numbers swap places |

Wrap the **whole** fragment in one isolate: `<bdi dir="ltr">46%</bdi>`. Two neighbouring isolates can still swap. `scripts/arabic_html.py` does this for text nodes, and leaves tags, scripts and code alone.

`unicode-bidi: plaintext` does not solve these cases.

## Printing traps

- Blurred shadows and blend modes may print as grey boxes in some viewers, macOS Preview among them. Use flat colours in documents.
- Give each page a fixed size with `break-after: page`, and set `flex-shrink: 0` on children, so that overflow shows instead of being squashed.
- `text-wrap: balance` on headings and `pretty` on paragraphs remove most single last words.

Open the PDF and look at every page that holds numbers.
