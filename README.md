# Maktab (مكتب)

A free, open-source Office-style suite that runs entirely in your browser: **Writer**, **Sheets** and **Slides**. Arabic and right-to-left text are first-class. Your files never leave your device.

**Live demo:** https://eyad-tools.github.io/maktab/

## What it does

| App | Edit | Open | Save |
|---|---|---|---|
| Writer (Word-like) | bold, italic, underline, headings, lists, colours, alignment, tables, images, RTL/LTR per paragraph | .docx, .html, .txt | .docx, .html, print to PDF |
| Sheets (Excel-like) | grid, cell styling (bold, italic, text and fill colour, alignment, borders, number formats; select a range with shift+click), charts (bar, line, pie; PNG export), formulas (`+ - * / ^`, `SUM AVERAGE MIN MAX COUNT IF ROUND ABS CONCAT`, ranges), RTL sheet | .xlsx, .xls, .csv, .ods | .xlsx (with formulas), .csv |
| Slides (PowerPoint-like) | title and bullet text, shapes (rectangle, ellipse, arrow, text box; drag, resize, fill), background and text colour, image, RTL, reorder, present mode | .pptx (text and basic shapes) | .pptx, shapes included |

Interface language: English or Arabic.

## Honest limits

This is a lightweight editor, not a clone of Microsoft Office. Cell styles are not written into .xlsx files yet (the free SheetJS edition cannot), only number formats are. Complex layouts, pivot tables, tracked changes, animations and embedded objects are not supported. Opening a .docx keeps headings, lists, tables, bold/italic and images; fancy formatting can be lost. Opening a .pptx imports text only. Check important files after saving.

## Run it

Open the demo, or download this repository and open `index.html`. No build step. The browser fetches the libraries below from a CDN, so the first load needs internet.

## Built on open-source libraries

See [NOTICE.md](NOTICE.md). All are permissively licensed and loaded unmodified from public CDNs. All other code is original and MIT licensed.

## Contributing

Issues and pull requests are welcome: better docx fidelity, more formulas, cell formatting, offline bundling, tests.

## License

MIT
