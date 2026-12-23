# What each output holds

`convert.py talk.key -o converted` makes `converted/talk/` with the files, and `converted/conversion-report.csv` with one line per input. Without `--to`:

| Input | Gets |
|---|---|
| `.pages` | Word (.docx), PDF, web page (.html), text (.txt) |
| `.numbers` | Excel (.xlsx), one CSV per table, web page |
| `.key` | PowerPoint (.pptx), PDF, web page, text |

Plus an `images` folder with every picture, movie and sound, unscaled, when there are any. Any format can be asked for with `--to`; `md` and `json` are extra, `all` is everything.

## What carries over

| | Word | Excel | PowerPoint | Web page |
|---|---|---|---|---|
| Text, fonts, sizes, colors, links | yes | in cells | yes | yes |
| Headings, lists | yes | list labels as text | yes | yes |
| Tables, merged cells, colors | yes | yes, a sheet per table | yes | yes |
| Pictures, cropping | yes | in `images` | yes | yes |
| Text boxes and shapes, position, rotation | yes | text on an extra sheet | yes | yes |
| Headers, footers, page numbers | yes | | | when printed |
| Footnotes | yes | | | yes |
| Comments | in the text output | yes | in the text output | |
| Presenter notes | | | yes | below each slide |

**Not carried over anywhere:** formulas (their results are), charts as drawings (the numbers behind them become a table), animations and transitions, shadows and reflections, text in several columns (it becomes one column), change history (inserted text is kept, deleted text left out).

**Movies and sounds** are saved in `images`; the documents show the cover picture.

## How values are written

- **Excel**: numbers, dates, durations and checkboxes are real values with the number format they had. Names, header rows and frozen panes are kept. Numbers allows several tables on a sheet; each gets its own Excel sheet, named after the sheet and table.
- **CSV and JSON**: plain values: `-97.4`, not `-€97.40`; dates as `2026-03-06`; durations as Numbers shows them. UTF-8. In CSV, text that starts with `=`, `+`, `-` or `@` gets a `'` in front, so a spreadsheet won't run it as a formula.
- **A few values Excel can't hold** (dates before 1900, negative durations) are written as text.
- **info.py** shows values the way Numbers does.

## PDF engines

`--pdf-engine auto` picks the first that works, and the summary says which one was used:

1. **stored**: iWork '09 files often have a PDF made by Apple's own app inside. It is copied out unchanged.
2. **browser**: Chrome, Edge, Chromium or Brave prints the web page. Closest to the original for newer files.
3. **libreoffice**: prints the Word, Excel or PowerPoint file.
4. **builtin**: text only, no pictures or layout, Western letters only. Say so to the user.

Newer files only hold a small preview picture, not a PDF, so theirs is drawn by this skill. Page breaks can fall a little differently than in Pages.
