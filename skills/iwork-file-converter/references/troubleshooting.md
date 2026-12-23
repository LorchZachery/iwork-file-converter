# Troubleshooting

## The file won't open

- **"it is protected with a password"**: someone who knows the password has to open it in the Apple app and remove it (File > Change Password, or Set Password in newer versions), then save. The scripts don't break passwords.
- **"it is empty"** or a note about iCloud: the file was never downloaded. See `getting-iwork-files.md`.
- **"a zip file, but there's no Pages, Numbers or Keynote document in it"**: it's another kind of zip. If it was made by zipping the *inside* of a document folder, that works; a zip with only some of the parts doesn't.
- **"damaged or cut short"**: copy or download it again. When only some parts are damaged, the scripts read the rest and a note says how many parts were lost.
- **`.key` that isn't a talk**: private keys and license files also end in `.key`. They are skipped and never printed.
- **Older than iWork '09**: not tested, so results may be incomplete. If it fails, Pages or Keynote '09 can open such a file and save it again.

## What the notes mean

| Note | Meaning |
|---|---|
| a picture isn't stored in the file | The document points to a picture that Apple's app left out, often one of its own template pictures or one still in iCloud. Opening the document once on a Mac and saving it may put it in. |
| charts are given as the table of numbers behind them | The numbers are all there; make the chart again in Excel or PowerPoint. |
| its text runs in N columns | It comes out as one column. In Word: Layout > Columns. |
| it has tracked changes | Text marked as deleted is left out, inserted text is kept. |
| something this reader doesn't know | A drawing type that isn't read. Tell the user which file, and compare with the preview below. |
| a table is very long; only its first rows fit in PowerPoint | The text and CSV outputs have every row. |

## It looks different

- **Compare with Apple's own preview**: rename a copy of the file to `.zip` and open `preview.jpg` (first page or slide), or `QuickLook/Preview.pdf` in '09 files.
- **Fonts**: Apple-only fonts (Helvetica Neue, Avenir, San Francisco and others) aren't on Windows, so another font is used and lines can wrap differently. Choose a similar font in Word or PowerPoint, or use the PDF made on a computer that has the font.
- **Page breaks moved**: caused by the replaced fonts. Adjust in Word before printing.
- **A slide's text is a little too big for its box**: PowerPoint shrinks it when you click into the box.
- **Rows or slides that weren't visible in the Apple app**: hidden slides, sheets and Excel rows are included and stay hidden in Excel and PowerPoint; the text output shows them.

## Numbers look off

- **Formulas are gone**: the results are exported, not the formulas.
- **A cell shows `#VALUE!` or `#ERROR!`**: Numbers showed an error there too.
- **A long number lost its last digits in Excel**: Excel keeps 15 digits. The CSV has all of them.

## When this skill isn't enough

- **Must match Apple's export exactly, or keep charts and formulas**: open the file on any Mac, iPhone or iPad, or upload it at icloud.com with a free Apple account, and export from there.
- **LibreOffice** opens many of these files itself, mainly older ones, usually with less of the layout.
