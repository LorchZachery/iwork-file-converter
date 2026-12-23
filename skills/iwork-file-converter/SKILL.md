---
name: iwork-file-converter
description: "Apple Pages, Numbers and Keynote file converter and viewer that runs tested scripts on the real file instead of guessing. Use when someone has a .pages, .numbers or .key file and asks to open, read or convert it on a PC (Windows, Linux, Chromebook) or Mac, for free, without an Apple account. Converts Pages to Word (DOCX) or PDF, Numbers to Excel (XLSX) or CSV, Keynote to PowerPoint (PPTX) with presenter notes or PDF, and any of them to an offline web page, plain text, Markdown or JSON. Pulls the photos and movies out of a presentation. Answers questions from the file: what the document says, the values in a table, what is on slide 5, the speaker notes, the comments, which file mentions a name. Reads iWork '09 files that current Apple apps refuse up to the 2026 versions, single files, folders of old documents and zips from iCloud or AirDrop, and explains password-protected, damaged or iCloud-only files in plain words."
license: MIT
compatibility: Python 3.9+ standard library. Works offline; no Mac, no Apple account, no upload. PDFs that keep the layout need Chrome, Edge, Chromium, Brave or LibreOffice installed.
metadata:
  author: Lorch Labs LLC
  version: "1.0.0"
---

# iWork File Converter

Open, question and convert Apple Pages, Numbers and Keynote documents with deterministic scripts. These files are zips of compressed binary parts: **never try to read one in the chat, guess its contents, or retype it by hand**. Run the scripts, then report what they printed.

## Ground rules (always)

- **Inspect first.** Run `info.py` on the input. It gives the app and version, sheets or slides, tables, pictures, comments and word count, and lists files it can't read with the reason.
- **Never change the user's files.** The scripts only read them and write into a new output folder (`-o`). `convert.py` refuses to replace earlier results unless `--overwrite`, and even then only replaces files it wrote itself.
- **Table values come from the file.** They are what Numbers last calculated and saved. Formulas are exported as their results, so say so when someone wants to keep calculating in Excel.
- **Report every count and note** the scripts print: files converted and failed, missing pictures, charts given as numbers. Never summarize a note away.
- **Don't promise an exact copy.** Text, tables, pictures and positions carry over; Apple-only fonts are replaced, charts become tables of their numbers, and animations are lost. Suggest a look through anything that will be sent on.
- **It can't write .pages, .numbers or .key.** Pages, Numbers and Keynote open the Word, Excel and PowerPoint files it makes.

## Running the scripts

Scripts are in `scripts/` next to this file and need only Python 3.9+. Paths are relative to this skill's folder, for example `python3 scripts/info.py ~/Downloads/report.pages`. All scripts have `--help`, print Markdown by default and JSON with `--json`. Exit code 0 means every file worked, 3 means some did and some didn't, 1 means none did or the input was wrong (the message says why), 2 is a mistyped option.

Inputs: `.pages`, `.numbers` and `.key` files, including the folder kind macOS sometimes makes, folders (subfolders included; `--no-recursive` for the top level only) and `.zip` files of them, mixed freely. Security `.key` files (private keys, licenses) are recognized and skipped.

## Which command for which request

| The user says | Run |
|---|---|
| "I have a Pages file somewhere", no path given | `info.py` with no file (or `find_files.py FOLDER`): it lists what it finds, newest first; ask which one |
| "What's in this file?" | `info.py FILE` |
| "What does this Pages document say?", "summarize it" | `info.py FILE --text` |
| "Show me the Expenses table" | `info.py FILE --table "Expenses"` (name, sheet name or number from the summary) |
| "What's on slide 5?", "give me the speaker notes" | `info.py FILE --slide 5`, `info.py FILE --notes` |
| "What did people comment?" | `info.py FILE --comments` |
| "Which of these mentions the Miller invoice?" | `info.py FOLDER --find "Miller"` |
| "Open this .pages on Windows", "Pages to Word" | `convert.py FILE -o converted` (Word, PDF, web page, text), then point to the files |
| "Pages to PDF", "Keynote to PDF" | `convert.py FILE -o converted --to pdf` |
| "Numbers to Excel", "for Google Sheets" | `convert.py FILE -o converted --to xlsx` |
| "Numbers to CSV" | `convert.py FILE -o converted --to csv` (one file per table) |
| "Keynote to PowerPoint", "for Google Slides" | `convert.py FILE -o converted --to pptx` |
| "Get the pictures out of this" | `convert.py FILE -o converted --to images` |
| "Convert all my old Pages and Keynote files" | `convert.py FOLDER -o converted` and show `conversion-report.csv` |
| "Markdown" / "JSON" / "everything" | `--to md` / `--to json` / `--to all` |

A question about the content is answered with `info.py`; only convert when the user wants a file.

## Workflow

1. **Inspect**: `python3 scripts/info.py INPUT`. If the user hasn't found or received the file yet, or it's only in iCloud, use `references/getting-iwork-files.md`.
2. **Ask only what changes the result**: which format, when the request doesn't say. Without `--to`, each kind gets its natural set.
3. **Run** `convert.py`.
4. **Check the PDF engine** in the output. "PDF by builtin" is text only: tell the user, and that installing Chrome, Edge or LibreOffice gives the real layout.
5. **Report** in this shape:

```markdown
**Done:** <what was made, where>

| | |
|---|---|
| Files converted | ... |
| Made with | Pages / Numbers / Keynote <version> |
| Contents | ... slides / sheets / tables / pictures |

- <each file or folder made, one line each>
- <each note, in plain words>

Open: `<path to the main file>`
Next: <one line, e.g. look through the .docx for replaced fonts before sending it>
```

Can't do: write Apple's formats, open files with a password, keep formulas live, redraw charts, or fetch documents that only exist in iCloud. Say so plainly and give the workaround from `references/troubleshooting.md`.

No code execution available? Explain what the scripts would do and point the user to the repository; don't try to parse the file in the chat.

## References

- `references/getting-iwork-files.md`: where these files come from, getting them out of iCloud, a phone or an old Mac, and which command answers common requests.
- `references/outputs.md`: what each output keeps and loses, how values are written, and the PDF engines.
- `references/troubleshooting.md`: files that won't open, passwords, missing pictures, fonts, layout differences, and what each note means.
