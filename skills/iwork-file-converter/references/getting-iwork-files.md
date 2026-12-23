# Getting .pages, .numbers and .key files

## Where they come from

- **An email or shared folder**: save the attachment to the computer first. A link to iCloud isn't the file.
- **iPhone or iPad**: in the Files app, press and hold the document, then Share. Send the document itself, not a "collaborate" link.
- **A Mac**: the documents are usually in iCloud Drive (folders called Pages, Numbers and Keynote) or in Documents.
- **An old Mac or a backup drive**: iWork '09 files have the same endings. Current Apple apps may refuse the oldest ones ("needs to be opened in an earlier version"); this skill reads '09 files directly.
- **Lost track of them**: `python3 scripts/find_files.py` looks through the usual folders.

## Folder or file

macOS can store a document as a folder that looks like one file. On Windows, or inside a zip, it then shows up as a folder named `report.pages` with `Index` and `Data` inside. Give the scripts that whole folder, or the zip. Don't pick a file from inside it.

## Files that are only in iCloud

A Mac that saves space keeps only a placeholder (`.report.pages.icloud`), and the scripts say so. To get the real file: in Finder, right-click it and choose Download Now; on Windows, use iCloud for Windows or sign in at icloud.com, open iCloud Drive and download it.

With an Apple account, icloud.com can also export a document from the Pages, Numbers or Keynote web app. That is the better choice when the result has to match Apple's own export exactly, or when charts must stay charts, and the user doesn't mind uploading the file.

## What to run for common requests

| Request | Command |
|---|---|
| A résumé or report someone sent as .pages | `convert.py report.pages -o out --to docx,pdf` |
| Homework that must be handed in as Word or PDF | same, then look through the result |
| A budget for Excel or Google Sheets | `convert.py budget.numbers -o out --to xlsx` |
| Data for a program | `convert.py data.numbers -o out --to csv,json` |
| A talk to give from a Windows laptop | `convert.py talk.key -o out --to pptx,pdf` (the PDF is the safe backup) |
| Speaker notes only | `info.py talk.key --notes` |
| Leaving the Mac: every document on the drive | `convert.py FOLDER -o out` |
| Which file had that phrase | `info.py FOLDER --find "phrase"` |

## Privacy

Everything runs on the user's computer (or the assistant's sandbox) and nothing is uploaded. Converted files hold everything the original did, including presenter notes, comments, hidden slides and hidden rows. Check those before sending a file outside.
