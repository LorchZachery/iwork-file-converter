# iWork File Converter: Convert Pages to Word, Numbers to Excel, Keynote to PowerPoint Without a Mac

An open-source **AI agent skill** that opens, reads and converts Apple `.pages`, `.numbers` and `.key` files. Give your AI assistant the file and ask in plain words: open this Pages document on Windows, turn it into Word, put this Numbers budget in Excel, make this Keynote a PowerPoint, what do the speaker notes say.

Word can't open a .pages file, Excel can't open .numbers and PowerPoint can't open .key. Online converters want you to upload the file, which is a bad trade for a contract, a budget or a résumé, and a chat assistant can't read the format on its own. This skill gives your assistant **tested Python scripts** that run on your computer, read the real file and report exactly what's in it.

Works with **Claude Code, Claude.ai, ChatGPT, OpenAI Codex, Cursor, GitHub Copilot, Gemini CLI** and any agent that supports the open [Agent Skills](https://agentskills.io) format. The scripts are plain Python 3.9+ with no dependencies, need no Mac and no Apple account, and work offline.

**Guide and FAQ:** [lorchlabs.com/skills/iwork-file-converter](https://lorchlabs.com/skills/iwork-file-converter)

## What you get

| You have | One command makes |
|---|---|
| `Report.pages` | Word (.docx), PDF, a web page and plain text |
| `Budget.numbers` | Excel (.xlsx), a CSV for each table and a web page |
| `Talk.key` | PowerPoint (.pptx) with presenter notes, PDF, a web page and plain text |

Plus an `images` folder with the pictures, movies and sounds at full quality, and Markdown or JSON if you ask. Point it at a folder and it converts everything in it, with a `conversion-report.csv` of what worked and what didn't.

## Questions it answers

### How do I open a .pages file on Windows 11, Windows 10 or a Chromebook?
`convert.py report.pages -o converted` makes a Word file, a PDF and a web page that open on any computer. Or just ask your assistant to open the Pages file on Windows: it reads the document and tells you what it says. The same works on Linux or a Mac without Pages. It's free, and it isn't an online converter: nothing is uploaded.

### How do I convert Pages to PDF?
`convert.py report.pages -o out --to pdf`. The PDF is printed by Chrome, Edge, Chromium, Brave or LibreOffice, whichever you have. Files from iWork '09 often have Apple's own PDF inside, and that one is copied out unchanged.

### How do I convert Pages to Word on a PC or a Mac?
`convert.py report.pages -o out --to docx`. You get real headings, lists, tables, pictures, text boxes, headers, footers, page numbers and footnotes that you can edit in Word or Google Docs.

### How do I convert Numbers to Excel for free?
`convert.py budget.numbers -o out --to xlsx`. Every table becomes a sheet with real numbers and dates, number formats, colors, merged cells and comments. Formulas come over as their results. Use `--to csv` for one CSV per table.

### How do I convert Keynote to PowerPoint on a PC or a Mac?
`convert.py talk.key -o out --to pptx`. Text, pictures, shapes and tables stay where they were on each slide and stay editable, and presenter notes come along. Animations don't. PowerPoint and Google Slides open the result.

### Can it read very old Pages and Keynote files?
Yes, from iWork '09. Current Apple apps often refuse those files and ask for an earlier version you can no longer install.

### Can I just read a file without converting it?
Yes. `info.py` prints the text, one table, one slide, the presenter notes or the comments, and `--find` searches a whole folder of documents for a name or phrase.

### Is it safe? Do my files get uploaded?
No upload when you install the skill: the scripts run on your computer (or in your AI tool's sandbox) and make no network requests. Only the optional hosted server receives your file, and it deletes it when the tool finishes. The web page holds everything in one file and its security policy blocks network requests. The original is only read, never changed.

A free **Pages to Word converter**, **Pages to PDF converter**, **Numbers to Excel converter** and **Keynote to PowerPoint converter** your AI assistant can run, with no upload and no Mac.

## How it compares

| | This skill | icloud.com | Online converter sites |
|---|---|---|---|
| Upload needed | No | Yes | Yes |
| Account | None | Apple account | Often, for bigger files |
| Many files at once | Yes, whole folders | One by one | Usually limited |
| iWork '09 files | Yes | Often refused | Varies |
| Charts and formulas | As numbers and results | Kept, it's Apple's own export | Varies |
| Ask what's inside | Yes | No | No |

## Example output

`info.py testNumbers2013.numbers`:

```text
## testNumbers2013.numbers

- Made with: Apple Numbers (file version 2.0.24)
- Sheets: 2
- Words: 191, tables: 4, pictures and media: 0, comments: 1
- Note: charts are given as the table of numbers behind them, not drawn

| # | Table | Rows | Columns | First row |
|---:|---|---:|---:|---|
| 1 | Checking - Account Categories | 7 | 2 | Category, Amount |
| 2 | Checking - Pie chart (numbers behind a chart) | 6 | 2 | Amount |
| 3 | Checking - Transactions | 14 | 6 | Beginning Balance, €4,650.00 |
```

## Install

### Claude Code

```text
/plugin marketplace add LorchZachery/iwork-file-converter
/plugin install iwork-file-converter@iwork-file-converter
```

### Codex, Cursor, GitHub Copilot, Gemini CLI and other agents

```bash
npx skills add LorchZachery/iwork-file-converter
```

This uses the open-source [`skills`](https://github.com/vercel-labs/skills) installer (needs Node.js) and asks which agents to install for.

### Claude.ai and the Claude desktop app

1. Download `iwork-file-converter.zip` from this repo's [Releases](https://github.com/LorchZachery/iwork-file-converter/releases) page.
2. In Claude, open **Customize > Skills** (on some plans and versions this is under **Settings**), choose **Add**, then **Upload skill**, and select the zip.
3. Turn the skill on. Skills need code execution enabled; on Team and Enterprise plans an admin may need to allow uploads.

### ChatGPT

1. Download `iwork-file-converter.zip` from [Releases](https://github.com/LorchZachery/iwork-file-converter/releases).
2. In ChatGPT, open **Skills** (at the time of writing: **Plugins** in the sidebar, then the **Skills** tab), choose **Add**, then **Upload from your computer**.
3. Skills in ChatGPT are currently available on Business, Enterprise, Healthcare and Edu workspaces, and a workspace admin may need to enable skill uploads. Menu names change; check OpenAI's help center if yours differ.

### Remote MCP server: ChatGPT, Claude and other apps, nothing to install

The same scripts also run as a free remote MCP server. No account, no sign-in:

```text
https://iwork-mcp.lorchlabs.com/mcp
```

- **ChatGPT**: open **Plugins**, choose **+**, then **Add custom MCP server**, paste the URL and pick **No authentication**. Then attach your file in a chat and ask.
- **Claude**: **Customize > Connectors > Add custom connector**, paste the URL, choose **No sign-in**.
- **Claude Code**: `claude mcp add --transport http iwork-file-converter https://iwork-mcp.lorchlabs.com/mcp`
- **Codex**: `codex mcp add iwork-file-converter --url https://iwork-mcp.lorchlabs.com/mcp`

ChatGPT passes attached files to the server. Other apps need a direct download link to the file, so for a file on your computer install the skill above instead. The hosted PDF of a newer file is text only; the Word, Excel, PowerPoint and web versions are complete.

With the server, your file is sent to it, processed in memory and deleted when the tool finishes. Results are deleted within an hour. Setup for VS Code, Cursor and other clients: [lorchlabs.com/mcp](https://lorchlabs.com/mcp).

### Manual install

Copy the `skills/iwork-file-converter` folder into your agent's skills folder (for example `~/.claude/skills/` for Claude Code).

## How to use it

Point to your file and just ask, for example:

- "Someone sent me a .pages résumé and I'm on Windows. What does it say?"
- "Turn this Pages document into Word so I can edit it."
- "Convert budget.numbers to Excel."
- "Make this Keynote a PowerPoint and keep my speaker notes."
- "Get the photos out of this Keynote."
- "I left the Mac behind. Convert everything in this folder."

## The scripts

All in `skills/iwork-file-converter/scripts/`, Python 3.9+ standard library only, each with `--help`, a Markdown report by default and `--json`:

| Script | What it does |
|---|---|
| `info.py` | Summary of a document, and its content: text, one table, one slide, presenter notes, comments, search |
| `convert.py` | Write Word, Excel, PowerPoint, PDF, web page, CSV, text, Markdown, JSON and pictures; `--to` picks formats |
| `find_files.py` | Find Pages, Numbers and Keynote files in your usual folders when you don't remember where they are |

Inputs: `.pages`, `.numbers` and `.key` files, folders and `.zip` files. The files are only read, never changed, and `convert.py` won't overwrite earlier results unless you pass `--overwrite`, which replaces only files the tool made itself.

Run the tests with `python3 -m pytest -q tests` (or `python3 -m unittest discover -s tests`). They use real files from 2009 to 2026 (see `tests/fixtures/README.md`) and check text, tables, positions, notes, passwords, damaged and wrong files, and every output format.

## FAQ

**Will it look exactly the same?**
Close, not identical. Text, tables, pictures and positions carry over. Fonts that only Apple has are replaced on other computers, so lines can wrap differently. Word in the browser can bunch the text boxes of a cover page together at the top. Look through anything important before you send it.

**What gets lost?**
Animations, live formulas (you get their results), charts as drawings (you get their numbers as a table), shadows, and text in several columns, which becomes one column. The report names what was left out of each file.

**Can it open a password-protected file?**
No. Remove the password in the Apple app first.

**Can it make a .pages, .numbers or .key file?**
No, but Pages, Numbers and Keynote open Word, Excel and PowerPoint files.

**Can't I do this on icloud.com?**
Yes, if you have an Apple account and don't mind uploading: open the file in the web app and export it. This skill is for doing it without an account or an upload, for many files at once, for '09 files, and for asking questions about what's inside.

**Which versions does it read?**
iWork '09 up to the 2026 versions of Pages, Numbers and Keynote.

## License

[MIT](LICENSE). See [NOTICE.md](NOTICE.md) for credits. Pages, Numbers, Keynote and iWork are trademarks of Apple Inc.; this project is not affiliated with Apple.

More free skills from Lorch Labs: [PUB file converter (open Publisher files without Publisher)](https://github.com/LorchZachery/pub-file-converter) · [DWG to PDF converter (open CAD drawings without AutoCAD)](https://github.com/LorchZachery/dwg-to-pdf-converter) · [MSG file viewer (open .msg, PST and OLM without Outlook)](https://github.com/LorchZachery/msg-file-viewer) · [MBOX viewer (Gmail Takeout, convert MBOX to PDF)](https://github.com/LorchZachery/mbox-viewer) · [CSV to ICS converter](https://github.com/LorchZachery/csv-to-ics-converter) · [Wrapped for any app](https://github.com/LorchZachery/wrapped-anything) · [Photo date fixer (Google Takeout photo dates)](https://github.com/LorchZachery/photo-date-fixer) · [VCF contacts converter (CSV to VCF, merge duplicates)](https://github.com/LorchZachery/vcf-contacts-converter) · [Spotify all-time stats](https://github.com/LorchZachery/spotify-all-time-stats) · [GPX file fixer (merge, convert, reduce points)](https://github.com/LorchZachery/gpx-file-fixer) · [Printable topo map (GPX to PDF map)](https://github.com/LorchZachery/printable-topo-map) · [Backcountry trip planner (hiking time calculator)](https://github.com/LorchZachery/backcountry-trip-planner) · [App store age verification (Texas SB 2420, California AB 1043)](https://github.com/LorchZachery/app-store-age-verification) · [App business review (legal review and launch checklist)](https://github.com/LorchZachery/app-business-review) · [Android developer verification (package name and signing key)](https://github.com/LorchZachery/android-developer-verification)

<sub>Made by Lorch Labs LLC · [lorchlabs.com](https://lorchlabs.com) · [admin@lorchlabs.com](mailto:admin@lorchlabs.com)</sub>
