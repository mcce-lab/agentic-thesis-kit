# Accessibility

agentic-thesis-kit aims to be usable by every student, and to help them produce a thesis report that every reader can use, including readers who rely on a screen reader, magnification or high contrast, or who see colours differently.

## What the kit does for the report

- **Structure from the template's styles.** Headings, captions, lists and the reference list use the template's own Word styles, never direct formatting, so the report's outline, navigation pane, table of contents and lists of figures and tables are built by Word and stay correct. The `report` skill's audit flags direct formatting and text in the wrong style.
- **Alternative text for every figure.** Each figure the kit makes or brings in has a one-sentence description in its record, and placing a draft sets it as the picture's alternative text in Word. `figures.py check` reports a figure with no description.
- **Readable figures.** Plots use the template's font, and the check reports text smaller than the program's minimum (8 pt for the LIU MCCE pack) at the width the figure is placed, and photos or screenshots below the minimum resolution.
- **Colour is never the only cue.** The default plotting style uses Okabe and Ito's colour-blind-safe palette, and its lines also differ by dash and marker, so plots read in grayscale.
- **Tagged PDF.** PDFs exported through the kit keep Word's document structure tags and a bookmark for each heading.
- **Tables with a header row.** A placed table's first row uses the template's header style and is marked as the table's header row in Word, so screen readers announce the column names with each cell, and Word repeats the row if the table runs onto a new page. The audit reports a chapter table without one, and `word.py tables` sets it in a report placed with an earlier version.
- **Captions and cross-references are Word's.** Every figure and table has a numbered caption, and the text refers to it through a Word cross-reference, so a reader can follow it in Word and in the PDF.

## Using the kit

- The skills are plain-text instructions, and the agent's answers are text, which works with screen readers in a terminal, in the Claude desktop app and in VS Code.
- The engine's commands print plain text. Results are written as words (`PASS`, `FAIL`, `OK`, `WARN`), never shown by colour alone, and the literature, ideas and supervisor checks also write a Markdown report in the workspace.
- The documentation uses headings, tables with header rows, and alternative text on every image.

## Supported environments

- Windows (tested on Windows 11), with desktop Microsoft Word, and Python 3.11 or later. The kit is tested with Microsoft 365 Word; Office 2016 or later is expected to work but is untested (D14 in [docs/decisions.md](docs/decisions.md)).
- Claude Code (terminal, desktop app or VS Code), or another agent that reads Agent Skills, for the skills without the engine.

## Known limits

- The kit does not run Word's own Accessibility Checker. Run it before handing the report in (Review, Check Accessibility), and fix what it reports in Word.
- Tables have no alternative text of their own; their caption describes them.
- The language of the report is the template's. The kit writes in English and does not mark passages in other languages.
- The report module needs desktop Word on Windows. The report can be edited in Word for the web, on any computer, and brought back ([docs/word-for-the-web.md](docs/word-for-the-web.md)); building and checking it cannot be done there, nor on macOS or Linux.
- A university's template may itself have accessibility problems (contrast, fixed layouts). The kit never changes the template; raise such problems with the program.

## Report a barrier

If something in the kit, its output or its documentation is hard or impossible to use, open an [issue](https://github.com/mcce-lab/agentic-thesis-kit/issues/new) with the `accessibility` label. Describe what you tried, what got in the way, and the assistive technology you use, if you are comfortable sharing it. Do not include anything from a real thesis. If you prefer not to report it publicly, email [contact@khaledsaeed.tech](mailto:contact@khaledsaeed.tech) with the subject `[agentic-thesis-kit accessibility]`.

Accessibility problems are treated as bugs.
