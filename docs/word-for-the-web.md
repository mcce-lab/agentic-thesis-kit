# Word for the web

Word for the web is the free Word that runs in a browser, with a Microsoft account and OneDrive (5 GB on a free account). The kit supports it as **a place to edit the report**, on any computer. It does not replace desktop Word: placing chapters, making citations and captions live, the checks and the PDF still need one Windows computer with desktop Word.

In short: **write on the web, build on Windows.** The decision and its reasons are D70 to D72 in [`decisions.md`](decisions.md).

## How it works

1. **Out.** On the Windows computer, `word.py web-out` takes a snapshot of the report and makes a copy, `report/web/thesis-web.docx`. From then on the kit refuses to change the report, so that the two never part ways.
2. **Edit.** The students upload the copy to OneDrive, open it in Word for the web and write. Word for the web lets two people work in one file, but the kit has not been tested with that: it is safer to take different chapters, or turns.
3. **Back.** They download it from the OneDrive file list and run `word.py web-back FILE`. It changes nothing. It says what the text says now, which citations, cross-references, captions, pictures, tables and equations are gone, what was typed that Word should make, and what to do next.
4. **Take it in.** `word.py web-back FILE --take` makes it the report: a snapshot of the file as it came, then desktop Word refreshes every number, reference and list. After that come `word.py settle` (tracked changes), `word.py link` (typed citations and numbers become live) and `word.py check`.

The kit never uploads or downloads the file. The students do, in their own account.

`word.py web-out --cancel` gives a copy up, and `--again` makes a new one. A file that was edited on the web without `web-out` can be compared too, with `--base` and the version it was made from.

## What to do on the web, and what to leave

| On the web | How it went in the test |
|---|---|
| Write and change text, add paragraphs | Fine. Choose the style from the list (Body, Heading 2, ...). Do not use "Create New Style from Selection": the audit reports a style the template does not have |
| Add a heading | Fine. The number is live, and the contents list follows after its Update button or in desktop Word |
| Comment, and track changes | Fine. `word.py comments` lists them, `word.py settle` settles them |
| Cite a source | Type the number of an entry already in the reference list, `[2]`. `word.py link` makes it live. A new source is cited on Windows, with `word.py cite` or a `word.py revise` file |
| Mention a figure, table or section | Type "Figure 1-1". `word.py link` makes it live |
| Delete a sentence with a citation in it | Fine. `web-back` names the citation, so that a sentence does not lose its source unseen |
| Change a citation or a cross-reference | Not possible: a field cannot be typed in. Delete it (the first Backspace selects it, the second deletes it) and type the new one |
| Add a caption | There is no command for it. Leave a note in the text and add the figure or table on Windows |
| Delete a caption, a heading or a reference entry | Only with every mention of it. Otherwise the mentions point to nothing, and `web-back` does not take the file |
| Add or delete a section break, or change the margins | Leave it: the template's page setup hangs on it. `web-back` does not take a file with another number of sections |

## The limits

**Of Word for the web.** Seen with a free personal account on 2026-12-29, on the [demo thesis's](../examples/demo-thesis/) report with Chapter 1 placed:

- No command to insert a caption or a cross-reference, and none to update a field, was found in the ribbon or the right-click menu. Only the table of contents has an Update button, and it took two clicks.
- Numbers therefore go stale while the students write: a new figure or citation does not renumber the others until the file is back in desktop Word.
- Microsoft's documentation for Office add-ins says that fields are mainly read-only in Word on the web, and that the desktop-only parts of its programming interface do not apply there. So an add-in could not do the kit's work there either.
- It rewrites the file when it saves. Field codes lose the spaces around them, which is harmless, and a symbol from a symbol font can become an empty square (□). In the test this happened to one bracket, in a footer that the template never prints. `web-back` counts new squares.
- The menu item "Download a copy" gave no file in the test. Downloading the file from OneDrive did.

**Of the kit with Word for the web:**

- One Windows computer with desktop Microsoft Word is still needed, before the web and after it. In a group of two, one computer is enough.
- One copy is out at a time, and the report waits for it. If the report was changed on Windows all the same, the kit does not merge the two: it stops and shows both sides.
- Tracked changes keep the numbers from being refreshed until they are settled.
- The kit cannot see the file in OneDrive. It knows a copy is out, not who is editing it.
- The final check and the PDF to hand in come from desktop Word. Page breaks, line breaks and fonts in a browser can differ from it.

**Not tested:** footnotes, equations, new pictures and new tables made on the web, the update of the lists of figures and tables there, two people editing at the same moment, the web's own PDF export, a university account, and Word's phone and tablet apps. `web-back` counts pictures, tables and equations, but look at such parts yourself in desktop Word.

## macOS and Linux

Finding and reading sources and writing drafts do not need Word, but the kit has only been tested on Windows. What this adds is a way to edit the report from a Mac, a Linux computer or a Chromebook, in the browser. A group in which nobody can use a Windows computer with desktop Word cannot build the report with the kit.

## Why the kit does not write the Word file itself

A program could write the `.docx` file directly, without Word, on any computer. The kit does not (D72). It would have to do again what Word does for every style, number and list, and it could not know on which page anything falls, which the contents and the lists print. The kit's promise is that Word itself makes the report, inside the university's own template.
