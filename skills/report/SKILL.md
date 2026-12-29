---
name: report
description: Build and check the thesis report in the university's Word template, in a workspace made by agentic-thesis-kit (Windows with desktop Word). Use to place a chapter draft into the report, audit the report against the template, check every cross-reference and citation, add a citation, rebuild the reference list, export PDF pages to look at, save a snapshot, or let the students edit the report in Word for the web and bring it back ("can we write in Word online", "my partner has a Mac", "I edited it in the browser"). Works only through Word itself; never edits a .docx file directly and never changes the template.
---

# The report in Word

The kit's folder is `${CLAUDE_PLUGIN_ROOT}`; the engine is `py "${CLAUDE_PLUGIN_ROOT}/engine/word.py"` (written `WORD` below). Run it with plain `py`, never `py -I`, from inside the workspace. Every command checks the template's hash before and after, starts a Word instance of its own and quits only that one; add `--hidden` right after `word.py` to keep its window out of sight. Write the command out in full every time, one command per call: do not put it in a shell variable or chain several commands together. Permission checks cannot see through a variable, and each command's result decides the next step.

## Rules that are never broken

1. **The report changes only through `WORD`.** Never open, unzip, rewrite or convert a `.docx` any other way, and never use a library that writes `.docx` files.
2. **The template never changes.** `report/template/` and `report/versions/` are read-only. If `check-template` reports a change, stop everything and tell the students.
3. **Test copy first.** Every change to `report/thesis.docx` is tried on a test copy, checked and shown to the students before it is made on the report.
4. **Close the report in Word first.** If a command reports a lock file, ask the students to close the document, then run it again. Never delete a lock file while Word has the document open.
5. **A placed chapter belongs to Word.** Placing a draft replaces a chapter only while it still holds the template's sample text. Later changes, and a report the students wrote before they had the kit, are the `revise` skill's work: edits found, checked and applied in place, or changes the students make in Word.

## Place a chapter

Before anything: run `py "${CLAUDE_PLUGIN_ROOT}/engine/supervisor.py" rules --for report`. It prints the supervisor's and the students' active rules for the report and says whether `thesis.yaml`'s settings match them (a line starting `!!` means they do not: stop and tell the students, who settle it with the `supervisor` skill). Follow every rule. Then read the chapter's section in the template guide (`packs/<pack>/templates/<template>/guide.md` in the kit), and run the `doctor` skill if Word commands have not been used on this machine. Only chapter drafts are placed: `drafts/proposal.md` is the proposal and is never placed in the report (its parts seed chapters through the `write` skill).

1. **Dry run** (no Word): `WORD place drafts/chN_<name>.md --chapter N --dry-run`. It lists every block and any citation key missing from `sources/references.bib`. Fix the draft (or add a checked bib entry) until it ends without "NOT IN THE BIB". A draft that still holds an `[AUTHORS: ...]` place in its text is refused: the students fill it first. If the draft has figures or results, also run `py "${CLAUDE_PLUGIN_ROOT}/engine/figures.py" check` and `py "${CLAUDE_PLUGIN_ROOT}/engine/experiments.py" check`, and fix every `!!` line before placing: a stale figure or a result that does not match its run must not reach the report. `[RUN: ...]` markers are dropped when the draft is placed, and each picture gets its sidecar's description as alternative text.
2. **Test copy of the current report:** `WORD test-copy chN_try --from report/thesis.docx`. It prints the copy's path, in `.cache/word-tests/`.
3. **Place it on the copy:** `WORD place drafts/chN_<name>.md --chapter N .cache/word-tests/chN_try.docx`. It ends with a count of blocks, cross-references and references. Any error means nothing was saved: read it, fix the draft, run again from step 2.
4. **Check the copy:** `WORD check .cache/word-tests/chN_try.docx`. It runs the audit and the link check and ends with `CHECK: PASS` or `CHECK: FAIL`; the full reports are in `.cache/checks/`. Fix every violation (most come from the draft) and repeat from step 2. Warnings are for checking by eye: read each one.
5. **Look at the pages:** `WORD pdf .cache/word-tests/chN_try.pdf .cache/word-tests/chN_try.docx --chapter N --png .cache/word-tests/png`. Open every PNG and check: headings, every table (whole on its page, header row, widths), every figure (size, caption below), captions, citations shown as `[n]`, no highlighted text, nothing typed in capitals that the template does not capitalise.
6. **Show the students** the PNGs (or the PDF), the check result, the rules marked `people` for the report (from step 0) for them to check on the pages, and anything you could not verify. Wait for their go.
7. **On the report:** after their go, `WORD place drafts/chN_<name>.md --chapter N`, then `WORD check`, then `WORD pdf .cache/chN.pdf --chapter N --png .cache/png`. Check that earlier chapters' text did not change (only citation numbers may move).
8. **Overlap check** on the placed text: `WORD text .cache/thesis.txt`, then the `write` skill's overlap check on `.cache/thesis.txt`.
9. **Snapshot**, once the students are happy: `WORD snapshot --label chN --note "Chapter N placed"`. It saves a read-only copy in `report/versions/` and records its hash in `report/VERSIONS.md`. Before a snapshot goes to the supervisor, check its references and citations: the `audit` skill's check 6 (`py "${CLAUDE_PLUGIN_ROOT}/engine/refcheck.py" run report/versions/FILE.docx --hidden`), which opens every link and reads every cited sentence against its source.
10. **Log it:** a dated line in the draft's `## Changes` ("placed in the report") and in `log/CHANGELOG.md`.

## Edit in Word for the web, and bring it back

The free Word in the browser edits text, comments and tracked changes on any computer. It cannot make or update a caption, a citation or a cross-reference, so it never replaces this engine. `${CLAUDE_PLUGIN_ROOT}/docs/word-for-the-web.md` has every limit; tell the students the ones that touch what they plan to do. The students upload and download the file themselves; never do it for them.

**Out**
1. `WORD check`, so that the copy starts from a sound report. Then `WORD web-out`. It takes a snapshot, makes `report/web/<name>-web.docx` and prints its path. Until the copy is back, every command that changes the report is refused.
2. Tell the students: upload that file to OneDrive and open it in Word for the web; choose styles from the list and never create one; type a citation as the number of an entry already in the list (`[2]`) and a mention as "Figure 1-1"; do not delete a caption, a heading or a reference entry that the text still mentions; leave section breaks and margins alone; leave new captions for Windows. To finish, download the file from the OneDrive file list. Say too that two people typing at the same moment was not tested: safer in different chapters, or one after the other.

**Back**
1. `WORD web-back "FILE"`: read-only, a few minutes on a full report. It writes to `log/checks/` what the text says now, what was lost and the steps to take, in order. Exit code 1 means that something must be put right on the web first.
2. Show the students the changes and go through "Lost on the way" with them. A deleted citation is a question: is the sentence gone too, or does it now stand without its source?
3. After they agree: `WORD web-back "FILE" --take`. It keeps the file as a snapshot, makes it the report and refreshes every number and list in desktop Word. If the report was changed here too, it refuses: compare the two (`WORD compare`), write this side's changes down as `revise` edits, and use `--replace` only after the students agree.
4. Follow the steps it prints: `WORD comments` and `WORD settle` (the `revise` skill, section 2), then `WORD update` if there were tracked changes, `WORD link --dry-run` and `WORD link` (the `revise` skill, section 4), `WORD check`, the pages as PNGs, `WORD snapshot`. Before `link`, check with the students that each typed `[n]` means the source the dry run names.
5. Log it in `log/CHANGELOG.md`.

If the copy was never edited: `WORD web-out --cancel`. If a file was edited online without `web-out`: `WORD web-back "FILE" --base SNAPSHOT`, with the version it was made from.

## Other commands

| Task | Command |
|---|---|
| Is the template unchanged? | `WORD check-template` |
| A report the supervisor sent back: its comments and tracked changes (read-only) | `WORD comments PATH --out .cache/comments.md`; then the `supervisor` skill records them |
| Change text, add or delete paragraphs, change a figure in a chapter already in the report | the `revise` skill: `WORD revise EDITS.yaml [PATH] [--dry-run]` |
| Typed citations, captions or numbers the check reports | the `revise` skill, section 4: `WORD references`, `LIT match`, `WORD link` |
| The title page: fill the placeholders, or list the open ones | `WORD title-page [PATH] [--set ID="TEXT"] [--dry-run]` |
| What changed between two versions | `WORD compare OLD [NEW] [--marked OUT.docx]` |
| What the template asks of a chapter, point by point | `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" checklist --chapter N` |
| Audit only, or link check only | `WORD audit [PATH] [--out FILE]`, `WORD xrefs [PATH] [--out FILE]` |
| Find a paragraph's number | `WORD find "TEXT" [PATH] [--how exact\|startswith\|contains]` |
| Replace one paragraph's text, keeping its style | `WORD replace --index N --expect "OLD TEXT" --text "NEW TEXT" [PATH]` |
| Add a citation after some text | `WORD cite --para N --after "TEXT" KEY [KEY ...] [--path PATH]` (the key must be in the bib) |
| Rebuild the reference list (order of first citation) | `WORD sync-refs [PATH]` |
| Put citation groups in ascending order | `WORD sort-cites [PATH]` |
| Every reference's link, landing page and record, and every cited sentence against its source (read-only; the `audit` skill, check 6) | `py "${CLAUDE_PLUGIN_ROOT}/engine/refcheck.py" run [PATH] --hidden` |
| Set every chapter table to the workspace's table settings (header row, table design, kept whole), for example when the audit reports a table placed by an older kit or the table design changed | `WORD tables [PATH]` |
| Update every field, the contents and the lists | `WORD update [PATH]` |
| PDF of some pages | `WORD pdf OUT.pdf [PATH] --pages 12-15 [--png DIR]` (physical pages, counted from the title page) |

`PATH` defaults to `report/thesis.docx`. Use the same test-copy routine for any of these on the report.

## What the checks cannot judge

The audit and link check prove the report follows the template and that every link inside it resolves (the reference check, `refcheck.py`, opens the links that leave it). They cannot judge how a page looks (always look at the PNGs), whether a figure or table is explained in the text, or whether a cross-reference points to the item the sentence means. Say so when reporting a PASS.
