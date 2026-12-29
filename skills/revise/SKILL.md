---
name: revise
description: Take in a thesis report the students already have, and answer their supervisor's notes on it, in a workspace made by agentic-thesis-kit (Windows with desktop Word). Use when students bring a Word report to fix or improve ("we wrote up to Chapter 4", "our doctor sent notes", "fix my report", "apply these comments", "accept the tracked changes", "make my citations and captions automatic", "what changed since the last version"), and for any change to a chapter that is already in the report. Says what state the report is in, turns typed citations, captions and numbers into ones Word keeps up to date, applies agreed edits in place, and gives a before-and-after table for the supervisor. Never changes the original file, and never applies an edit the students did not agree to.
---

# Revise a report

The kit's folder is `${CLAUDE_PLUGIN_ROOT}`. This skill uses `py "${CLAUDE_PLUGIN_ROOT}/engine/word.py"` (written `WORD` below), `py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py"` (`LIT`) and `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py"` (`KIT`). Run them with plain `py`, never `py -I`, from inside the workspace. Write each command out in full, one per call; add `--hidden` right after `word.py`. A Word command takes from ten seconds to two minutes on a full report.

## Rules that are never broken

1. **The students' file stays as it came.** `WORD adopt` copies it; nothing ever writes to the original.
2. **The report changes only through `WORD`,** and only while it is closed in Word. Never open, unzip or rewrite a `.docx` any other way.
3. **Test copy first.** Run each changing command with `--dry-run`, then on a test copy, show the result, and only after the students agree run it on `report/thesis.docx`.
4. **The students decide what the text says.** Propose an edit with its reason. A note that asks for something only they know (a result, a reason for a choice, a decision) is a question to them, never text you make up.
5. **No invented sources or numbers.** A new citation is a key in the bib, added with `LIT add` from its record. A new number has its source or its run.
6. **Edit what the note asks for.** Do not rewrite sentences nobody questioned; list other problems you see separately.

A report that the kit sent out to Word for the web (`WORD web-out`) comes back with `WORD web-back`, in the `report` skill, not with `adopt`. A report that the students wrote in Word for the web without the kit is taken in here like any other.

## 1. Take the report in

First read the rules: `py "${CLAUDE_PLUGIN_ROOT}/engine/supervisor.py" rules --for report`, and the same with `--for write`.

1. Ask for the file (`.docx`) and which version it is: the one with the supervisor's comments, or a later one. If the comments are in one file and the newest text in another, the newest text is the report, and the other goes in as a returned file (section 2).
2. `WORD intake "PATH"`: read-only. It says whether the report is built on the template, which chapters are written, what was typed by hand, the references, the comments and tracked changes, and **what to do, in order**. It is written to `log/checks/`. Show the students a short version.
3. - **Built on the template:** `WORD adopt "PATH"`. It keeps the file as a read-only snapshot (`as-received`) and makes a copy the workspace's report. If the report already holds work it refuses; ask before using `--replace`, which takes a snapshot of that work first.
   - **Not built on the template:** follow section 7 instead of 3 and 4.

## 2. Write down the notes

1. `WORD comments --out .cache/comments.md` lists every comment as `C1`, `C2`, ... and every tracked change as `T1`, `T2`, ..., with its heading, page and text. Notes also come as an email, a photo, a marked PDF or the students' memory.
2. Record them with the `supervisor` skill (section 1): one record per exchange, in the supervisor's own words. A note that holds for the whole thesis ("write in the present tense", "every figure needs a source") becomes a rule, so that later chapters follow it too.
3. Sort the notes with the students into: **wording** (you propose the text), **content** (needs a source, a figure or a new paragraph), **theirs** (a decision or a result only they have), and **to ask** (unclear, or it would change the template: a question for the supervisor).

**Tracked changes** come next, because every later command refuses to run while one is open. Go through them with the students: `WORD settle --accept T1,T3 --reject T2` (or `--accept all`). A reworded phrase is an insertion **and** a deletion ("one change of wording with T5"): accept both for the new words, reject both for the old ones. The IDs are the ones `comments` printed; list them again after settling some.

## 3. Bring the formatting in line

On a test copy first (`WORD test-copy tidy_try --from report/thesis.docx`), then on the report:

1. `WORD tidy --dry-run`, then `WORD tidy`: the students' paragraphs get the template's styles (Body, bullets, figures, table cells), hand-made fonts, sizes, colours and alignment come off, and bold and italic stay. Styles that came along with pasted text and are used nowhere are removed. The text does not change. The template's own text is left alone.
2. Read what it lists as "left for the students": a short bold line that looks like a heading, a numbered list. Settle each with an edit in section 5 (`style: ..., as: heading 2`).

## 4. Make citations, captions and numbers live

A typed `[3]` or `Figure 3.2` does not move when something is added before it, and no check can follow it.

1. `WORD references`: lists the report's reference entries in `sources/report-references.yaml`, with how often each is cited, the ones never cited, listed twice, or cited but missing.
2. `LIT match`: finds each entry's registered record. *Sure* ones: `LIT match --add` puts them in the bib with a checked entry. *To check* ones: show the students both, and add the right one with `LIT match N --add`. *Not found*: search for it (`LIT search "TITLE"`). A web page, a standard or a book may have no record: write its bib entry by hand from the page itself and put its key in the YAML file. **A work nobody can find may not exist: tell the students at once;** it cannot stay cited.
3. `WORD link --dry-run`: every caption, citation and number it will convert, with an ID (`c3`, `x4`), and what it is not sure of. A citation that cannot become live (`u1`) stops it, because the list is numbered anew and the old number would name another source: correct it in the report first. `--skip c3` leaves out only what is no citation (an index, an interval). An entry nobody cites leaves the reference list: ask first whether they meant to cite it.
4. `WORD link` on the test copy, then on the report. It saves only if every paragraph still reads the same apart from its numbers. Entries are renumbered in the order they are first cited, so numbers change: say so.
5. Settle what it left: `(Author, year)` citations and unclear references become edits in section 5. Numbers typed in a footnote or a text box are never changed: `link` says what each one is now, and the students correct it in Word at once.

**Zotero, Mendeley, EndNote or Word's own citations:** `link` leaves them alone and says so. Typed citations next to them stay typed too, because a report has one reference list. Ask the students. Keeping their program is fine: they then add citations only with it, and the kit's reference checks do not see them. Handing them to the kit is `WORD link --unlink-manager`; it cannot be undone in that file, so do it on the test copy first.

## 5. Answer the notes with edits

Write the agreed edits in one file per round, `drafts/edits/YYYY-MM-DD-NAME.yaml`:

```yaml
- id: C1                          # the comment, rule or question it answers
  why: grammar
  find: The method are fast enough          # words of one paragraph, found exactly once
  with: The method is fast enough
- id: C3
  why: the note asks for a number and its source
  in: "1.1"                       # only in this section, when the words repeat
  find: Attacks grow each year.
  with: In one laboratory, 33 attacks were run against 105 devices [@neto2023ciciot2023].
- insert after: The autoencoder learns normal traffic only.
  text: |
    A new paragraph in the draft format, as [XREF: Figure 3-1] shows.

    ### 3.1.2 A New Section
- find: Our work is better than all previous works.
  with:                           # nothing: only these words go
- delete: The whole text of a paragraph that is not needed.
- style: Machine Learning
  as: heading 2                   # body, bullet, heading 2, heading 3, heading 4, figure
- picture: Figure 3-1             # a new picture, at the same width
  file: drafts/figures/network.png
- done: C4                        # answered without an edit
  why: the title stays; the template fixes it
```

Write each text as it is, without quotes, even when it holds a colon or a bracket; a `#` comment needs two spaces before it. `insert before` works like `insert after`; both can name a heading by its whole text; `delete` removes whole paragraphs: it wants the paragraph's whole text, or a few of its words with `whole paragraph: yes`, or `to:` with words of the last one to go. New text follows the `write` skill: from sources, in plain words, every claim checked, never copied. Long new sections are written as a draft with that skill first, then pasted under `text:`.

1. **Read the chapter against what it must hold:** `KIT checklist --chapter N` prints the template's points. Answer each with the students. A point that is missing becomes an edit or a task for them.
2. `WORD revise FILE.yaml --dry-run`: every edit is found, or refused with the reason (text not found, or found more than once: add `in:` or more words). Show the students the before and after of each.
3. On a test copy: `WORD revise FILE.yaml .cache/word-tests/NAME.docx`, then `WORD check` on it, then its pages (`WORD pdf ... --png DIR`): open every PNG of the chapters that changed.
4. After their go, the same on the report. It writes a **before-and-after table** to `log/checks/DATE-edits-NAME.md`, which can go to the supervisor, and marks the comments named by `id` and `done` as resolved.

Only the words that differ are changed. An equation in the paragraph stays as it is when `with` repeats it (`x`, not a formula); to change the equation itself, the students do it in Word. If a paragraph does not read as asked afterwards, or another one changed, nothing is saved.

## 6. Finish the round

1. `WORD check`: fix every violation. `WORD tables` sets the header row and page breaks of the tables.
2. **References:** the `audit` skill's check 6 on the report: every link, every record, every cited sentence against its source.
3. **Claims in the text:** `WORD export --chapter N` writes the chapter as Markdown in `.cache/export/`; then `LIT claims .cache/export/chN.md` finds each number in its source, and the `write` skill's overlap check finds copied wording. The export is for reading and checking: the chapter stays in Word.
4. **Title page:** `WORD title-page --dry-run` lists the open placeholders; fill them with `--set ID="TEXT"`.
5. `WORD snapshot --label LABEL --note "..."`, and a dated line in `log/CHANGELOG.md`.
6. For the supervisor: the `supervisor` skill (section 2) drafts the message. Useful with it: the before-and-after table, and `WORD compare report/versions/OLD.docx --marked .cache/changes.docx`, a copy with every difference since the old version as a tracked change. Comments that are answered stay in the file, resolved, until the students want them out (`WORD settle --delete-comments resolved`; `all` before the final version).
7. Tell the students what was changed, what is left, which notes wait for them or for the supervisor, and what no check could judge.

## 7. A report that is not built on the template

Its chapters move into a fresh copy of the template; nothing is converted in place.

1. `WORD adopt "PATH" --keep-only` keeps the original as a read-only snapshot. Write down its notes (section 2) with `WORD comments "PATH"`. The students accept or reject tracked changes in Word, in a copy.
2. `WORD references "PATH"`, then `LIT match` and `LIT match --add` (section 4, steps 1 and 2).
3. `WORD export "PATH" --chapter all --out drafts`: one draft per chapter with its pictures, `[@key]` where the source is in the bib. It lists what needs a hand: equations, merged tables, pictures without captions.
4. Go through each draft with the students, answer the notes in the draft itself, and make its figures ones the `figures` skill knows. Rename the file to `chN_<name>.md`.
5. Place, check and snapshot each chapter with the `report` skill.

## What the checks cannot judge

They prove that nothing was lost, that the numbers and links are live, and that the format follows the template. They cannot tell whether an edit satisfies the note: read the note and the new text together, and let the students decide.
