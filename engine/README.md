# The engine

Python helpers behind the skills. A student never needs to run them by hand.

- **The Word engine** drives the installed desktop Microsoft Word through COM (pywin32), so that a thesis report is built inside the university's own Word template. The `report` skill calls it.
- **The literature engine** (`lit.py`) finds, checks, files and reads the sources, and checks the drafts' numbers against them. The `literature` and `audit` skills call it. It is described [below](#the-literature-engine).
- **The ideas engine** (`ideas.py`) makes and checks the topic candidates and the proposal. The `ideate` and `proposal` skills call it. It is described [below](#the-ideas-engine).
- **The supervisor engine** (`supervisor.py`) keeps the records of every exchange with the supervisor, the rules and the questions, and gathers a week's facts. The `supervisor` and `progress` skills call it, and every skill reads its rules through it. It is described [below](#the-supervisor-engine).
- **The experiments and figures engines** (`experiments.py`, `figures.py`) keep the experiment plan, the datasets and one read-only record per run, make results tables, make figures from scripts with a record of their inputs, and check that every result and figure in the drafts matches what it came from. The `experiments` and `figures` skills call them. They are described [below](#the-experiments-and-figures-engines).
- **The reference check** (`refcheck.py`) reads the report's reference list and citations through Word, read-only, then checks every entry's link, landing page and record, and lists every cited sentence with what its source says, for a verdict that carries over between checks. The `audit` skill calls it. It is described [below](#the-reference-check).

The rest of this section is about the Word engine.

**They never touch a `.docx` file's internals.** Every change is made by Word itself, through its object model (styles, ranges, fields, Find, export), as through Word's menus. The only file-level operation is a plain byte copy (a test copy, or the workspace's copy of the template).

**Nothing in here is specific to one university.** Style names, caption formats, chapter titles, list titles and the template's hash come from the pack's template profile (`packs/<pack>/templates/<id>/profile.yaml`). Paths and report settings come from the workspace's `thesis.yaml`. Built-in Word styles are found by Word's built-in style constants, so the engine works in any Word display language.

## Requirements

- Windows with desktop Microsoft Word: tested with Microsoft 365; Office 2016 or later is untested (D14).
- Python 3.11 or later, run as `py`. Install the packages once:
  `py -m pip install --user -r engine/requirements.txt`
- Run the engine with plain `py`, **not** `py -I`: isolated mode hides the user's site-packages, where pywin32 is installed.

## Safety built in

- **The template never changes.** Every run checks the SHA-256 of the pack's template, and of the workspace's read-only copy, against the profile, before and after. It stops if either differs. The helpers refuse to open the template or a snapshot for editing, or to save over one.
- **Our own Word instance.** Each run starts a new Word process (`DispatchEx`), records its process ID and quits only that process. The student's own Word windows are never touched. Alerts are off in that instance, so no dialog can block it.
- **No half-saved files.** `edit()` saves only when the whole block succeeds. On any error the document is closed without saving.
- **Lock files.** A document is not opened for editing while a `~$` lock file sits next to it (it may be open in Word). Close it first.
- **A copy on the web.** While a copy is out (`web-out`), the workspace's report is not opened for editing. `report/web/out.yaml` records it.
- **Placed chapters are Word's.** Placing a draft replaces a chapter only while it still holds the template's sample content. After that, changes are made in Word (or deliberately, with `--replace-placed`, on a test copy first).

## Files

| File | What it is |
|---|---|
| `workspace.py` | Finds the workspace (`thesis.yaml`), loads the pack and the template profile, resolves style names in an open document. `for_pack()` gives a project with no workspace, for the self-test |
| `wordlib.py` | The library: `check_template`, `make_test_copy`, `WordSession`, `edit`, `find_paragraphs`, `replace_paragraph_text`, `apply_table_settings`, `update_all`, `field_errors`, `export_pdf`, `pdf_pages_to_png` |
| `word.py` | The command line (below) |
| `bib.py` | Reads the workspace's `.bib` and formats entries in the citation style (IEEE in v0.1) |
| `refs.py` | Citations and the reference list: a numbered `references` list with a `ref_<key>` bookmark per entry, and citations as cross-references to those numbers. Syncs the list in order of first citation and sorts citation groups |
| `place_draft.py` | Places a Markdown chapter draft into the report (see its docstring for the markers) |
| `audit.py` | The read-only audit against the template (below) |
| `xrefs.py` | The read-only link check (below) |
| `webcopy.py` | A copy for Word for the web and its way back: what changed, what was lost, what was typed (D70, [`docs/word-for-the-web.md`](../docs/word-for-the-web.md)) |
| `docmap.py` | A document's text as Word shows it, with every character's position, its fields, the outline, and what was typed by hand where Word should make a field. The files below read through it |
| `intake.py` | `intake`, `adopt`, `export` and `title-page` |
| `linker.py` | `references`, `tidy` and `link` |
| `edits.py` | `revise` and `settle`; the format of an edits file is in its docstring |
| `compare.py` | `compare` |
| `selftest.py` | Checks on copies of a pack's template; run after any change here, and for every new template |
| `tests/` | The self-test's bibliography (two real papers), figure and test drafts; the unit tests (`test_*.py`) and their recorded service answers (`fixtures/lit/`) |
| `inventory.py`, `links.py`, `refcheck.py` | The reference check (below) |

## Commands

Run them from inside a thesis workspace, or pass `--workspace PATH`. `PATH` defaults to the workspace's report (`report/thesis.docx`).

```powershell
py engine/word.py check-template
py engine/word.py test-copy NAME [--from PATH]          # byte copy into .cache/word-tests/
py engine/word.py find "TEXT" [PATH] [--how exact|startswith|contains]
py engine/word.py replace --index N --expect "OLD" --text "NEW" [PATH]
py engine/word.py update [PATH]                         # every field, the contents and the lists; save
py engine/word.py place DRAFT --chapter N [PATH] [--replace-placed] [--dry-run]
py engine/word.py cite --para N --after "TEXT" KEY [KEY ...] [--path PATH]
py engine/word.py sync-refs [PATH]                      # the list in order of first citation, then update
py engine/word.py tables [PATH]                         # chapter tables: header row, table design, kept whole
py engine/word.py sort-cites [PATH]                     # every citation group ascending, then update
py engine/word.py audit [PATH] [--out FILE]
py engine/word.py xrefs [PATH] [--out FILE]
py engine/word.py check [PATH]                          # audit and link check; both must pass
py engine/word.py pdf OUT.pdf [PATH] [--pages 3-5 | --chapter N] [--png DIR]
py engine/word.py text OUT.txt [PATH]                   # the main text, read-only (overlap check)
py engine/word.py comments [FILE] [--out FILE]          # comments and tracked changes, read-only
py engine/word.py snapshot --label ch1 [--note "..."]   # a read-only copy in report/versions/
py engine/word.py web-out [--again | --cancel]          # a copy to edit in Word for the web; the report waits
py engine/word.py web-back FILE [--base OLD] [--take [--replace]] [--out FILE]   # what came back; make it the report
py engine/selftest.py --pack PACK [--template ID] [--hidden] [--only 1,9]
```

For a report the students already have (the `revise` skill, D63–D68):

```powershell
py engine/word.py intake [FILE] [--out FILE]            # its state and what to do, in order; read-only
py engine/word.py adopt FILE [--replace | --keep-only]  # a read-only snapshot, and a copy as the report
py engine/word.py settle [PATH] [--accept T1,T3|all] [--reject T2|all] [--resolve C1|all] [--delete-comments C1|resolved|all]
py engine/word.py tidy [PATH] [--dry-run]               # the template's styles; hand-made formatting off
py engine/word.py references [PATH]                     # its reference entries -> sources/report-references.yaml
py engine/lit.py match [N ...] [--add] [--subject S]    # each entry's registered record; the sure ones into the bib
py engine/word.py link [PATH] [--dry-run] [--only captions|citations|numbers] [--skip IDS] [--unlink-manager]
py engine/word.py revise EDITS.yaml [PATH] [--dry-run] [--out FILE]
py engine/word.py export [PATH] --chapter N|all [--out DIR]     # chapters as Markdown drafts; read-only
py engine/word.py title-page [PATH] [--set ID=TEXT] [--dry-run] [--approval-own-page]
py engine/word.py compare OLD [NEW] [--out FILE] [--marked OUT.docx]
```

`settle`, `tidy`, `link` and `revise` each compare the whole text before and after, and save only if nothing changed that should not have. All but `settle` refuse to run while a tracked change is open (D64).

Put `--hidden` before the command (`word.py --hidden check`) to run without showing the Word window. `pdf --pages` counts physical pages from the title page, not the printed page numbers.

## The audit

`audit.py` opens the document and a fresh copy of the template, both read-only, and prints a report. It changes nothing. Exit code 1 means at least one violation.

It aligns the document's paragraphs with the template's (by style and text, with field codes rather than results) and classes each one: **template** (unchanged sample text, counted, not checked), **edited** (a template paragraph whose text was replaced in place), **ours** (new) and **generated** (the contents and the lists, Word's own output).

| Section | Checks |
|---|---|
| 1 | Every style's definition, styles added or removed, page setup, headers and footers, document settings |
| 2 | Each new or edited paragraph uses a style the profile allows; the profile's `never` styles are named with the reason |
| 3–4 | The profile's justified styles are justified; no direct paragraph or font formatting on top of the style (bold and italic are warnings). Keeping a table's caption and rows together is allowed when the workspace keeps tables whole |
| 4b | Chapter tables follow the workspace's table settings: the first row marked as the header row, kept whole, and the optional table design (if not: `tables`) |
| 5 | The heading outline with Word's numbers, skipped levels, typed heading numbers, headings in capitals, fake headings |
| 6 | Highlighted text: expected in unchanged template placeholders, a violation in new text |
| 7 | Fields showing "Error!": the template's own expected ones are listed as expected |
| 8 | New captions have a SEQ field; no typed figure, table, section, chapter or citation numbers |
| 9 | Tracked changes still open, comments left in the file, change tracking left on (warnings) |

It cannot judge how pages look (export a PDF and look), whether a figure is explained in the text, or whether a cross-reference points to the right item.

## The link check (`xrefs`)

`xrefs.py` opens the document read-only and checks, for the whole document:

1. Every cross-reference and citation points to a bookmark that exists and shows what its target shows now ("Chapter 4", "1.4.2", "Figure 1-1", "[3]"). No field shows "Error!".
2. Every figure and table caption is referred to at least once (the template's own sample captions are expected).
3. Every reference entry is cited, and the list is in order of first citation (if not: `sync-refs`).
4. The table of contents and the lists of figures and tables match the headings and captions.
5. Every citation group is in ascending order (if not: `sort-cites`).
6. No citation, caption or number is typed by hand, which it could not follow (if so: `link`).

It also prints which chapter refers to which, for a review by eye. It changes nothing.

## Things Word does that the engine works around

- Paragraph indices shift after any insertion: look paragraphs up again by text after changing the document.
- Read text with field codes (`TextRetrievalMode.IncludeFieldCodes`) when comparing, so updating fields does not change the result.
- A new paragraph can inherit a placeholder's highlight, and after a heading Word starts a Normal paragraph: both are reset.
- A heading's `_Ref` bookmark starts at the heading's first character: insert before deleting, never the other way round.
- A cross-reference finds its caption or heading by a hidden bookmark that starts with it. A paragraph put in right before stretches that bookmark, and the reference then shows the new text: `edits.bookmarks_kept` puts the bookmark back on its own words.
- Smart Cut and Paste deletes a space next to a deleted field: it is off in our instance while citation groups are re-inserted.
- Bookmark names compare without case.

## The literature engine

`lit.py` works in a workspace (the folder with `thesis.yaml`) and needs no Word, so it runs on any system with Python. It uses the standard library for the network and PyMuPDF for PDF text.

| File | What it is |
|---|---|
| `scholar.py` | The client for OpenAlex, Crossref, DataCite, doi.org, arXiv and Europe PMC: caching in `.cache/scholar/`, a polite pace per service, retries, the OpenAlex budget, PDF downloads that keep only PDFs (D23, D26); for the reference check, a DOI's registered link and a page's status, title, text and licence, with robot checks recognised (D60) |
| `records.py` | One record shape from every service; bib keys; BibTeX entries written from a record; the comparison of a bib entry with its record (D25, D27) |
| `catalogue.py` | `sources/catalogue.csv`: every source considered, with its status and reason (D24) |
| `papers.py` | The text of a PDF, with a form feed between pages (and only there: control characters inside a page become spaces); Europe PMC's full text; the DOIs and arXiv IDs on a paper's first pages |
| `claims.py` | The numbers in a draft's cited sentences, looked up in the cited sources' text and notes; the notes' and the gap list's checks (D27, D28). A number that names a part of a document ("Chapters 1 to 5", "Table 3") is not a claim (D35), and a draft's text ends at `## References` |
| `lit.py` | The command line (below) |

```powershell
py engine/lit.py search "WORDS" [--years 2018-2026] [--type T] [--oa] [-n 25] [--sort cited|recent] [--in titles|abstracts|all] [--abstracts]
py engine/lit.py add ID [ID ...] --subject S --why W [--candidate] [--preprint]
py engine/lit.py exclude KEY|ID [...] --why W
py engine/lit.py fetch [KEY ...]                    # legal open-access copies, and their text
py engine/lit.py text [KEY ...] [--force]           # text of the PDFs in sources/papers/
py engine/lit.py list [--status included|candidate|excluded]
py engine/lit.py note KEY [KEY ...]                 # start notes/KEY.md for each; never overwrites
py engine/lit.py read KEY [--page N] [--find TEXT]  # one page, or where a phrase is (its page)
py engine/lit.py check-notes                        # the notes and notes/gaps.md
py engine/lit.py verify [KEY ...]                   # the audit of the bib; never edits
py engine/lit.py claims DRAFT [--verbose]           # the numbers of a draft against the sources
py engine/lit.py coverage [-n 15]
py engine/lit.py import-bib FILE [--subject S]      # then file each: add KEY --subject S
py engine/lit.py import-pdfs FOLDER --subject S
py engine/lit.py budget
```

`ID` is a DOI, an arXiv ID (`arXiv:1802.09089`), an OpenAlex work ID (`W2748868501`) or a PMCID. `--offline` (before the command) uses only cached answers. Exit code 0 means done, 1 something to check (listed), 2 the command could not run.

No personal data is sent: the User-Agent names the kit, never a person or an email address. A student who needs a larger OpenAlex budget sets their own key in the environment variable `OPENALEX_API_KEY`.

## The ideas engine

`ideas.py` makes and checks the topic candidates, their one-page summaries and the proposal (D29–D33). It needs no network and no Word: the papers and searches it checks were found and logged by `lit.py`. The sections, the topic checks, the shortlist and the paper list come from the pack (`topic:` and `proposal:` in `pack.yaml`), with defaults for a pack that has none.

```powershell
py engine/ideas.py new "TITLE" [--interest TEXT]   # a candidate's skeleton in ideas/candidates.md
py engine/ideas.py summary C1                     # its one-page summary, ideas/<title>.md
py engine/ideas.py choose C1                      # the students' choice, and a line in log/CHANGELOG.md
py engine/ideas.py proposal [--title TEXT]        # drafts/proposal.md in the pack's sections
py engine/ideas.py refs FILE [--write]            # the reference list of a Markdown file's [@key] citations
py engine/ideas.py check                          # the candidates, summaries and proposal; never edits
```

`new`, `summary` and `proposal` never overwrite a file. `refs --write` replaces only the file's `## References` section, from the bib (or the catalogue, for a paper that is only a candidate). `check` finds, for each candidate: every field filled in, every pack check scored met, unclear or not met with its evidence, every paper named (`[@key]`, a DOI, an arXiv ID, an OpenAlex ID) in the catalogue, every novelty search in the search log, and no claim that the topic is novel; for each summary: the pack's sections, about one page, the most cited papers, a reference list that matches; for the proposal: the pack's sections, two to four research questions (RQ1, RQ2, ...), every citation in the bib and a reference list that matches. It writes its report to `.cache/audit/ideas_DATE.md`.

## The supervisor engine

`supervisor.py` keeps the supervisor layer of a workspace (D38–D41): one record per exchange in `log/meetings/`, the rules in `rules/supervisor.md` and `rules/project.md` (ID, rule, the skills it applies to, how it is checked, its source, its status), and the questions in `log/questions.md`. It needs no network and no Word.

```powershell
py engine/supervisor.py new "TITLE" --channel meeting|email|message|voice|comments|sent [--date D] [--who T] [--reviewed T] [--notes-from T]
py engine/supervisor.py rule add "TEXT" --applies write,report --check people --source RECORD [--project]
py engine/supervisor.py rule replace S3 "TEXT" --source RECORD [--applies ...] [--check ...]
py engine/supervisor.py rule withdraw S3 --source RECORD
py engine/supervisor.py apply S7                     # a rule's thesis.yaml setting, after the students agree
py engine/supervisor.py rules [--for SKILL]          # the active rules a skill follows; settings checked
py engine/supervisor.py question add "TEXT"          # then: asked Q1 RECORD, answer Q1 RECORD [--rule S7], drop Q1
py engine/supervisor.py open                         # open questions and actions not done
py engine/supervisor.py keep FILE RECORD             # a returned file, read-only, its SHA-256 in the record
py engine/supervisor.py check                        # records, rules, questions, summaries; never edits
py engine/kit.py progress [--week 2026-W49] [--write]   # a week's facts with their evidence (D42)
py engine/kit.py update [--dry-run] [--brief] [--set-version]   # an older workspace brought up to date (D44)
```

A rule's check is `people`, a kit check (`audit`, `xrefs`, `claims`, `verify`, `check-notes`, `ideas check`), or a setting with its value (`report.table_design.style = Grid Table 4 - Accent 1`); `check` reports a setting that `thesis.yaml` does not match. A rule is never deleted: `replace` and `withdraw` mark it, and IDs are never reused. `check` also finds a record point that names a missing rule or question, a rule whose record has no point naming it, a kept file whose SHA-256 changed, and a progress summary with a section unwritten or a Done item without evidence.

## The experiments and figures engines

`experiments.py` keeps a workspace's experiments (D46–D50): the plan in `experiments/plan.md`, written before the runs; the datasets in `data/datasets.yaml` (source, licence, files' SHA-256, personal data or not; the data itself stays out of git); and one read-only folder per run in `experiments/runs/` (`run.yaml`, `metrics.json`, `log.txt`). `figures.py` makes and checks the figures (D51–D54). Both need only PyYAML: no network, no Word, and no matplotlib (only the students' figure scripts use it).

```powershell
py engine/experiments.py plan "TITLE" [--question RQ1]
py engine/experiments.py dataset add NAME data/FILE ... --source T --licence T --personal yes|no [--version V] [--get T]
py engine/experiments.py run E1 --method pca --seed 0 --split validation -- py code/train.py   # writes metrics.json into $THESIS_RUN_DIR
py engine/experiments.py import E1 --method pca --seed 0 --metrics FILE [--where T] [--commit SHA] [--command T]
py engine/experiments.py exclude RUN --reason T      # never deleted
py engine/experiments.py runs [E1]
py engine/experiments.py table E1 --metrics f1,precision [--split test] [--digits 3] [--id 7-1] [--caption T]
py engine/experiments.py check                       # the plan, datasets, runs, and every result in the drafts
py engine/figures.py style                           # code/figures/thesis.mplstyle from the pack and the template
py engine/figures.py make NAME [--inputs GLOB ...] [--kind plot|diagram|adapted] [--description T]
py engine/figures.py import FILE --name NAME --kind diagram --description T [--source EDITABLE] [--drawn-by T] [--replace]
py engine/figures.py list
py engine/figures.py check                           # stale, unrecorded, blurry, small text, uncredited, unused
```

A result in a draft names its run: `0.91 [RUN: E1/pca f1 mean]` (also `std`, `min`, `max`, `n`; `E1/pca@validation` for another split; or one run's folder name). A table made by `table` keeps its `<!-- RUNTABLE: ... -->` line, so `check` recomputes every cell. `check` compares each printed number with the runs at its printed precision. `claims.py` counts these results as traced, and `place_draft.py` drops the markers and keeps the numbers. A figure's sidecar `drafts/figures/NAME.fig.yaml` records its kind, description (the picture's alternative text in Word), script and inputs with their SHA-256, or its editable source; `check` reports a figure whose script, inputs or source changed since it was made.

## The reference check

`refcheck.py` checks what a reader of the report will see: every entry of its reference list and every citation in its text, tables and captions (D58–D62). It reads the report once, through Word and read-only; everything after that needs no Word, so a run can be written again from its saved data (`report`). It changes nothing in the report, the bib or the drafts.

| File | What it is |
|---|---|
| `inventory.py` | Reads the report through Word, read-only: each entry with its number, bookmark, bib key, text and links; each citation with the number it shows, its chapter and section, its sentence (a table's citation gets its row, with the column names), and the other sources cited with it (D59) |
| `links.py` | Checks each entry: its text against the bib's, its locator and access date, its link (it opens, and lands on a page with the entry's title), its DOI (doi.org, without opening the publisher's page), its record (through `lit.py`'s comparison), its arXiv version and licence, its GitHub repository and commit, and whether its source has text in the workspace (D60) |
| `refcheck.py` | The command line, the claims (a sentence and one source it cites, with a fingerprint), the checks of the citations against each other, the verdicts and the report (D61, D62) |

```powershell
py engine/refcheck.py run [PATH] [--only KEY,KEY] [--refresh] [--offline] [--hidden]
py engine/refcheck.py report [PATH]                  # again, from the last run and the verdicts: no Word, no network
py engine/refcheck.py find KEY "PATTERN" [...]       # where a phrase or number is in a source, with its page
py engine/refcheck.py merge FILE [FILE ...]          # verdicts from filled-in copies of the run's todo.yaml
```

`PATH` is the report (the default) or a snapshot. A run keeps its data in `.cache/refcheck/<name>/`: `inventory.json`, `links.json`, `claims.json`, `worksheet.md` (every claim with the numbers and quoted phrases found in its source, with their pages, and its note's facts), `todo.yaml` (the claims with no verdict) and `text/` (the pages it opened, for a source with no text in the workspace). The report of the check, `log/checks/<date>-references-<name>.md`, lists everything, the correct items too, and ends with `RESULT: PASS` or `RESULT: ATTENTION: N item(s)`. Exit code 0 means nothing needs attention, 1 something does, 2 the check could not run.

- **Verdicts carry over.** A claim's verdict (supported, partly, not supported, not checkable; where; a short paraphrase of the evidence; a note and a severity) is kept in `log/checks/verdicts.yaml` under the claim's fingerprint: the bib key and a hash of the sentence without its citation numbers. Renumbered citations keep their verdicts; a changed sentence is read again. `merge` refuses an incomplete verdict.
- **What a script cannot open, a person does.** A site that refuses an automated reader (HTTP 401, 403, 429, 503) or shows a robot check is marked *BY HAND*, never worked around. The person's result goes under `links:` in the same file, and the next report uses it.
- **Polite and cached.** Pages and records go through `scholar.py`, with its pace per service and its cache. A page that opened, or is gone, is kept; a refusal or a robot check is asked again next time. `--offline` uses only the cache.

## Tests

The unit tests need no network and no Word. They run on recorded answers from the real services (public metadata, trimmed: no abstracts and no reference lists).

```powershell
py -m unittest discover -s engine/tests
```

The Word engine has its own self-test on copies of a pack's template (`selftest.py`, above); run both after a change.
