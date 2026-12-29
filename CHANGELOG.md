# Changelog

All notable changes to this project are listed here, newest first. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## [Unreleased]

## [0.8.0] - 2026-12-29

The report can be edited in the free Word for the web, on any computer, and brought back without losing what Word made. Building and checking it still needs one Windows computer with desktop Word.

### Added

- `word.py web-out` (2026-12-29, D70): takes a snapshot and makes a copy of the report, `report/web/<name>-web.docx`, for the students to edit in Word for the web. While it is out, every command that would change the report is refused, and `kit.py status` says so. `--cancel` gives the copy up, `--again` makes a new one.
- `word.py web-back FILE` (2026-12-29, D70): reads the file that came back and says, without changing anything, what the text says now, which citations, cross-references, caption numbers, pictures, tables and equations are gone, how many citations and numbers were typed, and what to do next. A copy is not taken when the text refers to something deleted, when the number of sections changed, or when the contents or a list is gone. `--take` keeps the file as a snapshot, makes it the report and refreshes every number and list in desktop Word; it refuses when the report changed here too, unless `--replace` is given.
- [`docs/word-for-the-web.md`](docs/word-for-the-web.md) (2026-12-29): what works on the web, every limit found, and what was not tested. It comes from a test on 2026-12-29: the demo report was edited in Word for the web with a free account, brought back, and passed the audit and the link check after the steps the kit prints.
- The `report` skill's section on editing in Word for the web, and the notes on it in `start`, `doctor`, `revise` and `status`.
- Unit tests (`test_webcopy.py`), and self-test group 15: a report saved the way the web editor saves one passes the audit, a copy with a deleted caption is refused, and a good one becomes the report.

### Fixed

- The audit (2026-12-29, D71) no longer takes the template's own captions for the students' text after Word for the web saved the file, and no longer reports a changed symbol in a footer that is switched off in the template and in the report.
- The before-and-after table of `word.py compare` (2026-12-29) keeps the space before words that were added.

### Changed

- The plugin's version is 0.8.0 (2026-12-29).

## [0.7.1] - 2026-12-23

### Fixed

- A reworded phrase in a report with tracked changes is an insertion and a deletion. `word.py comments` now says which ones belong together, and `word.py settle` refuses to accept one and reject the other, which would leave both wordings in the text, or neither (2026-12-23, found in a try of the released 0.7.0). The `revise` skill says how to settle them.

### Changed

- The plugin's version is 0.7.1 (2026-12-23).

## [0.7.0] - 2026-12-23

A report the students already have can now be taken in, brought in line with the template and revised in place, and the pack holds every rule the template's own text gives.

### Added

- The `revise` skill (2026-12-23, D63–D69): for students who bring a Word report written without the kit, and for every note on a chapter already in the report. It says what state the report is in, records the supervisor's notes, settles tracked changes with the students, sets the template's styles, makes typed citations, captions and numbers live, answers the notes with agreed edits, and ends in a before-and-after table to send back. A report that is not built on the template is written out as drafts and placed in a fresh copy of it.
- `word.py intake` (2026-12-23, D63): reads a report, read-only, and says whether it is built on the template, which chapters are written, partly written or not started, what was typed by hand that Word should make, the reference entries and which are never cited, the comments and tracked changes, the open title-page fields, and what to do about it, in order. Written to `log/checks/`.
- `word.py adopt` (2026-12-23, D63): keeps the students' file as a read-only snapshot and makes a copy the workspace's report. It refuses to replace a report that holds work unless told to, and then takes a snapshot of it first. `--keep-only` keeps the snapshot and nothing else.
- `word.py settle` (2026-12-23, D64): accepts or rejects tracked changes by ID, marks comments as resolved, and deletes comments. `word.py comments` now gives each comment and change an ID (`C1`, `T1`), says which comments are resolved, and reads the workspace's report when no file is named.
- `word.py tidy` (2026-12-23, D65): gives the students' own paragraphs the template's styles and takes off fonts, sizes, colours and alignment set by hand, keeping bold, italic, superscript and subscript. The text must read the same afterwards, or nothing is saved.
- `word.py references`, `lit.py match` and `word.py link` (2026-12-23, D66): the first lists the report's reference entries in `sources/report-references.yaml`; the second finds each one's registered record and adds the sure ones to the bib; the third turns typed captions, citations and figure, table, section and chapter numbers into ones Word makes, and writes the reference list from the bib. Every paragraph must read as before apart from its numbers, or nothing is saved. Every paragraph must also cite the same sources as before, and no citation may keep an old number while the list is numbered anew. Numbers typed in footnotes and text boxes are listed with their new value, to change by hand. Citations made by Zotero, Mendeley, EndNote or Word are left alone unless the students hand them over (`--unlink-manager`).
- `word.py revise` (2026-12-23, D67): applies the edits of one YAML file in place: change words, insert or delete paragraphs, give a paragraph a style, replace a figure's picture at the same width, mark a comment as answered. The text is written as it is, without quotes. A sentence never takes its whole paragraph with it unless the edit says so. Each text must be found exactly once; only the words that differ are changed; if anything else changed, nothing is saved. It writes a before-and-after table to `log/checks/`.
- `word.py export` (2026-12-23, D68): writes chapters out of a report as Markdown drafts with their pictures, citations as `[@key]` and cross-references as `[XREF: ...]`, for the claims check, the overlap check and reading, or to move a report into the template.
- `word.py compare` (2026-12-23): what changed between two versions of the report, by section, with the words that differ. A number that only moved is not a change, a citation that now names another source is, and typed numbers that became live are only counted. `--marked` also saves a copy with every difference as a tracked change.
- `word.py title-page` (2026-12-23, D69): fills the title page's placeholders from `thesis.yaml` and `--set`, lists the open ones, and warns when the "Approved By" table runs onto the next page (`--approval-own-page` starts it on its own page, if the supervisor agrees). The placeholders are in the template's profile.
- `kit.py checklist --chapter N` (2026-12-23, D69): what the template asks of a chapter, point by point, from the profile's new `asks:` lists. The `write` and `revise` skills go through it with the students.
- The LIU pack (2026-12-23): rules T17–T22 (each chapter covers what the template asks, the non-technical aspects, the code shown in Chapter 7, the conclusion, no instruction text left, the title page), read again from the template's own text; `asks:` for each chapter, the abstract, the abbreviations and the appendices; and what the guide had shortened or left out in Chapters 4 to 8 and the appendices.
- Unit tests for the text map, the intake, the links, the edits and the comparison (`test_docmap.py`, `test_intake.py`, `test_linker.py`, `test_edits.py`, `test_compare.py`), and two self-test groups: a report written without the kit is taken in, tidied and linked until the audit passes (13), and edited, compared, exported and its title page filled (14).

### Changed

- The audit (2026-12-23) compares the styles' stored definitions first and reads only the styles that differ one property at a time: half a minute instead of several. It also reports open tracked changes, comments left in the file and change tracking left on (section 9), and names `word.py link` when it finds typed numbers.
- The link check (2026-12-23) reports citations, captions and numbers typed by hand, which it cannot follow. Before, a report with only typed citations could look as if it held the template's samples.
- The reference check (2026-12-23) says when a report has citations typed by hand or made by a reference manager, whose sentences it cannot see, and what to run first.
- Rule T7 (2026-12-23) says that the template itself lets authors choose other chapter titles, if the supervisor agrees.
- The skills `start`, `report`, `write`, `audit`, `supervisor` and `status`, the workspace's brief, `kit.py init`, `update` and `status` (2026-12-23) know the `revise` skill, its folder `drafts/edits/` and its files. `status` says when the report is still the empty template and which round of edits was the last.
- The audit (2026-12-23) no longer calls Word's own styles changed when a footnote or a web link brings them in for the first time: the template does not define them, so they are only listed. Styles that came with pasted text are violations when something uses them and one warning when nothing does; `word.py tidy` removes the second kind.
- The audit (2026-12-23) judges a paragraph's font without its equations and footnote marks, which Word gives a look of their own, and reports a superscript or subscript set by hand as something to look at, not as a violation.
- A file that is locked with a password, restricted from editing, marked as final or recommended as read-only is refused at once (2026-12-23), with the menu that unlocks it. Before, Word could wait for an answer in a window nobody sees.
- Word commands say why they refuse in one line instead of a Python traceback (2026-12-23).
- The plugin's version is 0.7.0 (2026-12-23).

### Fixed

- Word took up to 30 seconds to quit after some commands, because Python still held one of its objects (2026-12-23). They are all released first now.
- A command stopped when an earlier run had left the engine's own working copy of the template locked (2026-12-23). It now uses another name.
- Titles with a long dash were not matched with their registered record (2026-12-23).

## [0.6.0] - 2026-12-14

### Added

- The reference check (2026-12-14, D58–D62): `engine/refcheck.py`, with `engine/inventory.py` and `engine/links.py`, and the `audit` skill's new check 6, "The report's references and citations". It reads the report (or a snapshot) through Word, read-only, and checks every entry of its reference list: the entry's text against the bib's, its locator and access date, its link (it opens and lands on the entry's page), its DOI (registered at doi.org), its record (as `lit.py verify` compares it), its arXiv version and licence, its GitHub repository and pinned commit, and whether its source has text. It checks the citations against each other (every entry cited, every citation resolved and showing its entry's number, the order of first citation, ascending groups, no source listed twice). It lists every cited sentence with the numbers and quoted phrases found in its source, with their pages, for a verdict (supported, partly, not supported, not checkable) that is kept in `log/checks/verdicts.yaml` and carries over while the sentence stays the same. Its report, `log/checks/<date>-references-<name>.md`, lists every reference and citation, the correct ones too, and ends with a `RESULT:` line. `refcheck.py report` writes it again without Word or the network, `find` shows where a phrase is in a source, and `merge` adds verdicts written by subagents. A site that refuses automated readers or shows a robot check is marked *BY HAND* for a person to open; the check never works around it.
- `scholar.py` (2026-12-14): `Client.doi_handle()` asks doi.org's handle service where a DOI points, without opening the publisher's page, and `Client.page()` opens a page politely and returns its status, final address, title, text (a PDF's too, page by page), licence link and whether it is a robot check; both are cached like the other services.
- `lit.py` (2026-12-14): `Lit.check_entry()` gives one entry's record and findings, as `verify` reports them, for the reference check to reuse.
- The demo thesis's reference check (2026-12-14): `examples/demo-thesis/log/checks/` holds the report of the check of a report with Chapter 1 placed (5 entries, 14 claims read against their sources, all supported) and its verdicts, which carry over when the demo is tried; the demo's README adds the step.
- `log/checks/` (2026-12-14): `kit.py init` makes it, `kit.py update` adds it to an older workspace, and the brief lists it. `kit.py status` shows the last reference check's result and notes when the report changed since.
- Unit tests for the reference check (`engine/tests/test_refcheck.py`, 24 tests on recorded answers: no network and no Word), and a self-test group (12) that reads the placed test drafts through Word: each entry with its bib key and the bib's text, each citation with its number, sentence, group, bullet and table row, and nothing changed by reading.

### Changed

- The `report`, `supervisor` and `status` skills (2026-12-14) point to the reference check before a report or a snapshot goes to the supervisor; `status` suggests it when the report changed since the last check.
- The README, the design (sections 7, 10, 12 and 14), `AGENTS.md`, the engine's README and the decisions (D58–D62) describe the reference check (2026-12-14).
- `kit.py update` (2026-12-14) notes a brief written before `log/checks/` existed, so `--brief` can bring it up to date.
- `scholar.py` (2026-12-14) keeps a record asked for afresh (the audit always asks again, D27) in the cache, replacing the older answer, so a later run with `--offline` can use it. Before, an offline reference check found no records to compare.
- The README links the kit's page on the MCCE site, and D57 records that the repository lives in the mcce-lab organization, replacing D2 (2026-12-11).
- The plugin's version is 0.6.0 (2026-12-14).

### Fixed

- An arXiv answer with no entry (arXiv's service is sometimes busy and returns an empty feed) was cached, so the entry stayed "not found" until the cache was cleared (2026-12-14, found while testing the reference check). It is no longer cached.
- `ACCESSIBILITY.md` and the engine's README listed Office 2016 or later as a supported Word, while D14 says only Microsoft 365 Word is tested. Both now say which Word is tested and which is untested (2026-12-11).

## [0.5.1] - 2026-12-07

### Added

- `word.py tables` (2026-12-07): sets every chapter table to the workspace's table settings (the header row, the table design, kept whole), leaving the template's own sample tables alone. It brings a report placed with an earlier version up to date, or applies a table design that changed after the tables were placed. The `report` skill lists it. Self-test check 9 covers it.
- Community files (2026-12-07): `CONTRIBUTING.md` (setup, the project rules, keeping real theses out, adding a pack, the checks for each kind of change, and pull requests), `ACCESSIBILITY.md` (what the kit does for an accessible report, the supported environments, the known limits and how to report a barrier), a pull request template with the checks and a privacy checklist, and issue forms for bugs (with the kit version, pack and environment), feature requests and new packs.

### Changed

- The audit (2026-12-07) reports a chapter table whose first row is not marked as its header row, and says that `word.py tables` sets it.
- The plugin's version is 0.5.1 (2026-12-07).
- The README (2026-12-07) describes the released kit: what it is, every skill with what it starts from and gives, installing and updating, other agents, the demo thesis, how it is built, the principles, contributing and the licence, in the format of the other MCCE Lab repositories. It no longer lists work in progress.
- The design's status and its repository layout (section 8), `CLAUDE.md` and `AGENTS.md` (2026-12-07) describe the repository as it is. `presentation` and `defense` wait until the maintainer has been through them in their own thesis.

### Fixed

- A placed table's first row had the template's header style but was not marked as the table's header row in Word ("Repeat as header row"), so screen readers read its cells without the column names, and a table that ran onto a new page lost its header (2026-12-07, found while writing `ACCESSIBILITY.md`). Placing a draft now marks it, and `ACCESSIBILITY.md` no longer lists it as a limit.
- Chapter 7 of the LIU template could not be placed: `place` stopped with "no page break at the end of the chapter", because the template puts an empty paragraph after the chapter's page break (2026-12-07, found by the install test of this release). `place` now finds the break before empty paragraphs, and clears a chapter that the template runs into the next one without a break. A new self-test group (11) places a draft with a table into every chapter of the template and audits the result, so every chapter of a pack is proven placeable.
- The link check (`word.py xrefs`, and so `word.py check`) failed on the template's own example cross-references in Chapter 1, which show "Error!" until the students replace that text. The audit already listed them as expected, so a report could not pass `check` before Chapter 1 was placed (2026-12-07, found by the install test of this release). The link check now lists an "Error!" in the template's unchanged example text as expected, and still reports one anywhere else. Self-test check 5 covers both.

## [0.5.0] - 2026-12-07

### Added

- The plan for v0.5 (2026-12-07), `docs/plan-v0.5.md`: what `experiments` and `figures` make, what already exists, twelve decisions to settle (each with a recommendation), the steps, the demo on synthetic data, the checks, the install test, and two v0.4 follow-ups. Design section 14 gets the 0.5 row; the README and `AGENTS.md` link the plan.
- Decisions D45–D56 (2026-12-07), settled with the plan's recommendations: two skills, `experiments` and `figures`; code in `code/` and data in `data/`, out of git, with a register of hashes and licences; the experiment plan before the runs; one read-only folder per run; every result number traced to a run with a `RUN` marker or a generated table; honesty rules for results; figures made by scripts with a sidecar of their inputs; formats and style from the pack; diagrams by script or drawn; adapted figures credited, and alternative text; `experiments.py` and `figures.py` with light dependencies; the demo's experiment on synthetic data. `design.md` sections 6, 7, 8, 10 and 11 follow them.
- Experiments engine (2026-12-07), `engine/experiments.py` (D46–D50): `plan` (an entry's skeleton in `experiments/plan.md`, with its question, hypothesis, data, split, baselines, methods, metrics, seeds, what it decides on and when it answers the question), `dataset add` (a dataset's source, licence, version, personal data and SHA-256 in `data/datasets.yaml`), `run` (runs the students' command with `THESIS_RUN_DIR`, `THESIS_SEED`, `THESIS_SPLIT`, `THESIS_METHOD` and `THESIS_EXPERIMENT`, and records the command, the code's commit, the data's hashes, the environment, the log and the metrics in one read-only folder per run, a failed run included), `import` (a run made elsewhere, with what is not known marked `unknown`), `exclude` (a run stays, with the reason it does not count), `list`, `table` (a results table from the counted runs, mean ± standard deviation, with a `RUNTABLE` line that says how it was made) and `check`. `check` reports and never edits: every plan field filled in, the data's hashes, every run's record, choices made on the test split, a planned experiment with no runs, and every `[RUN: ...]` marker and results table in the drafts against the runs, at the precision printed.
- Figures engine (2026-12-07), `engine/figures.py` (D51–D54): `style` (`code/figures/thesis.mplstyle` from the pack's figure rules and the template's text width), `make` (writes a script's skeleton first, then runs `code/figures/NAME.py` and records its script and inputs with their hashes in a sidecar, `drafts/figures/NAME.fig.yaml`), `import` (a drawn diagram with its editable source, a photo, a screenshot or an adapted figure, with who drew it, its source and permission), `list` and `check`. `check` reports and never edits: a figure whose script or inputs changed since it was made (stale), a picture with no sidecar or no description, a figure no draft uses, text smaller than the pack's minimum at the width it is placed, a raster below the pack's resolution, and an adapted figure whose caption does not cite its source.
- `engine/requirements-figures.txt` (2026-12-07): matplotlib and numpy, optional (D55). `doctor` lists them as optional and installs them only with `--install --figures`.
- The LIU pack's `figures:` block (2026-12-07): the font, the smallest text size, the resolution and the formats for plots, diagrams and photos; it says the guide sets no figure rules, so these are the kit's defaults. The pack's README describes it.
- Skills (2026-12-07):
  - `experiments`: the plan entry written and agreed before any run; the data registered; runs on the validation split first and on the test split once the choices are fixed, a failed run kept; a results table and every result in a draft traced to its runs; what the numbers mean left to the students.
  - `figures`: the style from the pack; a plot made by a script from the runs; a diagram by script or drawn and imported with its source; an adapted figure credited in its caption; one-sentence descriptions that become the alternative text; `figures.py check` before a draft is placed.
- Unit tests (2026-12-07): `test_experiments.py` (the plan, datasets, runs, tables, markers, the check, claims, placing a draft, the guard) and `test_figures.py` (style, make, import, stale, small text, resolution, citations). 176 tests in all, with no network needed.
- Demo thesis (2026-12-07): a pilot experiment on synthetic data made for the demo (`code/make_synthetic.py`: six fictional devices, attacks injected; no personal data). The plan's E1 compares a principal-component detector with a byte threshold; ten recorded runs, four on validation (one failed and kept) and six on test over three seeds; the choice of components recorded under the plan's Changes. Excerpts of Chapters 6 and 7 with a results table made from the runs, `[RUN: ...]` markers and two places left for the students; two figures made by scripts and the Chapter 1 drawing brought in again. `experiments.py check`, `figures.py check` and `lit.py claims` pass on it.
- Install test (2026-12-07). The plugin was updated from 0.4.0 to 0.5.0 from GitHub, then run headless.
  - Round 1, `/thesis:start` on a new workspace, then `/thesis:experiments` with a given classifier script and its synthetic data: the dataset registered with its hash, the plan entry written before the runs, k chosen on the validation split, a run with an impossible k kept as failed, both methods run on the test split with three seeds, a results table and a Chapter 7 section with every result traced to its run, and the interpretation left to the students (`experiments.py check`: PASS). It exposed one gap, fixed below: a metric in backticks in the Method field taken for a method.
  - Round 2, `/thesis:figures`: a plot of the test results made from the runs, and a drawn diagram imported with its draw.io source. A run was then excluded with its reason; `figures.py check` reported the plot stale, and the plot, the table and the text were brought up to date. It exposed one bug, fixed below: the drafts' README read as a draft.
  - Round 3, `/thesis:status` on a workspace made by 0.4.0: `kit.py update` added the new folders and files, set the version and rewrote the brief, keeping the old one; status then reported the workspace and changed nothing else without asking.
  - After the fixes, the plugin was installed again from GitHub, and both checks passed on the round-two workspace, with a metric in backticks in its Method field.

### Changed

- The workspace (2026-12-07): `init` makes `code/figures/`, `data/` (out of git, except `data/datasets.yaml`), `experiments/plan.md` and `experiments/runs/`; the brief lists `/thesis:experiments` and `/thesis:figures` and says every result number comes from a recorded run. `update` adds them to an older workspace. `status` reports the plan, the runs and the figures; `progress` and the supervisor's checks count them; a planned experiment with no counted run is an open item.
- `lit.py claims` (2026-12-07) counts a number with a `[RUN: ...]` marker, or in a generated results table, as traced to a recorded run, not as an uncited number.
- `place_draft` (2026-12-07) drops the `[RUN: ...]` markers and keeps their numbers, refuses a draft with an open `[AUTHORS: ...]` place, and sets a picture's alternative text from its sidecar's description.
- The guard hook (2026-12-07) keeps recorded runs read-only (`experiments/runs/<run>/`).
- The skills `write`, `report`, `audit`, `supervisor`, `status`, `start`, `progress` and `doctor` (2026-12-07) follow results and figures: a result number needs its run, a figure its sidecar, and `report` runs `figures.py check` before it places a draft.
- `start` (2026-12-07) says that `kit.py update --brief` rewrites an older workspace's brief.
- Self-test check 9 (2026-12-07) also covers a dropped `RUN` marker and the alternative text from a sidecar. The self-test prints each result as it comes, even into a redirected log, with each group's time and the total, so a long run can be followed and a slow group found.
- The README's install section (2026-12-07) says how to update the plugin and an older workspace.
- The plugin's version is 0.5.0, and its description names experiments and figures (2026-12-07).

### Fixed

- The text in the demo's Chapter 1 drawing was 6.4 pt where it is placed, below the pack's 8 pt; the new `figures.py check` found it (2026-12-07). The drawing was enlarged and brought in again.
- A metric or a dataset named in backticks in a plan's Method or Baselines field was taken for a method with no runs (2026-12-07, found by the install test). `experiments.py` now reads as methods only the names that are not the entry's metrics or datasets.
- `figures.py check` read the workspace's `drafts/README.md`, the kit's guide to the draft format, as a draft, and reported its example figure as missing (2026-12-07, found by the install test). `figures.py` and `experiments.py` now skip it, as the other engines do.
- On Windows, a run's log and metrics and a figure's SVG were written with CRLF line endings, which Git turns into LF on checkout, so a figure's recorded hashes would no longer match in a clone (2026-12-07). Runs are now stored with LF, and the figures engine hashes text files without regard to line endings.

## [0.4.0] - 2026-12-07

### Added

- The plan for v0.4 (2026-12-07), `docs/plan-v0.4.md`: what `supervisor` and `progress` make, what already exists, eight decisions to settle (each with a recommendation), the steps, the demo, the checks, the install test, and the v0.3 follow-ups folded in. The README, `AGENTS.md` and design section 14 link to it.
- Decisions D37–D44 (2026-12-07), settled with the plan's recommendations: the skill is named `supervisor`; one record per exchange with the supervisor in `log/meetings/`; rules with a scope, a check and a history; questions in `log/questions.md`; `engine/supervisor.py` and `word.py comments`; progress from logged facts; the kit never sends anything; `kit.py update` for older workspaces. `design.md` sections 6, 7, 8, 10 and 11 follow them.
- Supervisor engine (2026-12-07), `engine/supervisor.py` (D38–D41): `new` (a record's skeleton in `log/meetings/`), `rule add|replace|withdraw`, `apply` (a rule's `thesis.yaml` setting, keeping the file's comments), `rules --for SKILL`, `question add|asked|answer|drop`, `open`, `keep` (a returned file, read-only, with its SHA-256 in the record) and `check`. `check` reports and never edits: the records' fields and links, every rule's scope, check, source and history, the settings against `thesis.yaml`, the questions, the kept files' hashes, and the weekly summaries' sections and evidence.
- `kit.py progress` and `kit.py update` (2026-12-07). `progress` prints one week's facts, each with its evidence: the workspace log, git commits with their authors, the drafts' change lists, searches, snapshots, records, rules, questions and actions; `--write` makes `log/progress/YYYY-Www.md` in the pack's sections (D42). `update` adds what a newer kit makes to an older workspace and the rules' new columns, keeping every row; it rewrites the brief or sets `kit_version` only when asked (D44).
- `word.py comments` (2026-12-07): a returned Word file's comments and tracked changes, with the heading each sits under and its page, read through Word without changing the file (D41). Self-test check 10 covers it.
- Skills (2026-12-07):
  - `supervisor`: after an exchange (typed notes, a photo transcribed for the students to confirm, a transcript, an email, a returned file), one record, and each decision proposed as a rule (with the skills it applies to and how it is checked), an answered or new question, or nothing, each added only after the students agree; a rule that would change the template stops and becomes a question. Before an exchange: what changed, the open questions and actions, the snapshot to send and a draft message the students send themselves.
  - `progress`: the week's summary from the logged facts, every Done item with its evidence, no hours and no judgement of who did more; it doubles as the next meeting's agenda.
- The LIU pack's `progress:` block and rule P10 (2026-12-07): weekly meetings and weekly progress at 30% of CENG695A, from the public guide; the summary's sections are the kit's default.
- Unit tests (2026-12-07): `test_supervisor.py` (records, rules, settings, questions, kept files, progress, `update`, the guard); `test_kit.py` checks the new workspace files. 144 tests in all, with no network needed.
- Demo thesis (2026-12-07): the supervisor layer, run on the fictional exchanges. Three records (the first meeting, the proposal sent, and the proposal returned with comments), rules S1–S6 (S3 replaced by S6, and S5 a table-design setting that `apply` writes to `thesis.yaml`), questions Q1–Q3, and the weekly summary `log/progress/2026-W49.md` with evidence on every item. `supervisor.py check` passes on it.
- Install test (2026-12-07): the plugin was updated from 0.3.0 to 0.4.0 from GitHub, then run headless on new workspaces. `/thesis:supervisor` turned meeting notes and an email into two records, three rules with their scope and check, and the table design applied; a margins request (a template change) became a question and was not applied. `/thesis:progress` wrote the week's summary with evidence on every item. `kit.py update` brought a workspace made by 0.3.0 up to date and kept its rows. The third run exposed one gap, fixed below.

### Changed

- The workspace (2026-12-07): `init` makes `rules/supervisor.md` and `rules/project.md` with the columns ID, Rule, Applies to, Check, Source and Status (D39), `log/questions.md` (D40), `log/meetings/README.md` (the record format, D38) and `log/progress/`; the brief lists `/thesis:supervisor` and `/thesis:progress`, and says the kit never sends a message. `status` reports the last exchange, the active rules, the open questions and actions, a setting that does not match its rule, and the summaries, and suggests `kit.py update` for an older workspace.
- Every skill reads the rules meant for it with `supervisor.py rules --for SKILL` (2026-12-07): `write`, `report` (which stops when a setting does not match its rule, and shows the rules checked by people with the pages), `literature`, `ideate`, `proposal`, `audit` and `progress`.
- The guard hook (2026-12-07) also keeps the files the supervisor sent back read-only (`log/meetings/<record>/`).
- `start` (2026-12-07) looks at files with the agent's file tools rather than the shell, so its first steps work under restricted permissions, and names the supervisor and progress skills.
- The README (2026-12-07) says plainly that `npx skills add` installs the skills without `engine/`, so the engine-backed skills need the plugin install.
- The repository moved from `KhaledSaeed18/agentic-thesis-kit` to the `mcce-lab` organization (2026-12-07), with the other MCCE projects. GitHub redirects the old path, so an installed plugin keeps updating, but the install commands are now `claude plugin marketplace add mcce-lab/agentic-thesis-kit` and `npx skills add mcce-lab/agentic-thesis-kit`. The plugin's homepage and repository, the engines' User-Agent and the changelog's links follow.
- The plugin's version is 0.4.0, and its description names the supervisor's feedback and weekly progress (2026-12-07).

### Fixed

- Author names kept a leading title ("Dr. Jane Roe"), which then showed in reference lists. `records.py` drops Dr. and Prof. from a person's name, but not from an organisation's (2026-12-07); the ideas engine also drops it from older catalogue rows.
- `kit.py update` left an older brief (`AGENTS.md`) in place without saying so, so an agent in an updated workspace did not learn the new skills. It now says when the brief predates the kit's skills and that `--brief` rewrites it, keeping the old one in `.cache/`; `status` suggests the same (2026-12-07).

## [0.3.0] - 2026-12-06

### Added

- Install test (2026-12-06). The plugin was installed from GitHub and run headless on a new workspace.
  - Round 1, `/thesis:start` with the entry "nothing", then `/thesis:ideate` from the interest "IoT security": the workspace started at the stage `ideate`; 15 logged searches, three candidates scored with evidence, three one-page summaries, no choice recorded, as asked (`ideas.py check`: PASS). It exposed one bug, fixed below: an option in backticks taken for a search never run.
  - Round 2, `/thesis:proposal` on the candidate ranked first: the choice recorded, seven sources included with notes, a first gap, three research questions and the proposal (`verify`: 7 OK; `claims`: 19 of 19 numbers found; `check-notes` and `ideas.py check`: PASS; the stage and the title unchanged). The agent worked around two problems, both fixed below: a relative path from a subfolder, and a shell loop to start the notes.
  - After the fixes, the plugin was updated from 0.2.0 to 0.3.0. The fixed commands were run again from `notes/`, and `/thesis:status` reported the workspace and changed nothing.
- The plan for v0.3 (2026-12-06), `docs/plan-v0.3.md`: what `ideate` and `proposal` make, what the pack already gives, six decisions to settle (each with a recommendation), the steps, the demo, the checks and the install test.
- Decisions D29–D34 (2026-12-06), settled with the plan's recommendations: ideas live in `ideas/` (`candidates.md` and one-page summaries); the novelty check runs through `lit.py`, and the kit never calls a topic novel; the pack's topic checks are scored with evidence and the students choose; the proposal is `drafts/proposal.md` in the pack's sections; `engine/ideas.py` makes and checks the ideas and the proposal; the stage moves only with the students' agreement. `design.md` sections 7, 8, 10 and 11 follow them.
- Ideas engine (2026-12-06), `engine/ideas.py` (D33): `new`, `summary`, `choose`, `proposal`, `refs` and `check`. It writes skeletons of the topic candidates, their one-page summaries and the proposal from the pack, records the students' choice, makes a Markdown file's reference list from the bib (or the catalogue, for papers that are only candidates), and checks it all: every field filled in, every pack check scored with evidence, every paper named in the catalogue, every novelty search in the search log, no claim that a topic is novel, the pack's sections, two to four research questions, and reference lists that match their citations. It reports and never edits.
- Skills (2026-12-06):
  - `ideate`: the starting point (a program course or an interest, and the students' own ideas), five to eight rough ideas cut to three to five, two or three logged searches per candidate, its data, baseline and gap added to the catalogue as candidates, each pack check scored with evidence, a ranking, one-page summaries of the shortlist with the most cited recent papers, and the students' choice.
  - `proposal`: a chosen topic (or the students' own idea, checked like a candidate), its first sources included with notes and a first gap, two to four research questions agreed with the students, `drafts/proposal.md` in the pack's sections with a generated reference list, then `verify`, `claims`, the overlap check and `ideas.py check`. It can bring in a proposal the students already wrote (Markdown, PDF or Word) and check its sources and numbers.
- Unit tests (2026-12-06): `test_ideas.py` (the ideas engine on the LIU pack) and `test_kit.py` (`init` and `status`); 120 tests in all.
- Decision D35 (2026-12-06): a number that names a part of a document is not a claim.
- Decision D36 (2026-12-06): a search sorted by citations or date looks in titles and abstracts.
- Demo thesis (2026-12-06): `ideate` and `proposal` run on it from the interest "IoT security". `ideas/candidates.md` holds three candidates, each scored against the pack's five checks with evidence, a ranking and the fictional students' choice; `ideas/` holds the three one-page summaries, each with the ten most cited papers of 2022–2026 on its topic and a generated reference list; `drafts/proposal.md` is the proposal, citing only the seven checked sources. Ten new searches are logged, and the 33 works the candidates name are catalogue candidates. `ideas.py check`: PASS; `claims` on the proposal: 18 of 18 numbers found; `verify`: 7 OK. The demo test in `test_ideas.py` now runs.

### Changed

- The LIU pack (2026-12-06): `topic:` gets `shortlist`, `summary` and `most_cited`, from the guide's first-meeting steps; a new `proposal:` block says the program names no proposal document and gives the kit's default sections; `rules.md` gets P8 (what the first meeting needs) and P9 (the topic checks), and P5 is now scored by `ideate`.
- `kit.py` (2026-12-06): `init` writes `ideas/README.md` (the format of the candidates); the workspace brief lists `/thesis:ideate` and `/thesis:proposal`, and describes `ideas/` and `drafts/proposal.md`; `drafts/README.md` describes the proposal; `status` shows the candidates, the choice and the proposal.
- `claims.py` and `place_draft.py` (2026-12-06): a draft's text ends at `## References` as well. `lit.py claims` no longer reports a number that names a part of a document ("Chapters 1 to 5", "Table 3") as a number without a citation, and no longer looks it up in the sources (D35).
- The workspace has a new path, `ideas` (2026-12-06).
- The plugin (2026-12-06): version 0.3.0; its description, and the marketplace's, name the topic and the proposal.
- `lit.py search` (2026-12-06): with `--sort cited` or `--sort recent` it matches titles and abstracts only, since a full-text match sorted by citations listed famous works off the topic (D36). The new `--in titles|abstracts|all` chooses; the search log records it.
- Skills (2026-12-06): `start` sends the entry "nothing" to `/thesis:ideate` and "idea" to `/thesis:proposal`; `status` says what is next at the stages `ideate` and `proposal`; `literature` takes its research questions from the proposal; `report` never places the proposal. The README lists the new commands.

### Fixed

- Citation keys (2026-12-06): when a record gives an author's whole name in one field (a Crossref record put "Dr.", the given name and the family name in the family field), the key now starts with the family name, without the title. An organisation's name is kept whole. Found in the v0.3 demo.
- File paths (2026-12-06): `ideas.py refs`, `lit.py claims`, `import-bib` and `import-pdfs`, and `word.py`'s draft and document paths read a relative path from the workspace's root when the current folder does not hold it. In the install test, the agent's shell was left in `notes/`, and `ideas.py refs drafts/proposal.md` found no file.
- `lit.py note` (2026-12-06) takes several keys, so an agent starts every note in one command instead of a shell loop (which the install test's permissions blocked).
- `ideas.py check` (2026-12-06): an option in backticks in a candidate's novelty searches (`--in titles`) is no longer taken for a search never run, and a whole command (`lit.py search "WORDS" --sort cited`) names its words. Found in the v0.3 install test.
- `lit.py verify` (2026-12-06): its cross-check of the drafts no longer reads `drafts/README.md`, whose examples cite keys a student's bib may lack, or HTML comments, such as the proposal skeleton's note on `[@key]` citations. Both were reported as keys missing from the bib. Found in the v0.3 demo.

## [0.2.0] - 2026-12-06

### Added

- Install test (2026-12-06), in two rounds. The plugin was installed from GitHub at 0.2.0 and run headless on a workspace made by 0.1.
  - Round 1, `/thesis:literature`: it brought the bib's five sources into the catalogue under three subjects, fetched the open copies, checked the notes and wrote a gap list and a survey report (`verify`: 5 OK; `check-notes`: PASS). It also exposed the bugs fixed below. A wrong page split led the agent to "correct" a right page in a note to a wrong one. `fetch` downloaded duplicates. And there was no simple way to look up a page.
  - Round 2, after the fixes, `/thesis:audit` on the same workspace: it refreshed the old text with `lit.py text`, found the wrong page from round 1 and reported it with the right one (p. 1098), and changed no file (`verify`: 5 OK; `claims` on Chapter 1: 27 of 27 numbers found; `check-notes`: PASS).
- Literature engine (2026-12-06), `engine/lit.py`, with the modules `scholar.py` (the scholarly services), `records.py` (records, keys and BibTeX), `catalogue.py`, `papers.py` (text from PDFs and Europe PMC) and `claims.py` (the number and notes checks).
  - Commands: `search`, `add`, `exclude`, `fetch`, `text`, `list`, `note`, `read`, `check-notes`, `verify`, `claims`, `coverage`, `import-bib`, `import-pdfs` and `budget`.
  - Records: every bib entry is written from the source's registered record (Crossref, DataCite, doi.org or arXiv). The bib is append-only, and a key never changes. A preprint whose published version is known is cited as the published version. A retracted work is recorded as excluded.
  - Downloads: only legal open-access copies. When a publisher refuses scripts, the text comes from Europe PMC, and the papers to download in a browser are listed with the path to save each one to.
  - The catalogue (`sources/catalogue.csv`) holds every source considered, with its status and reason. Every search is logged in `sources/searches.md`.
  - Checks: `verify` compares each entry with its record and cross-checks the drafts, the bib and the catalogue. `claims` finds every number of a cited sentence in the cited sources' text or notes, with its page. `check-notes` checks the notes and the gap list. `coverage` lists the works the sources share and the most cited works that cite them. Every check reports and never edits, and writes its report to `.cache/audit/`.
  - Services: answers are cached, so a repeated command costs nothing. OpenAlex's free daily budget is shown after each command. No personal data is sent. The optional key is read only from `OPENALEX_API_KEY`, and the kit never asks for one on a student's behalf.
- Skills (2026-12-06):
  - `literature`: scope, search, screen, include, fetch, notes, gap list, survey report, check and hand-over.
  - `audit`: the sources, the numbers, the claims, the notes and the coverage. It reports only.
- Unit tests (2026-12-06): `engine/tests/`, 87 tests, run with `py -m unittest discover -s engine/tests`. A fake network (`litfake.py`) answers with trimmed real records (`fixtures/lit/`), so the tests need no Internet.
- Demo literature pass (2026-12-06), `examples/demo-thesis/`. The `literature` skill was run on the demo topic, live:
  - the catalogue: 7 included, 4 candidates, 3 excluded;
  - the search log;
  - two new sources, DÏoT and Realguard, each with a note;
  - a gap list with three gaps, each citing the facts it rests on;
  - a survey report.
  - Every entry matches its record. The notes and the gap list pass `check-notes`. Every number in Chapter 1 and the survey is found in its cited source.
- Decisions D23–D28 (2026-12-06): the scholarly services and what is sent to them; the catalogue and the search log; bib entries from registered records; legal copies only; the audit reports and never edits; notes hold numbered facts and the gap list cites them.

### Changed

- `kit.py` (2026-12-06):
  - `status` counts PDFs in subject folders and shows the catalogue's counts, the notes and the gap list.
  - `init` writes `notes/README.md`, and the workspace brief describes the catalogue, the search log, the papers and the notes.
- The workspace has three new paths (2026-12-06): `catalogue`, `searches` and `notes`.
- `bib.py` (2026-12-06):
  - Books, chapters, reports and theses get their own IEEE formats; a technical report no longer formats as a web page.
  - Editions read as ordinals (2nd ed.).
  - Crossref's "Proceedings 2018 ..." is abbreviated to "Proc." like "Proceedings of the".
- `pdftext.py` separates pages with a form feed, so a match can be traced to its page (2026-12-06).
- The `literature` and `audit` skills look up pages with `lit.py read`, and file the sources of a mixed bib with `add KEY --subject S` after one import (2026-12-06). Only the engine writes the catalogue and the search log.
- The `write`, `status` and `start` skills point to the `literature` and `audit` skills (2026-12-06). A new source is added with `lit.py add`, and a draft's numbers are checked with `lit.py claims`.

### Fixed

- `coverage` no longer drops a shared reference that OpenAlex's list filter leaves out: it looks the work up by its ID (2026-12-06).
- `list` no longer asks for the PDF or text of a dataset (2026-12-06).
- A test fixture's name was in upper case while the tests asked for lower case, so it was found only on a case-insensitive disk (2026-12-06).
- Text from a PDF whose figures contain control characters had extra page breaks. The Mirai paper's 19 pages became 41, so every later page number was wrong. Control characters inside a page now become spaces, in `papers.py` and in `pdftext.py` (2026-12-06).
- `lit.py text` kept any text file newer than its PDF, so text made by an older kit (v0.1's `pdftext.py` wrote no page breaks) or by the split above never got page numbers. It now extracts again any text whose page count differs from its PDF's, and the `audit` skill runs it first (2026-12-06).
- `fetch` downloaded a paper again when the students already had it under `sources/papers/` in another folder. It now uses their copy where it is, never moves it, and extracts its text (2026-12-06).

## [0.1.0] - 2026-12-06

### Added

- Install test (2026-12-06): the plugin was installed from GitHub (`claude plugin marketplace add` and `claude plugin install`) and run headless in a fresh folder. `/thesis:start` made the workspace. `/thesis:report` placed the demo's Chapter 1 through a test copy, with the audit and the link check passing on the copy and on the report, then ran the overlap check, saved a snapshot and logged it. The hook blocked a write into the template copy, a `.docx` written as text, a delete and an unlock, and let a normal note through. This meets v0.1's "done when".

- Plugin icon (2026-12-06): `.claude-plugin/icon.png`, made from `assets/brand/thesis-icon.svg`. It follows the MCCE site's icon (same tile, cross and palette), with a page as its hub and a spark in the corner; `assets/brand/README.md` describes the family (D22). The icon also heads the README. `claude plugin validate .` no longer warns about a missing icon.

- Word engine (2026-12-06), `engine/`: ported file by file from the maintainer's earlier work and cleaned. Every style, caption format, chapter title, list title and the template's hash now come from the pack's profile; built-in styles are found by Word's built-in style constants; paths and report settings come from the workspace's `thesis.yaml` (`workspace.py`). It places Markdown chapter drafts (`place_draft.py`), keeps citations and the reference list as Word cross-references (`refs.py`, `bib.py`, IEEE), audits a report against the template (`audit.py`), checks every link (`xrefs.py`), exports PDF pages (now also one chapter's, `pdf --chapter N`) and saves read-only snapshots (`word.py`). `selftest.py` runs nine groups of checks on copies of a pack's template, with two real papers (`tests/selftest.bib`) and two test drafts; `requirements.txt` and `README.md` document it.

- `engine/kit.py` (2026-12-06): `doctor` (Windows, Python, packages, Word, Git; installs only with `--install`), `packs`, `init` (creates a workspace and never overwrites a file) and `status`.

- Skills (2026-12-06): `start`, `doctor`, `status`, `write` (with `pdftext.py` and `overlap_check.py`, made generic) and `report`, in the Agent Skills format. A PreToolUse hook (`hooks/guard.py`) keeps the template copy and the snapshots read-only and Word files out of text editing.

- Demo thesis (2026-12-06), `examples/demo-thesis/`: a fictional thesis on lightweight intrusion detection for home IoT networks, with five real, checked sources, a note per source, a Chapter 1 draft with a figure and a table, and invented supervisor rules. The PDFs stay out of git. On Windows, following the skills, its Chapter 1 was placed in the LIU template and passes the audit and the link check.

- Decisions D16–D21 (2026-12-06): references as the template's numbered list with Word cross-references, IEEE only in v0.1; a supervisor's table design is a workspace setting; the workspace keeps a read-only template copy; the engine runs with `py`, not `py -I`; the workspace module is named `start`; Word sessions release every document object before Word quits.

- LIU MCCE pack (2026-12-06), `packs/liu-mcce/`: the CCE 2025–2026 Word template, copied byte for byte (SHA-256 `94b7903b…ad3bcd`); its profile (`profile.yaml`: styles, built-in styles by Word's constants, caption formats, chapters, lists, self-test anchors), read from the template through Word, read-only; a guide to the template (`guide.md`), with no thesis's personal values and no supervisor's decisions; the program (`pack.yaml`) and its rules with IDs (`rules.md`), taken only from the public MCCE thesis guide; and a README on where the template comes from and how to replace it.

- Plugin skeleton (2026-12-06): `.claude-plugin/plugin.json` (plugin `thesis`, version 0.1.0) and `.claude-plugin/marketplace.json` (marketplace `agentic-thesis-kit`, with this repository's root as its one plugin, `"source": "./"`). `claude plugin validate .` passes; its remaining warnings are the missing icon and the root `CLAUDE.md`, which is meant for contributors, not for the plugin.

- Decisions D11–D15 (2026-12-06): students install the kit and do not clone it; the plugin is named `thesis`; the Python engine ships inside the plugin; Word is tested on one machine first; a fictional demo thesis and public sources for the LIU pack. `docs/design.md` section 8 now describes how a student installs and uses the kit.

- Project started (2026-12-06): README, Apache-2.0 licence and NOTICE, the agent brief (`AGENTS.md`, `CLAUDE.md`), the design (`docs/design.md`), the decision log (`docs/decisions.md`), and a leak check that runs before every push (`scripts/leak_check.py`, `.githooks/pre-push`).

### Changed

- The `report` skill now says to write each engine command out in full, one command per call (2026-12-06). In the install test, an agent put the command in a shell variable, which permission checks cannot see through.

### Fixed

- A Python reference to a document from a Word session that had quit made the next session crash or hang. `WordSession` now detaches every document it handed out before it quits Word (D21).

[Unreleased]: https://github.com/mcce-lab/agentic-thesis-kit/compare/v0.5.1...HEAD
[0.5.1]: https://github.com/mcce-lab/agentic-thesis-kit/compare/v0.5.0...v0.5.1
[0.5.0]: https://github.com/mcce-lab/agentic-thesis-kit/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/mcce-lab/agentic-thesis-kit/compare/v0.3.0...v0.4.0
[0.3.0]: https://github.com/mcce-lab/agentic-thesis-kit/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/mcce-lab/agentic-thesis-kit/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/mcce-lab/agentic-thesis-kit/releases/tag/v0.1.0
