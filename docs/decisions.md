# Decisions

Settled decisions, with their date and reason. A decision is never rewritten: a later one replaces it and says so.

## D1. Name: agentic-thesis-kit (2026-12-06)

Descriptive rather than a made-up brand. A name check on 2026-12-06 found it free on GitHub, npm, PyPI and .com, with no repository of the same name. Two other names were dropped because projects with the same purpose already use them: `thesis-agent-kit` (two small repositories) and `thesis-workbench` (several, one with over 600 stars; the .com is taken). The plugin can carry a shorter name for its commands (section 15 of `design.md`).

## D2. A personal project, one maintainer for now (2026-12-06)

The repository lives on the owner's personal GitHub account. Contributions are welcome later; there is no co-maintainer for now.

## D3. Licence: Apache-2.0 (2026-12-06)

It covers everything written for the kit: code, skills and documentation.
- Anyone who redistributes the kit must keep the `NOTICE` file, so attribution survives forks, for example a fork made for another university.
- Contributions come in under the same licence by default, and the licence includes a patent grant.
- Copyleft (GPL) was not chosen: it would discourage departments from adapting the kit, and it is hard to apply to instruction files.
- A university template shipped in a pack is not covered; `NOTICE` says so.

## D4. A generic core, with universities in packs (2026-12-06)

The kit contains nothing specific to one university. Each university or program is a pack under `packs/`. The first pack is LIU's MCCE program. A new template, or another university, means a new or updated pack, not a change to the kit.

## D5. The LIU pack ships the current template (2026-12-06)

The CCE 2025–2026 Word template is included in the LIU pack, unchanged, with a note on where it comes from and how to replace it.

## D6. Windows first (2026-12-06)

The report module drives desktop Microsoft Word on Windows. macOS is discussed later. (Since 2026-12-29 the report can be edited in Word for the web, on any computer: D70.)

## D7. The kit and the student's thesis stay apart (2026-12-06)

The kit is installed and updated. A student's material lives in a workspace that the kit creates and never overwrites. Updating the kit never touches a student's work.

## D8. Agent Skills format, Claude Code first (2026-12-06)

The modules are skills in the open Agent Skills format, so other agents can use them. Claude Code hooks and subagents are added on top as optional layers.

## D9. Nothing personal reaches this repository (2026-12-06)

- The repository was started from scratch, not forked, so no private history comes with it. Code brought in from elsewhere is copied file by file and cleaned.
- It stays private until the first leak check passes, then becomes public.
- A leak check (`scripts/leak_check.py`) runs before every push through `.githooks/pre-push`. It reads its patterns from `local/denylist.txt`, which is gitignored: a list of the terms to protect, kept in the public repository, would itself reveal them.
- Examples and tests use a fictional demo thesis.

## D10. Word is changed only through Word (2026-12-06)

The report module works through Word's object model (COM), never by editing a `.docx` file's internals, and never changes a template. This keeps Word's own fields, captions, cross-references and lists correct.

## D11. Students install the kit; they do not clone it (2026-12-06)

A student installs the kit once as a Claude Code plugin from this repository's marketplace, then works in a separate folder of their own (the workspace, D7). Cloning mixes the kit with the thesis: every update becomes a merge conflict, and a thesis can end up in a public fork. Cloning is for contributors only. Other agents get the same skills with `npx skills add mcce-lab/agentic-thesis-kit`. The student flow is in `design.md`, section 8.

## D12. The plugin is named `thesis` (2026-12-06)

Commands read `/thesis:start`, `/thesis:status`, `/thesis:write` and so on; the install id is `thesis@agentic-thesis-kit`. Short and obvious for students.

## D13. The Python engine ships inside the plugin (2026-12-06)

For v0.1 the engine lives in the plugin, so students install nothing beyond the Python packages that `doctor` installs after asking. A PyPI package comes later only if a real need appears.

## D14. Word support is tested on one machine first (2026-12-06)

v0.1 is built and tested on the maintainer's desktop Microsoft 365 Word on Windows. Other Word versions are listed as untested until someone tests them.

## D15. A fictional demo thesis, and public sources for the LIU pack (2026-12-06)

- Tests and examples use a fictional thesis on lightweight intrusion detection for home IoT networks, under `examples/demo-thesis/`.
- The LIU pack's course facts (CENG695A and CENG695B: parts, deliverables, grading) come from the public thesis guide on the MCCE site, not from private course files.
- Code is ported file by file from the maintainer's own earlier work and cleaned (D9).

## D16. References: the template's numbered list and Word cross-references, IEEE only in v0.1 (2026-12-06)

The reference list is the template's own `references` paragraphs, one per cited source, each holding a bookmark `ref_<bibkey>`; its text is generated from the workspace's `.bib`, never typed. A citation is a Word cross-reference to that bookmark's paragraph number (`REF ref_<key> \n \h`), so Word renumbers every citation when the list changes. The list is kept in order of first citation, and citation groups in ascending order. Word's Source Manager is not used: its list uses a style the template does not have and lists every source in the document, cited or not. v0.1 formats entries in IEEE only, the LIU pack's style; other styles (through CSL files) come later.

## D17. A supervisor's table design is a workspace setting (2026-12-06)

A pack describes only what the university's template defines. A table design one supervisor asks for (a Word table style, its options, colours) is not the template's, so it lives in the workspace's `thesis.yaml` under `report: table_design`, empty by default (the template's sample table look). Keeping tables whole on one page (`report: keep_tables_whole`) is on by default, because it changes only page breaks, never how a table looks.

## D18. The workspace keeps a read-only copy of the template (2026-12-06)

`start` copies the pack's template byte for byte into `report/template/template.docx`, read-only, and makes the working report `report/thesis.docx` from the same bytes. The engine checks both against the profile's SHA-256 before and after every run, and audits the report against the copy. A workspace stays checkable even if the kit is updated or moved.

## D19. The engine runs with `py`, not `py -I` (2026-12-06)

Python's isolated mode hides the user's site-packages, where `doctor` installs pywin32 and the other packages. Engine scripts run with plain `py` and add their own folder to Python's path. The repository's leak check still runs with `py -I`, because it needs only the standard library.

## D20. The workspace module is named `start` (2026-12-06)

The design's `init` module is the `start` skill, so the command reads `/thesis:start`, which says what a student does. `engine/kit.py init` is the script behind it.

## D21. Word sessions release every document object before Word quits (2026-12-06)

A Python reference to a document from a Word session that had quit made the next Word session crash or hang (found by the self-test). `WordSession` now detaches every document object it handed out, and collects unreachable COM objects, before it quits Word. A caller that keeps such an object gets a Python error instead of a crash.

## D22. The plugin icon joins the MCCE site's icon family (2026-12-06)

The kit's icon keeps the MCCE site's frame: the cream tile, the ink outline, the four-node cross and its palette. It changes only the hub, to an orange page (the thesis), and adds a yellow spark in the top-right corner (the agents). Related projects can share the frame and change only their hub and corner mark, so they read as one family; `assets/brand/README.md` gives the rules. Chosen from four drawn options (a page hub alone, the MCCE icon with a badge, this one, and an ink page) because it stays closest to the MCCE icon while still being clearly its own at 32 px.

## D23. Scholarly services, and what the kit sends them (2026-12-06)

The literature commands ask open scholarly services, never a search engine or a site that needs a login:
- **OpenAlex** for searching, open-access copies, citation links and retraction flags.
- The DOI's **registration agency** for the record of truth: Crossref's REST API for Crossref DOIs, DataCite's for DataCite DOIs (datasets, Zenodo), doi.org's CSL JSON for any other agency.
- **arXiv's API** for preprints, and **Europe PMC** for full text that a publisher's site refuses to scripts.

Unpaywall and Semantic Scholar are not used: Unpaywall requires an email address with every call, and OpenAlex already holds the same open-access data. No personal data leaves the machine: a generic User-Agent names the kit and its repository, never a student or an email address. Every answer is cached in the workspace (`.cache/scholar/`), so asking again is free and works offline. OpenAlex gives each network address a small free daily budget (US$0.10 on 2026-12-06: about 100 searches; one work by its DOI or ID costs nothing). The commands show what is left, and a student who needs more puts a free key in the environment variable `OPENALEX_API_KEY`, never in a workspace file. The kit never creates the key: getting it means giving OpenAlex an email address, which is the student's choice.

## D24. A catalogue of every source considered (2026-12-06)

`sources/catalogue.csv` has one row per source the students considered, with its status (`candidate`, `included` or `excluded`), its subject, one line on why it was kept or left out, and the date and service it was checked against. `sources/searches.md` logs each search: the date, the words, the filters and the number of results. Together they let a committee see how the sources were found, and let anyone repeat the search. The CSV is UTF-8 with a byte-order mark, so Excel shows letters correctly.

## D25. Bib entries are written from registered records (2026-12-06)

`literature` writes a bib entry only from the record the identifier resolves to (D23), never from a model's memory or a PDF's first page. The key is the first author's family name, the year and the first word of the title that is not a stop word (`mirsky2018kitsune`), with a letter added on a clash. The bib is append-only: an entry already there (same key, DOI, arXiv ID or title) is never rewritten, because drafts and the report cite its key. A preprint whose published version is known is added as the published version, keeping the arXiv ID so its open copy can still be fetched.

## D26. Only legal open-access copies are downloaded (2026-12-06)

`fetch` downloads a paper only from an open copy that a service lists: the publisher's open-access PDF, arXiv, or Europe PMC's full text. A refusal (HTTP 401 or 403), a sign-in or robot-check page, or a file that is not a PDF is reported with the paper's landing page, so the student downloads it in a browser or through the library. The kit never works around a refusal. Papers are filed as `sources/papers/<subject>/<key>.pdf`. Their text goes to `.cache/papers_text/<key>.txt`, with a form feed between pages, so a number found in the text can be traced to its page.

## D27. The audit reports; it never edits (2026-12-06)

`audit` checks each bib entry against its record (title, authors, year, venue, type, volume and pages), flags retracted works and preprints that have a published version, and finds an entry without an identifier by its title. It checks every number in a cited sentence against the cited sources' text and notes, gives the page where it was found, and lists what it could not check. It also says how much of the field the set covers: works that many of the included sources cite but the set lacks, and the most cited works that cite the set. It writes its findings to the screen and to `.cache/audit/`, and changes no bib entry, note or draft: the students decide each fix.

## D28. Notes hold numbered facts; the gap list cites them (2026-12-06)

A source's note is `notes/<key>.md`: a table with one fact per row, each with an ID (`K1`, `K2`) and where it is in the source (section, table, page). A fact keeps the source's exact numbers. The gap list, `notes/gaps.md`, states each gap with its scope and cites the facts behind it as `key:ID` (`mirsky2018kitsune:K4`). The kit checks that every cited fact exists and that a note's numbers appear in the source's text, so a gap can be traced to the page it rests on.

## D29. Topic ideas live in `ideas/` (2026-12-06)

- `ideas/candidates.md` holds every candidate as one `## C1. Title` section with fixed fields: Problem, Method, Data, Baseline, Gap, Feasibility and Novelty searches, then a table that scores the pack's topic checks. A `## Ranking` section orders the candidates and says why. The file's header names the domain or interest and the students' choice ("not yet" until they choose).
- `ideas/<slug>.md` is the one-page summary of a shortlisted candidate, for the first supervisor meeting. Its sections, the number of candidates that get one and the list of most cited papers it carries come from the pack (`topic.summary`, `topic.shortlist`, `topic.most_cited`). The LIU pack takes them from the guide's first-meeting steps: three candidates; problem, gap, ML method, data and a preliminary approach; the ten most cited papers of the last five years.
- The choice is written at the top of `candidates.md` with its date, and as a dated line in `log/CHANGELOG.md`, by `ideas.py choose` (D33).
- The field is "Method", not "AI method": the kit is generic, and whether the method must be AI is the pack's check (rule P5 for LIU).

Reason: one file shows the candidates side by side in a format a script can check; the one-pagers are what the supervisor reads.

## D30. The novelty check runs through the literature engine; the kit never calls a topic novel (2026-12-06)

- Each candidate gets two or three `lit.py search` runs: the most cited works of the pack's recent years (`--sort cited`), the most recent (`--sort recent`), and others with other words. Every search is logged in `sources/searches.md`. The candidate's Novelty searches field names its searches in backticks, and the checker finds each one in the log.
- The papers a candidate rests on (its data, its baseline, its gap) are added with `lit.py add ID --candidate --why "C1: ..."`, so they are resolved against their records and sit in the catalogue. They get no bib entry until the topic is chosen and the proposal includes them.
- The kit says which searches found no work doing the same thing, and their limits: one index, the words used, the years. It never says a topic is novel, the first or unstudied, and the checker warns on such words.

Reason: it keeps the rule of v0.2 (no paper named without a checked record), makes the check repeatable, and stays honest about what a search can show.

## D31. The pack's topic checks are scored with evidence; the students choose (2026-12-06)

Each candidate scores every check in the pack's `topic.checks` as met, unclear or not met, each with its evidence: a dataset or baseline paper, the gap's sources, or the reasoning about time and hardware. A candidate with a "not met" is still shown, and flagged. The kit ranks the candidates and says why; the students choose (principle 6). The kit never records a choice the students did not make.

Reason: a hidden filter would take the decision from the students; a score without evidence could not be checked.

## D32. The proposal is `drafts/proposal.md`, with the pack's sections (2026-12-06)

- It is written in the kit's draft format, so `lit.py verify`, `lit.py claims` and the overlap check cover it. It is never placed in the report; its parts later seed Chapters 1, 2, 4 and 6.
- Its sections come from the pack's `proposal:` block. The LIU pack's block says that the public guide names no proposal document (Part A's first deliverable is the topic agreed with the supervisor, rule P3), and gives the kit's default: problem and motivation; objectives and research questions; related work and the gap; method and preliminary design; data, baseline and evaluation; the plan across Parts A and B; risks; references. A format the supervisor gives (`rules/supervisor.md`) wins over it.
- Its research questions are labelled RQ1 to RQ4 (two to four), so the `literature` skill can take them as its scope.
- Its reference list is generated from the bib, never typed (`ideas.py refs --write`), as the report's list is (D16). A draft's text ends at `## References` for the checks.
- Markdown only in v0.3: no Word or PDF export.

Reason: one format and one set of checks for everything the students write; the supervisor's own format, when there is one, is the one that counts.

## D33. `engine/ideas.py` makes and checks the ideas and the proposal (2026-12-06)

- A separate module, so `lit.py` stays the engine of the sources. Its commands: `new` (a candidate's skeleton), `summary` (a one-pager's skeleton), `choose` (record the students' choice), `proposal` (the proposal's skeleton), `refs` (a Markdown file's reference list) and `check`.
- `check` reports and never edits, like the audit (D27). Every candidate has every field; every pack check has a score and evidence; every paper named (`[@key]`, a DOI, an arXiv ID or an OpenAlex ID) is in the catalogue; every search named is in the search log; the one-pagers have the pack's sections and are no more than the shortlist; the proposal has the pack's sections and two to four research questions, and its reference list matches its citations.
- `new`, `summary` and `proposal` write skeletons from the pack and never overwrite. `refs --write` replaces only the generated reference list. `choose` writes only the choice line and a log line.

Reason: skeletons from the pack make the format right from the start; a check that never edits leaves every decision with the students.

## D34. The stage moves only with the students' agreement (2026-12-06)

`start` sets `stage: ideate` for the entry "nothing" and `stage: proposal` for "idea". `ideate` ends by offering `stage: proposal`; `proposal` ends by offering `stage: literature` and the working `title:` in `thesis.yaml`. Each change is made only after the students say yes, with a dated line in `log/CHANGELOG.md`.

Reason: the stage tells every later session where the thesis is; only the students know when a step is done.

## D35. A number that names a part of a document is not a claim (2026-12-06)

`lit.py claims` skips a number right after a label that names a part of a document (Chapter, Section, Part, Figure, Table, Appendix, RQ, Step, Phase, Stage, Week, Month, Semester, Page, p.), and the numbers listed or ranged after one ("Chapters 1 to 5", "Sections 2, 3 and 4"). Such a number is neither looked up in the sources nor reported as a number without a citation. A draft's text now ends at `## References` too, for the checks and for placing a draft.

Reason: the proposal names the program's chapters and parts in plain text ("Part A delivers Chapters 1 to 5"), because it is never placed in Word, where cross-references would number them. Reporting those numbers as uncited would push writers to awkward wording to silence the check. A number after "Table" or "Section" is never a measured value.

## D36. A sorted search looks in titles and abstracts (2026-12-06)

`lit.py search` with `--sort cited` or `--sort recent` matches the words in titles and abstracts only (OpenAlex's `title_and_abstract.search` filter). A search sorted by relevance still looks in titles, abstracts and full texts. `--in titles|abstracts|all` chooses, and the search log records any choice other than `all` as `in=...`.

Reason: OpenAlex's plain search also matches full texts. Sorted by citations, it listed famous works that only mention the words somewhere in their text: for "lightweight intrusion detection IoT gateway" (2022 to 2026), eight of the ten most cited results were about the metaverse, drones, agriculture or blockchain. The same search in titles and abstracts listed works on the topic. Both cost the same. The ideate skill's "ten most cited papers" depend on this.

## D37. The skill is named `supervisor` (2026-12-07)

The module that turns what the supervisor says into records, rules and questions is the skill `supervisor` (`/thesis:supervisor`), as in design section 7. Section 8's `/thesis:meeting` is corrected. Students can still start it by saying "the supervisor said …".

Reason: it takes emails, messages and comments on a report as well as meetings; `meeting` names only one of them.

## D38. One record per exchange with the supervisor, in `log/meetings/` (2026-12-07)

- Every exchange, whatever the channel, is one file `log/meetings/YYYY-MM-DD-<slug>.md`. Its header gives the date, the channel (`meeting`, `email`, `message`, `voice`, `comments`, or `sent` for what the students sent), who took part (roles as well as names), what was reviewed (a snapshot by its version and SHA-256, or nothing) and where the notes come from (typed notes, a photo, a transcript, the students' summary) and who wrote them.
- `## What was said` lists the points in the students' words. A point that decides something ends in `→ S7` (the rule it became), `→ Q3` (the question it answers or raises) or `→ no rule`.
- `## Actions` is a table: what, who, by when, done.
- A file the supervisor sent back (a commented report, a marked-up PDF) is kept unchanged next to its record, in `log/meetings/YYYY-MM-DD-<slug>/`, by `supervisor.py keep`, which makes it read-only and writes its SHA-256 into the record. The guard hook protects these folders like the snapshots.
- The kit keeps text, not recordings. A voice message comes in as the students' transcript or summary; the kit has no speech-to-text.
- Files the students sent are named by their snapshot version and SHA-256, not copied: snapshots are already read-only.

Reason: one format for every channel lets `status`, `progress` and the checker read them all, and each rule can point to the exchange it came from.

## D39. Rules have a scope, a check and a history (2026-12-07)

- `rules/supervisor.md` (IDs `S1`, `S2`, …) and `rules/project.md` (IDs `J1`, `J2`, …) are tables with the same columns: ID, Rule, Applies to, Check, Source, Status.
- **Applies to:** skill names separated by commas (`write, report`), or `all`.
- **Check:** `people` (a person checks it); a workspace setting with its value, `report.table_design.style = Grid Table 4 - Accent 1` or `report.keep_tables_whole = true`; or a kit check by name (`audit`, `xrefs`, `claims`, `verify`, `check-notes`, `ideas check`).
- **Source:** the record's file name (a supervisor rule), or a date and a reason (a project rule).
- **Status:** `active`, `replaced by S9 (2026-12-14)` or `withdrawn (2026-12-14)`. A rule is never deleted and an ID is never reused.
- A point the students are not sure they understood is a question (D40), not a rule, until the supervisor confirms it.
- A rule that would change the template is never applied silently: the kit stops and asks (design section 6). A rule whose check is a setting is applied to `thesis.yaml` only after the students agree.

Reason: the other skills read only the rules meant for them, a setting can be checked against its rule, and the history shows why the report looks as it does.

## D40. Questions for the supervisor have their own file (2026-12-07)

`log/questions.md` is a table: ID (`Q1`, `Q2`, …), Question, Status (`open`, `asked`, `answered`, `dropped`), Asked (the record where it was asked), Answer (the record of the answer, and the rule it became, as `2026-12-14-review → S9`). `status` lists the open ones, and `progress` puts them on the next agenda.

Reason: a question asked by email and answered in a meeting a week later should be traceable from both ends.

## D41. `engine/supervisor.py` keeps the records, rules and questions; `word.py comments` reads a returned report (2026-12-07)

- `new` makes a record's skeleton and never overwrites. `rule add|replace|withdraw`, `question add|asked|answer|drop`, `keep` and `apply` are the only commands that edit: each changes one table row, copies one file or (`apply`, run only after the students agree) sets a rule's setting in `thesis.yaml` keeping its comments, and adds one dated line to `log/CHANGELOG.md`. `open` lists the open questions and the actions not done. `rules --for SKILL` prints the active rules a skill must follow.
- `check` reports and never edits (D27): every rule has a source record that exists; every `→ S…` and `→ Q…` in a record exists; IDs are unique; a replaced rule points to a rule that exists; an answered question points to a record that exists; a rule's "applies to" names the kit's skills; a rule whose check is a setting matches `thesis.yaml`; every kept file still has its SHA-256.
- `word.py comments FILE` lists a Word file's comments and tracked changes, each with the heading it sits under and its page, read through Word (D10) without changing the file. The students decide, with `write` or `report`, what to change in the working report. The kit never accepts tracked changes for them, because the returned copy is older than the working report.

Reason: `kit.py` stays the workspace's maker and `lit.py` the sources' engine; one check covers the whole supervisor layer.

## D42. Progress: the facts from the engine, the words from the skill (2026-12-07)

- `kit.py progress [--week YYYY-Www]` gathers one week's facts and prints them, each with where it comes from: `log/CHANGELOG.md` lines, git commits with their authors (if the workspace is a git repository), records, rules added or replaced, questions opened and answered, open actions, drafts' `## Changes` lines, searches, snapshots. `--write` makes the skeleton `log/progress/YYYY-Www.md` in the pack's sections, with the facts in a comment, and never overwrites.
- The skill writes the text. Every "done" item points to its evidence. The kit never estimates hours and never adds work that left no trace. Commits are listed by author as facts, never as a judgement of who did more.
- The sections come from the pack's `progress:` block; the kit's default: Done, Meetings and rules, Open questions and actions, Next, Blocked.

Reason: a weekly progress grade rewards a record that can be checked; an agent's guess at what happened cannot be.

## D43. The kit never sends anything (2026-12-07)

Before an exchange, `supervisor` prepares what to send: the snapshot and its PDF (from `report`), the open questions and actions, and a short draft message. The students send it themselves. Afterwards a `sent` record says what was sent, when and by which channel.

Reason: the students are the authors of every message to their supervisor.

## D44. `kit.py update` brings an older workspace up to date, never overwriting (2026-12-07)

- It adds the files and folders a newer kit makes and the workspace lacks (for 0.4: `log/meetings/README.md`, `log/questions.md`, `log/progress/`; for a 0.2 workspace also `ideas/README.md`), and adds the new columns to `rules/supervisor.md` and `rules/project.md`, keeping every row (Applies to `all`, Check `people`, Status `active`).
- It changes nothing else and lists what it did; `--dry-run` only lists. `--brief` rewrites the generated `AGENTS.md`, after saving the old one in `.cache/`. `--set-version` sets `kit_version` in `thesis.yaml`. Each is run only after the students agree.
- `status` suggests it when `kit_version` is older than the kit.

Reason: a plugin update changes the kit, never the workspace (design section 8); the workspace follows only when the students say so.

## D45. v0.5 is "Experiments and figures": two skills, `experiments` and `figures` (2026-12-07)

`/thesis:experiments` and `/thesis:figures`, as design section 7 named them, built together in one version. `presentation` and `defense` stay later.

Reason: the figures that matter most in a thesis plot its results, and its result tables come from the same runs; one check can then follow a number from the run to the sentence.

## D46. Code and data live in the workspace; data stays out of git (2026-12-07)

- The students' code is in `code/` (`paths.code`), or in another repository that `paths.code` names, whose commit is recorded the same way. Figure scripts are in `code/figures/`.
- Data is in `data/` (`paths.data`), ignored by git. `data/datasets.yaml` lists each dataset: its name, where it comes from, its licence, its version, its files with their SHA-256, how to get it again, and whether it holds personal data.
- The kit never commits data and never downloads a dataset that needs a sign-in or a licence to be accepted: the students do that, and the kit records the hashes. A dataset with personal data is flagged for Chapter 5 (ethics). Nothing is copied out of `data/` into a draft.

Reason: datasets are large, often licensed, and sometimes personal; a hash proves which data a run used without putting the data in a repository.

## D47. The experiment plan comes before the runs (2026-12-07)

`experiments/plan.md` has one entry per experiment `E<n>`, with the fields: research question, hypothesis, data (a dataset from `datasets.yaml`) and split, baselines, method and settings, metrics, seeds, the split that decides choices (validation, never test), and what result would answer the question. A change after a run of that experiment is recorded under the entry's `Changes` with its date and reason; the fields are not edited silently. `experiments.py check` reports a field left empty and a run of an experiment the plan does not have.

Reason: a plan written before the results is what makes a result a test of the hypothesis rather than a description of whatever happened.

## D48. One read-only folder per run (2026-12-07)

- `experiments/runs/<YYYY-MM-DD>-<E>-<slug>/` holds `run.yaml` (the experiment, the method, the command, the code commit and whether the code had uncommitted changes, the datasets and their hashes, the seed, the settings, the split, the environment: Python, the packages, the processor; the start, end and duration; the status `ok`, `failed` or `stopped`; who ran it and where), `metrics.json`, and `log.txt` (the command's output).
- `experiments.py run E1 --method M --seed N -- <command>` runs a command on this computer and records it; the command writes `metrics.json` (its path is passed in the environment variable `THESIS_RUN_DIR`). `experiments.py import` records a run made elsewhere from its metrics file, with every fact not given marked `unknown`, never guessed.
- Failed and stopped runs are recorded. A run is never deleted: `exclude RUN --reason` marks one that should not count, in a separate `excluded.yaml` beside it, with the date and reason.
- After recording, the guard hook keeps the run's folder read-only, as it keeps snapshots.

Reason: a result is only as good as the record of how it was made; keeping failed and excluded runs shows the whole story.

## D49. Every result number traces to a run (2026-12-07)

- `experiments.py table E1 --metrics f1,precision` makes a result table from the experiment's counted runs: one row per method, each cell the mean ± standard deviation over the seeds, with the number of runs. It writes a `[TABLE]` block for a draft, with a comment naming the runs behind each cell.
- A result in a sentence carries a marker: `0.94 [RUN: E1/pca f1 mean]` (or `std`, `min`, `max`, `n`, or a single run's ID instead of `E1/pca`). `place_draft` drops the marker and keeps the number. It also refuses a draft that still holds an `[AUTHORS: …]` place.
- `experiments.py check` finds every `RUN` marker and every generated table cell in the drafts and compares the printed number, at its printed precision, with the runs. It reports a missing run, an excluded run counted, a value that does not match, and a run whose code had uncommitted changes. `claims` counts a `RUN`-marked number as checked by `experiments.py check`.

Reason: the claims check already ties every number to a source; results need the same tie, to the run.

## D50. Honesty rules for results (2026-12-07)

- No number for a run that did not happen: a missing result is `[AUTHORS: result of E2]`.
- Every experiment in the plan is reported, including negative and failed ones.
- The model or setting to report is chosen on the split the plan names. `check` warns when a run used the test split before the experiment's last validation run.
- Results over several seeds show their spread and their number.
- The interpretation is the students' (`[AUTHORS: …]`).
- The agent may help write and debug the students' code. The students read it before it runs, and a commit the agent helped with says so.

Reason: an agent can produce plausible numbers faster than anyone can check them; these rules keep every result the students' own.

## D51. Figures are made by code, with a record of their inputs (2026-12-07)

- Each made figure has a script `code/figures/<name>.py` that writes `drafts/figures/<name>.svg` (or `.png`).
- `figures.py make NAME` runs the script and writes the sidecar `drafts/figures/<name>.fig.yaml`: the script, its inputs (runs, data files) with their hashes, when it was made, the kind (`plot`, `diagram`, `photo`, `screenshot`, `adapted`), a one-sentence description, and who drew it for a drawn one.
- `figures.py check` reports and never edits: a figure whose inputs or script changed since it was made (stale); a figure in a draft with no sidecar; a raster figure below the pack's minimum resolution at its placed width; a figure file no draft uses; an `adapted` figure whose caption cites nothing.

Reason: a figure made by code can be made again when the results change, and the sidecar says when it must be.

## D52. Figure formats and style come from the pack (2026-12-07)

- SVG for plots and diagrams; PNG at the pack's minimum resolution or more at the placed width for photos and screenshots.
- The pack's `figures:` block gives the font, the smallest text size at the placed size, the minimum resolution and the formats. The LIU pack: Times New Roman (the template's body font), 8 pt, 300 dpi, SVG and PNG.
- `figures.py style` writes `code/figures/thesis.mplstyle` from the block, `figure_width` (D17) and the template's text width, so a plot made at its placed size needs no scaling.
- The palette is a project rule; the default is colour-blind safe, and lines also differ by marker and dash, so a figure reads in grayscale.

Reason: a figure that matches the text's font and size looks like part of the report; one scaled down by Word does not.

## D53. Diagrams: by script, or drawn by the students (2026-12-07)

A diagram is made by any script the students can run (matplotlib, a Graphviz file; `doctor` offers Graphviz only when asked), or drawn in draw.io, PowerPoint or Visio and brought in with `figures.py import FILE --source EDITABLE --drawn-by NAME`, which copies the exported picture and its editable source into the workspace and writes the sidecar.

Reason: students already draw diagrams with many tools; the kit records where each came from instead of choosing one tool for everyone.

## D54. Figures from other works, and alternative text (2026-12-07)

- A figure is never cut from a paper's PDF. It is redrawn, its sidecar has kind `adapted`, the source's bib key and any permission, and its caption ends "Adapted from [@key]."
- `place_draft` sets each placed picture's alternative text from its sidecar's description (or the caption when there is no sidecar).

Reason: copying a figure needs permission and credit; redrawing it with a citation is the usual practice. Alternative text makes the report readable with a screen reader.

## D55. Two engine modules with light dependencies (2026-12-07)

- `engine/experiments.py` (`plan`, `dataset add`, `run`, `import`, `exclude`, `runs`, `table`, `check`) and `engine/figures.py` (`style`, `make`, `import`, `check`), with the standard library and PyYAML only.
- matplotlib and numpy are needed only by the students' scripts. They are optional: `engine/requirements-figures.txt` lists them, and `doctor` checks them and installs them only after the students agree.
- `experiments check` and `figures check` join the checks a rule can name (D39).
- The unit tests need no network, no Word and no matplotlib.

Reason: the engine must run on any student's machine; plotting is the students' choice of tool.

## D56. The demo's experiment runs on synthetic data (2026-12-07)

A seeded script in the demo makes a small synthetic home-network flow dataset: no download, no licence, no personal data. E1 compares a threshold baseline with an unsupervised detector, in numpy only, over three seeds. The results feed a Chapter 7 excerpt with a result table, a plot made from the runs, an architecture diagram for Chapter 6, and `RUN` markers. The demo says that its data is synthetic wherever its results appear. matplotlib is installed on the development machine to make the demo's figures.

Reason: the demo must run anywhere, show the whole chain from data to sentence, and never pass off made-up data as real.

## D57. The repository lives in the mcce-lab organization (2026-12-07)

Replaces D2. The repository moved from the owner's personal GitHub account to the mcce-lab organization, next to the MCCE site and the community files every mcce-lab repository shares: the code of conduct, the security policy and the issue forms. There is still one maintainer, and contributions come in through the issue forms and pull requests described in `CONTRIBUTING.md`.

Reason: the kit, the site that presents it and the shared community files are kept in one place, under one name.

## D58. v0.6 checks the report's references, inside `audit` (2026-12-14)

The reference check is a new check (6) of the `audit` skill, with its own engine command, `engine/refcheck.py`, not a new skill. It checks the report itself, as a reader sees it: every entry of the reference list and every citation in the text, tables and captions. The `report`, `supervisor` and `status` skills point to it before a report or a snapshot goes to the supervisor, and `kit.py status` shows the last check's result and whether the report changed since.

Reason: checking sources and claims is the audit's work; a second skill for the same question would split it. The drafts' checks cannot see what the report shows: an entry placed before the bib changed, a link that broke since, a sentence edited in Word.

## D59. The report is read once, through Word, read-only (2026-12-14)

`engine/inventory.py` opens the report (or a snapshot) read-only in the engine's own Word instance and reads each entry (number, bookmark, bib key, text, links) and each citation (the number it shows, its chapter and section, its sentence, and the sources cited with it). A table's citation gets its row with the column names; the contents and the lists are skipped. Everything after that reads the saved inventory and needs no Word, so the report of a check can be written again on any system.

Reason: the report changes only through Word (rule 1 of the `report` skill), and reading it the same way gives the numbers and text Word shows. One read keeps the check fast and leaves the report untouched; its SHA-256 is recorded, so a later report says whether it changed.

## D60. What is checked for each entry (2026-12-14)

- the entry's text is the bib's, formatted in the citation style (a difference means the bib changed after the entry was placed);
- it has a locator (a DOI, an arXiv ID or a URL), and a web page, software or dataset has an access date where the style asks for one (IEEE);
- its link opens, and lands on a page whose title holds the entry's title (at least 60% of its words); a redirect elsewhere is a note;
- a DOI is registered: doi.org's handle service is asked, and the publisher's page is not opened;
- its record (Crossref, DataCite, arXiv, OpenAlex) matches the entry, through the same comparison as `lit.py verify`;
- an arXiv entry's cited version exists and is not withdrawn, and its licence is given;
- a GitHub link's repository and pinned commit exist (GitHub's API);
- its source has text in the workspace, or the page the check opened is kept for its claims.

A site that refuses an automated reader (HTTP 401, 403, 429, 503) or shows a robot check is marked *BY HAND*: a person opens it in a browser and records the result. The check never works around a refusal, never solves a captcha and sends no personal data; it uses the literature engine's client, its pace per service and its cache. No new package is needed.

Reason: these are the faults a reader or a committee finds: a dead link, a page that is not the cited work, a DOI that does not resolve, an entry that names the wrong version. Opening publishers' pages one by one is slow and often refused; the DOI registry answers the same question politely.

## D61. A verdict for every cited sentence, kept between checks (2026-12-14)

Every pair of a cited sentence and a source it cites is a claim. The check lists each claim with the facts it found in the source (numbers and quoted phrases with their pages, and the note's facts); an agent or a student reads it against the source and gives a verdict: supported, partly, not supported or not checkable, with where the source says it, the evidence as a short paraphrase (a few quoted words at most), and for a fault a note and a severity (fix, minor, info). Verdicts live in `log/checks/verdicts.yaml`, under a fingerprint of the bib key and the sentence without its citation numbers, and carry over to later checks while the sentence and the source stay the same. Links checked by hand go in the same file. `refcheck.py merge` refuses an incomplete verdict.

Reason: a script finds a number, but only reading tells whether a sentence says what its source says. Keeping the verdicts makes the next check read only what changed; the fingerprint survives renumbering. A paraphrase keeps the file free of copied text.

## D62. The check writes a dated report that lists everything (2026-12-14)

The report of the check is `log/checks/<date>-references-<name>.md`, versioned with the workspace: a summary, what needs attention, the citations' consistency (every entry cited, every citation resolved and showing its entry's number, numbered by first citation and grouped in ascending order in a numbered style, no source listed twice), notes, every reference with every check, and every citation by chapter with its verdict, the correct items too. It ends with `RESULT: PASS` or `RESULT: ATTENTION: N item(s)`. The run's working data (the inventory, the worksheet, the claims without a verdict, the pages opened) stays in `.cache/refcheck/<name>/`. Run it before a report goes to the supervisor and after references are added.

Reason: a report that lists only faults cannot show what was checked; one that lists everything is the record the students can show. The working data is large and can be made again, so it stays out of git.

## D63. A report the students already have is taken in, never converted (2026-12-23)

A new skill, `revise`, takes in a Word report written without the kit. `word.py intake` reads it and says what state it is in and what to do, in order; `word.py adopt` keeps the file as a read-only snapshot and works on a copy. If the report is built on the university's template, it is repaired in place. If not, its chapters are written out as drafts (D68) and placed in a fresh copy of the template; a foreign document is never turned into the template by copying styles over.

Reason: many students come with chapters written and notes to answer, not with an empty folder. Their file is the only copy of their work, so it is kept as it came. A template's page setup, sections, numbering and styles cannot be rebuilt reliably inside another document.

## D64. Tracked changes are settled first (2026-12-23)

Every command that changes a report refuses to run while a tracked change is open. The students accept or reject each one by its ID (`word.py settle`). An insertion that touches a deletion is one change of wording, so both are accepted or both rejected. Comments may stay: an edit names the comment it answers, which is then marked as resolved, and comments are deleted only on request.

Reason: with open changes, the text Word shows is two texts at once, so no edit can be found or checked reliably. Which change to accept is the students' decision, not the kit's.

## D65. `tidy` changes the style, never the text (2026-12-23)

`word.py tidy` touches only the students' own paragraphs, found as the audit finds them. It sets the template's style by what the paragraph is (text, bullet, picture, table cell) and removes hand-made formatting, but keeps emphasis. What it cannot be sure of (a bold line that may be a heading, a numbered list) is listed for the students. The text before and after is compared, and nothing is saved if it differs.

Reason: wrong styles are the most common fault in a report written by hand, and the easiest to repair without a decision. Guessing headings is not.

## D66. Typed numbers become live only when their target is certain (2026-12-23)

`word.py link` converts a typed citation only when every entry it names has a key in the bib, whose record was found by `lit.py match` or given by the students, and a typed figure, table, section or chapter number only when exactly one target has it. Figure and section numbers it is unsure of are listed. For citations it is all or none: if one would keep its old number while the list is numbered anew, nothing is changed. The reference list is then written from the bib, in order of first citation, and every paragraph must cite the same sources as before. Another program's citations (Zotero, Mendeley, EndNote, Word) stay with that program unless the students hand them over.

Reason: a wrong link is worse than a typed number, because it looks checked. An entry with no record is a warning in itself: it may not exist.

## D67. Edits are written down, agreed, and applied all or none (2026-12-23)

Changes to a chapter in the report are written in a YAML file in `drafts/edits/`, each with the note it answers. `word.py revise` finds each text exactly once, shows the before and after, changes only the words that differ, and saves only if every edited paragraph reads as asked and no other paragraph changed. It leaves a before-and-after table in `log/checks/`. A `delete` removes whole paragraphs, so it is refused when its words are only a part of one, unless the edit says that the whole paragraph goes.

Reason: once a chapter is in Word, Word is its master, so placing a draft again would lose comments and later changes. A file of edits can be read before it is applied, and the table shows the supervisor how each note was answered.

## D68. A chapter can be written out, for reading and checking (2026-12-23)

`word.py export` writes a chapter of the report in the draft format. While the chapter is in the report, the export is only for the checks that read drafts (claims, overlap) and for reading; it says so in its first lines. For a report that is not built on the template, the exports are the drafts that are then placed.

Reason: the claims and overlap checks read Markdown, and students with a finished chapter in Word had no draft to check.

## D69. The template's own text is a checklist (2026-12-23)

What the template asks of each chapter is kept in its profile as short points (`asks:`), which `kit.py checklist` prints and the skills go through with the students. The title page's placeholders are in the profile too, for `word.py title-page`. The kit answers no point by itself.

Reason: the guide explains the rules, but a list of points shows which are missing. Whether a point is met is a judgement about the content.

## D70. Word for the web is a place to edit, not an engine (2026-12-29)

`word.py web-out` makes a copy of the report to edit in Word for the web, and `word.py web-back` reads what came back, says what changed, what was lost and what was typed, and takes it in. While a copy is out, the kit does not change the report. A copy is not taken when a text refers to something deleted, when the number of sections changed, or when the contents or a list is gone. The students upload and download the file themselves (D43). What works, what does not and what was not tested is in [`word-for-the-web.md`](word-for-the-web.md).

Reason: it is free and runs on any computer, and in a test on the demo report it kept every field, bookmark, style and section. But no command was found in it to make or update a caption, a citation or a cross-reference, and its programming interface treats fields as mainly read-only. So it serves for writing between two runs of the kit. Merging two versions of a Word file is not safe, so only one of them moves at a time.

## D71. A file saved by Word for the web is read as the same file (2026-12-29)

The audit compares field codes without the spaces around them, and does not compare the text of a header or footer that is switched off both in the template and in the report. Switching one on is still a violation.

Reason: Word for the web saves field codes without their outer spaces, and replaced a symbol in a footer that the template never prints. Without this the audit took the template's own sample captions for the students' text and reported violations that nobody had made.

## D72. No second engine that writes the file itself (2026-12-29)

The kit does not get a way to build the report without Word, for macOS, Linux or the web. D10 stands.

Reason: such an engine would have to do again what Word does for every style, number and list, would be tested against one template at a time, and could not know the page numbers that the contents and the lists print.
