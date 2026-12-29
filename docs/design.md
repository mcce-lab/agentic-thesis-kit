# Design

Status: describes the kit as released in v0.8.0 (2026-12-29); first written 2026-12-06. Settled points are logged in [`decisions.md`](decisions.md); section 14 lists what comes after v0.6, and section 15 the open questions.

## 1. Goal

Help a student do a whole thesis well with an AI agent: choose a topic, find and check sources, write, and deliver the report in the university's Word template. The kit gives the agent the steps, the checks and the university's rules, so that the result follows the template and every claim is sourced.

The methods come from a real thesis written this way. The kit keeps the methods and none of that thesis's content.

## 2. Who it is for

- **First:** students of the M.S. in Computer and Communication Engineering (MCCE) at Lebanese International University (LIU), writing CENG695A and CENG695B, with Claude Code on Windows.
- **Next:** other programs that use the same template family (senior projects included), then other universities through their own packs.
- **Contributors** who want to add a pack, a module or support for another agent.

## 3. What it is not

- **Not a thesis generator.** It does not turn a one-line prompt into a thesis. It runs a process in which the students make the choices and the kit checks the work.
- **Not a reference manager.** It reads and writes BibTeX, so Zotero and similar tools work alongside it.
- **Not an official university tool.**

## 4. Principles

1. **Start anywhere.** Each module says what it needs and what it makes. If something it needs is missing, it offers to import what the student already has or to run only the smallest step that makes it.
2. **The kit and the thesis stay apart.** The kit is installed and updated; the student's thesis lives in a workspace the kit creates and never overwrites.
3. **Rules are data.** A university's template, chapters and course rules live in a pack. A supervisor's rules and the students' own decisions live in the workspace. No skill or script hard-codes them.
4. **Word does the work in Word.** The report module changes documents only through Word's object model, works on copies, keeps the template read-only, and audits after every change.
5. **Verify before writing.** No citation without a checked source; every number checked against the full text; anything unverified is flagged, never left silently.
6. **The students decide.** Drafts mark with `[AUTHORS: …]` the places only the students can fill: their choices, their results, their judgement.
7. **Everything is logged and reversible.** Drafts in Markdown first, then Word becomes the master; a changelog; dated snapshots of the report.
8. **Any agent, Claude Code first.** The modules are Agent Skills. Claude Code adds hooks and subagents on top.

## 5. Architecture

```
agentic-thesis-kit (installed, updated)        student workspace (private folder or repo)
├─ skills/   the modules                        ├─ thesis.yaml   choices and current stage
├─ agents/   subagents (Claude Code)            ├─ AGENTS.md, CLAUDE.md   generated brief
├─ hooks/    guards (Claude Code)               ├─ rules/        supervisor and project rules
├─ engine/   Python: Word, PDFs, bib, checks    ├─ ideas/  sources/  notes/  drafts/
└─ packs/    one per university or program      ├─ report/       working .docx and snapshots
                                                 └─ log/          changelog, meetings
```

The workspace records which kit version and which pack it was made with, so a kit update can warn when a pack's template or rules change.

## 6. Layers of rules

Each layer adds to or narrows the one before it. A rule that would change the template itself never applies silently: the kit stops and asks.

| Layer | Where it lives | Who sets it | Examples |
|---|---|---|---|
| Template | pack: template profile | the university's template | the paragraph style, caption formats, page setup, fixed chapter titles |
| Program | pack: `pack.yaml`, `rules.md` | the department and the course | parts A and B, which chapters are due in each, grading |
| Supervisor | workspace: `rules/supervisor.md` | the supervisor, through meetings | one table design for every table, chapter lengths |
| Project | workspace: `rules/project.md` | the students | where sources are kept, a figure colour palette (D52) |

Every rule has an ID and a source (the template, a syllabus, a meeting date), so checks and reviews can point to it. The supervisor module turns meeting notes into rules for this layer (D38, D39). A supervisor or project rule also names the skills it applies to, how it is checked (by a person, against a `thesis.yaml` setting, or by a kit check) and its status; a replaced rule is kept and points to the rule that replaced it. Each skill reads the active rules meant for it with `supervisor.py rules --for SKILL`.

## 7. Modules

| Module | Needs | Makes | Can import instead |
|---|---|---|---|
| `start` | nothing | a workspace, `thesis.yaml`, the generated brief (D20) | an existing folder |
| `doctor` | nothing | a check of Word, Python, packages and paths, with fixes | — |
| `status` | a workspace | where the thesis stands and what is next | — |
| `ideate` | the pack's topic domains, or the students' interests | 3–5 candidates in `ideas/candidates.md` (D29), each with a problem, method, data, baseline, gap, feasibility and novelty searches run through `lit.py` (D30), and a score with evidence for each of the pack's topic checks (D31); a ranking; one-page summaries of the shortlist for the first supervisor meeting; the students' choice | the students' own ideas, checked the same way |
| `proposal` | a chosen topic | `drafts/proposal.md` in the pack's sections (D32), its first sources in the bib with notes, and two to four research questions for `literature` | an existing proposal, whose sources and claims are then checked |
| `literature` | a topic and research questions | papers filed by subject, a catalogue, bib entries, notes with exact numbers and where they are in each PDF, a list of gaps, a survey report | a folder of PDFs, a BibTeX or Zotero export |
| `audit` | a set of sources, or the report | checks that each source exists, its venue is right, its claims match the text, and how much of the field the set covers; for the report (D58), every entry's link, landing page and record (D60) and every cited sentence against its source, with verdicts kept between checks (D61), in a dated report in `log/checks/` (D62) | — |
| `write` | an outline, sources, bib entries | chapter drafts in Markdown that went through: draft from sources, verify, edit for reading, overlap check | text the students already wrote |
| `report` | drafts and a template profile | the report in Word, the audit and link-check results, snapshots, a PDF | a report already half written (through `revise`) |
| `revise` | a report in Word, with or without the kit's help, and the notes on it | the report's state and an ordered list of what it needs (D63); tracked changes settled (D64); the template's styles (D65); live citations, captions and numbers (D66); agreed edits applied in place, with a before-and-after table (D67); what changed between two versions; a chapter written out for the checks (D68) | a report not built on the template, as drafts |
| `supervisor` | meetings, emails, messages, transcripts of voice messages, a report returned with comments | one record per exchange in `log/meetings/` (D38); rules in `rules/supervisor.md` with their scope, check and history (D39); questions in `log/questions.md` (D40); settings in `thesis.yaml` only with the students' agreement; before an exchange, what to send and a draft message the students send themselves (D43) | old notes or emails, one exchange at a time |
| `progress` | the logs, the records, git commits | a weekly summary in `log/progress/`, every item with its evidence (D42); the next meeting's agenda | — |
| `experiments` | the research questions, the chosen topic's data, baseline and method, the students' code | a plan in `experiments/plan.md` written before the runs (D47); the datasets' register `data/datasets.yaml` (D46); one read-only folder per run with its command, commit, data hashes, environment and metrics (D48); result tables from the runs, and a check that every result number in the drafts matches its run (D49) | runs made elsewhere, with what is not known marked `unknown` |
| `figures` | runs or data, a design to draw, figures the students made | one script per figure in `code/figures/`, the picture in `drafts/figures/` with a sidecar naming its inputs and their hashes (D51); a plotting style from the pack (D52); a check for stale, blurry, unrecorded, unused or uncredited figures | diagrams drawn by hand, kept with their editable source (D53) |

Later: `presentation`, `defense`.

Entry points a student can name: "I have nothing yet", "I have an idea", "I have my sources", "I only need to write the report", "I have a report to fix". `start` asks which one and sets up only what that path needs.

The module order follows the thesis stages already described on the MCCE site. Linking the two is a later step.

## 8. Distribution and repository layout

The repository root is both the plugin and its marketplace (`claude plugin validate .` checks it):

```
.claude-plugin/
  plugin.json          the plugin, named "thesis" (D12), so commands read /thesis:ideate
  marketplace.json     this repository as a one-plugin marketplace
skills/<module>/       SKILL.md, one folder per skill
hooks/                 the guard (template, snapshots, returned files and recorded runs read-only)
engine/                the Python code the skills call
packs/liu-mcce/        the first pack
examples/demo-thesis/  a fictional workspace for tests and documentation
docs/                  the design, the decisions and each version's plan
assets/brand/          the kit's icon, from the MCCE icon family
scripts/               maintenance of this repository (the leak check)
```

### How a student uses the kit (D11)

Students install the kit once and keep their thesis in a separate folder; they do not clone this repository. The commands below follow the Claude Code plugin docs as read on 2026-12-06, and every release was tested by installing the plugin with them from GitHub.

1. **Requirements, once:** Windows, desktop Microsoft Word, Claude Code (the desktop app's Code tab, the terminal or VS Code) on a paid Claude plan, Python, and Git (recommended).
2. **Install, once:**
   ```powershell
   claude plugin marketplace add mcce-lab/agentic-thesis-kit
   claude plugin install thesis@agentic-thesis-kit
   ```
   The same can be done from the `/plugin` panel inside Claude Code. A plugin installed for the user works in the terminal, the desktop app's local sessions and VS Code on that computer. Cloud sessions do not load it.
3. **Start:** make an empty folder, open it in Claude Code, and type `/thesis:start` (or say "I want to start my thesis"). The kit asks where the students are (nothing yet, an idea, sources, only the report, a report to fix), which pack, Part A or B, the team and the supervisor. It runs `doctor` (Word, Python, packages, installed after asking), then creates the workspace (section 10): `thesis.yaml`, a generated `CLAUDE.md` and `AGENTS.md`, the folders, a working copy of the template, and optionally a private git repository.
4. **Every day:** open the thesis folder and talk ("find papers on …", "write section 3.2", "the supervisor said …"). Skills start from what the student says; commands are shortcuts: `/thesis:status` (where am I, what is next), `/thesis:ideate`, `/thesis:proposal`, `/thesis:literature`, `/thesis:write`, `/thesis:report`, `/thesis:supervisor`, `/thesis:progress`, `/thesis:experiments`, `/thesis:figures`. A new session picks up where the last one stopped, because the workspace records its stage.
5. **Updates** come through the plugin system and never touch the workspace. When a newer kit makes files an older workspace lacks, `status` says so, and `kit.py update` adds them after the students agree, never overwriting (D44).

- **The second student of a pair:** a project setting in the workspace's `.claude/settings.json` may make Claude Code offer the kit to a teammate who opens the shared repository. To be confirmed in the docs.
- **Other agents:** `npx skills add mcce-lab/agentic-thesis-kit` installs the same skills, without the Claude Code hooks and subagents.
- **Python:** the engine ships inside the plugin (D13); `doctor` installs what it needs (pywin32, PyMuPDF, a BibTeX parser) after asking.
- **Contributors** clone the repository and load the plugin from its folder with `claude --plugin-dir .`.

## 9. The report module on Windows

- Drives the installed desktop Microsoft Word through COM (pywin32). Each run starts its own Word process and quits only that process, so the student's open documents are never touched. It saves only when a whole operation succeeds, and refuses to open the template or a snapshot for editing.
- **Operations:** place a Markdown draft (headings, paragraphs, bullets, figures, tables, captions, cross-references, citations, abbreviations); audit the document against the template profile (styles, direct formatting, heading outline, captions, highlighted placeholders, field errors); check every link across the report (each cross-reference resolves, each figure and table is cited, references in order of first citation, contents and lists in sync, citation groups in ascending order); build the reference list from the bib in the pack's citation style; read a report written without the kit, set its styles, and turn typed citations, captions and numbers into live ones (D63–D66); apply a file of edits in place, all or none (D67); write a chapter out as a draft (D68); compare two versions; fill the title page; update all fields; export a PDF and page images for a visual check; save a snapshot with its hash.
- **Everything that is a name or a format comes from the template profile.** No style name, caption format or chapter title is written in the code.
- **A self-test** runs every operation on a copy of the pack's template, so a pack is proven before a student relies on it.
- **A new template:** `onboard-template` reads an unfamiliar `.docx` (its styles, sample captions, page setup, chapter headings and instruction text) and drafts a profile and a guide for a person to check. The self-test then runs on it.

## 10. The workspace

Created by `start` (`engine/kit.py init`), which never overwrites a file. A private git repository is recommended. Git cannot merge Word files, so only one person changes the report at a time.

```yaml
# thesis.yaml (example; `start` writes it with comments)
kit_version: 0.1.0
created: 2026-12-06
pack: liu-mcce
template: cce-2025-2026
citation_style: ieee
language: en
title: ""
team:
  - name: "Student One"
  - name: "Student Two"
supervisor: ""
part: A                  # the course part now under way
entry: report            # nothing | idea | sources | report | fix
stage: write             # ideate | proposal | literature | write | report
platform: windows
report:                  # the supervisor and project layers (D17)
  keep_tables_whole: true
  figure_width: 0.95
  table_design: null     # or {style: <a Word table style>, options: {...}}
```

Folders: `ideas/` (`candidates.md`, every topic candidate with its checks and the students' choice; one `<slug>.md` summary per shortlisted candidate (D29)), `sources/` (`references.bib`; `catalogue.csv`, every source considered (D24); `searches.md`, the search log; `report-references.yaml`, the reference list of a report the students brought (D66); `papers/<subject>/<key>.pdf` (D26)), `notes/` (one note per source, `gaps.md`, `survey.md` (D28)), `drafts/` (Markdown chapter drafts, the proposal `proposal.md` (D32), `edits/`, one YAML file per round of edits (D67), `figures/` with each figure's sidecar `<name>.fig.yaml` (D51)), `code/` (the students' code; `code/figures/`, one script per figure and `thesis.mplstyle` (D46, D52)), `data/` (ignored by git; `datasets.yaml`, each dataset's source, licence, hashes and whether it holds personal data (D46)), `experiments/` (`plan.md` (D47); `runs/`, one read-only folder per run (D48)), `report/` (`thesis.docx`, a read-only `template/` copy (D18), read-only snapshots in `versions/`, `VERSIONS.md`), `rules/` (`supervisor.md`, `project.md`: rules with their scope, check, source and status (D39)), `log/` (`CHANGELOG.md`; `meetings/`, one record per exchange with the supervisor and the files the supervisor sent back (D38); `questions.md` (D40); `progress/`, one summary per week (D42); `checks/`, the state of a report when it came in (D63), the table of each round of edits (D67), the comparisons, and the reports of the reference check and its verdicts (D61, D62)) and `.cache/` (not versioned: the text of papers, cached service answers, check reports). `paths:` in `thesis.yaml` may move any of them.

## 11. Packs and template profiles

```
packs/liu-mcce/
  README.md            where the template comes from and how to replace it
  pack.yaml            program, courses, parts, deliverables, grading, topic domains and checks, proposal
  rules.md             program rules, each with an ID and a source
  templates/cce-2025-2026/
    template.docx      the university's file, unchanged (not under the Apache licence; see NOTICE)
    profile.yaml       styles, captions, chapters and what the template asks of each (D69), the title page's
                       placeholders, page setup, the file's SHA-256
    guide.md           what each part of the template asks for, for people and agents
```

A sketch of a profile, with values from the CCE template:

```yaml
id: cce-2025-2026
file: template.docx
sha256: "<filled when the template is added>"
styles:
  body: Body
  bullet: Body Bulleted
  headings: [Heading 1, Heading 2, Heading 3, Heading 4]
  figure: Figure Style
  figure_caption: Caption
  table_caption: Caption_table
  table_header: table col head
  table_cell: table body
  reference: references
captions:
  figure: { label: Figure, chapter_separator: non-breaking hyphen, position: below, final_period: true }
  table:  { label: Table, chapter_separator: ".", position: above }
chapters:
  - { number: 1, title: Introduction, fixed: true }
  - { number: 2, title: Problem Statement, fixed: true }
  # ... the rest of the template's chapters
```

What `ideate` and `proposal` read from `pack.yaml` (D29–D32):

```yaml
topic:
  requirement: Whatever the domain, the topic must have AI at its core.
  checks: [AI is at its core, ...]       # each candidate scores each one: met, unclear, not met
  domains: [{course: CENG685, title: Security, examples: "..."}, ...]
  shortlist: 3                           # candidates that get a one-page summary
  summary: [Problem, Gap, ML method, Data, Preliminary approach]   # the summary's sections
  most_cited: {count: 10, years: 5}      # the papers each summary lists
proposal:
  official: false                        # the program names no proposal document
  note: "..."                            # where the sections come from
  sections: [Problem and motivation, ..., References]
```

What `progress` reads (D42):

```yaml
progress:
  period: week
  meetings: weekly                       # from the program, if it says
  graded: "Weekly progress, 30% of Part A"
  official: false                        # the program gives no format
  sections: [Done, Meetings and rules, Open questions and actions, Next, Blocked]
```

What `figures` reads (D52):

```yaml
figures:
  font: Times New Roman                  # the template's body font
  min_text_pt: 8                         # the smallest text at the placed size
  min_dpi: 300                           # raster figures, at the placed width
  formats: {plot: svg, diagram: svg, photo: png, screenshot: png}
  official: false                        # the template gives the font; the rest is the kit's default
```

A pack without these blocks gets the kit's defaults (`engine/ideas.py`, `engine/supervisor.py`, `engine/figures.py`).

**Switching templates:** add a new folder under `templates/`, check it with the self-test, and set `template:` in `thesis.yaml`. Moving a report that is already placed into a new template goes through its chapters written out as drafts (D68; section 15).

## 12. Integrity and privacy

- **Citations:** each one points to a bib entry written from the source's registered record: Crossref, DataCite, doi.org or arXiv (D25). The audit fetches the record again and compares title, authors, year, venue and pages, and flags retractions. Numbers are checked against the full text and the notes, with their page. Anything not verified is flagged to the students, and the audit never edits (D27). The report's own reference list is checked too: every link opens and lands on the right page, every DOI is registered, and every cited sentence gets a verdict against its source (D58–D62). A site that refuses automated readers or shows a robot check is opened by a person, never worked around.
- **Overlap check:** runs locally against the students' own PDFs, and states what it cannot see (paraphrase, web pages, sources without a PDF).
- **Editing for reading:** plain writing, terms and numbers kept exact. No tricks against AI detectors: no invisible characters, look-alike letters or automatic word swapping.
- **Privacy:** the workspace stays on the student's machine and in their own repository. Scholarly services are called without personal data, with a generic client name, and their answers are cached (D23). The kit never creates an API key for a student: an optional OpenAlex key is read only from an environment variable. Only legal open-access copies of papers are downloaded (D26).
- **This repository:** a leak check runs before every push ([`decisions.md`](decisions.md), D9).

## 13. Edge cases to keep in view

- macOS and Linux (later). Research and drafting do not need Word; the report module needs Windows. The report can be edited on any computer in Word for the web, between two runs of the kit (D70, [`word-for-the-web.md`](word-for-the-web.md)).
- Word versions, and Word in another display language, where built-in style names are translated (for example, "Heading 1" has another name in French Word). The engine should find built-in styles by Word's built-in style constants, not by their English names.
- Groups of two and single students.
- Citation styles other than IEEE (through CSL style files).
- Theses written in another language, including right-to-left scripts.
- A report already half written directly in Word.
- A template that changes in the middle of a thesis.
- A supervisor rule that disagrees with the template: stop and ask.
- The token cost of a large literature search: subagents, cached text from PDFs, work in batches.
- Rate limits of scholarly APIs.
- Students who use another agent than Claude Code: the skills work, the Claude Code extras do not.
- Permission to redistribute a university's template.

## 14. Roadmap

| Version | Content | Done when |
|---|---|---|
| **0.1 Foundations** | plugin and marketplace skeleton; `start`, `doctor`, `status`; the LIU MCCE pack with the CCE 2025–2026 template profile; the report engine, driven by the profile; `write`; the demo thesis | on Windows, a student installs the kit, sets up a workspace with the LIU pack, writes a chapter from given sources and places it in the template, with the audit and link check passing, all shown on the demo thesis |
| **0.2 Literature** | `literature`, bibliography handling, `audit` | a topic goes in; filed papers, a catalogue, notes, a bib and a gap list come out |
| **0.3 Ideas and proposal** | `ideate`, `proposal` (plan: [`plan-v0.3.md`](plan-v0.3.md)) | a course or interest goes in; checked candidates and a proposal draft come out |
| **0.4 Supervisor and progress** | `supervisor`, `progress` (plan: [`plan-v0.4.md`](plan-v0.4.md)) | meeting notes become rules the other modules follow |
| **0.5 Experiments and figures** | `experiments`, `figures` (plan: [`plan-v0.5.md`](plan-v0.5.md)) | an experiment plan and the students' code go in; recorded runs, result tables and figures come out, and every number in the results chapter traces to a recorded run or a cited source |
| **0.6 Reference check** | the report's references and citations, in `audit` (D58–D62) | a report goes in; a dated report comes out with every reference's link, landing page and record checked, and every cited sentence read against its source, the correct items listed too |
| **0.7 Existing reports** | `revise`; the template's own text as checklists (D63–D69) | a report written without the kit goes in, with a supervisor's notes; it comes out passing the audit and the link check, with each note answered and a before-and-after table |
| **0.8 Word for the web** | `web-out` and `web-back` in the `report` skill (D70–D72) | a report goes out, is edited in the browser and comes back; the kit names what changed and what was lost, and the report passes the audit and the link check again |
| Later | presentation, defense, macOS, other packs, the MCCE site link | |

## 15. Open questions

Settled on 2026-12-06: the plugin name (`thesis`, D12), the place of the Python engine (inside the plugin, D13), Word support (tested on one machine first, D14), and the demo thesis (D15).

- How to move a report that is already placed into a new template. Its chapters can be written out as drafts and placed again (D68); this was tried from a report without the template, not yet between two university templates.
- Whether the workspace's project settings can offer the kit to the second student of a pair (section 8).
- Whether to support LaTeX templates at all.
- macOS, later.
- How the MCCE site links to the kit, later.
