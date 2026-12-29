<p align="center">
  <img src="assets/brand/thesis-icon.svg" alt="The kit's icon: a page joined to four coloured nodes, with a spark in the corner" width="144" height="144">
</p>

<h1 align="center">agentic-thesis-kit</h1>

<p align="center">
  Agent skills and a Claude Code plugin that take a student's thesis from the first idea to the finished report, written in the university's own Word template.
</p>

<p align="center">
  <a href="#install"><b>Install</b></a>
  ·
  <a href="examples/demo-thesis/">Demo thesis</a>
  ·
  <a href="docs/design.md">Design</a>
  ·
  <a href="docs/decisions.md">Decisions</a>
  ·
  <a href="CHANGELOG.md">Changelog</a>
</p>

<p align="center"><sub>Part of <a href="https://github.com/mcce-lab">MCCE Lab</a></sub></p>

An open-source kit of agent skills, packaged as a Claude Code plugin, for students writing a thesis. It finds and checks topic ideas, writes the proposal, searches and verifies the literature, drafts chapters from checked sources, records experiments and makes figures from them, keeps the supervisor's feedback as rules, and builds the report in the university's own Word template (or takes in and revises the one the students already have), with Word itself doing every style, caption, cross-reference and reference.

Every step ends with a check. A citation points to a source the kit found and verified, a number in a draft matches its source or the experiment run that produced it, and the report is audited against the template, and its references and citations against their sources, before it is handed in. The choices and the judgement stay with the students.

The current release is **0.8.0**. It runs on Windows with desktop Microsoft Word, lets the report be edited in the free Word for the web in between, and ships with a pack for the M.S. in Computer and Communication Engineering (MCCE) at Lebanese International University. A complete [demo thesis](examples/demo-thesis/) shows every skill's output, and the [kit's page on the MCCE site](https://mcce.khaledsaeed.tech/thesis/kit) walks through the stages, the setup and the common questions.

## What it does

A student can start at any point: with nothing yet, with an idea, with a reading list, with only the report left to write, or with a report that is partly written and has the supervisor's notes on it.

| Skill | Starts from | Gives you |
|---|---|---|
| `start` | an empty folder | a private thesis workspace: settings, folders, a read-only copy of the university's template and a working report |
| `ideate` | a course or an interest | three to five topic candidates, each checked against recent papers and the program's topic checks, with one-page summaries for the first supervisor meeting |
| `proposal` | a chosen topic | the proposal in the program's sections, with research questions and its first checked sources |
| `literature` | a topic | searched, screened and catalogued papers, legal open-access copies, notes with exact numbers and pages, the gaps in the field and a survey report |
| `audit` | a set of sources and drafts, or the report | a check that every source is real and correctly cited, that it was not retracted, and that every number in the text matches its source; for the report, a check of every reference's link, landing page and record and of every cited sentence against its source, written up as a dated report that lists the correct items too |
| `write` | an outline and the notes | chapter drafts that are sourced, verified, edited for reading and checked for copied wording |
| `experiments` | the research questions, the data and the students' code | a plan written before the runs, a register of datasets with their licences and hashes, every run recorded (failed ones too), results tables made from the runs, and a check that every result in the text matches its run |
| `figures` | the recorded runs, a design, the students' own drawings | plots made by scripts in the template's font and size, diagrams scripted or drawn, each with a record of what it was made from, and a check for stale, blurry, uncredited or unused figures |
| `report` | finished drafts | the report in the university's Word template: styles, captions, cross-references and the reference list done by Word, then audited, with PDF pages to look at and dated snapshots; a copy to edit in Word for the web, and a check of what came back |
| `revise` | a Word report written without the kit, or the supervisor's notes on a chapter already in the report | the state the report is in and what to do in which order; the template's styles; typed citations, captions and numbers turned into ones Word keeps up to date; the agreed edits applied in place, with a before-and-after table for the supervisor. The original file is never changed |
| `supervisor` | meetings, emails, messages, a report returned with comments | one record per exchange, the open questions and actions, and feedback turned into rules the other skills follow; before a meeting, what to send and a draft message for the students to send |
| `progress` | what the workspace logged | the week's progress summary, every item with its evidence, which doubles as the next meeting's agenda |
| `status` | the workspace | where the thesis stands, what is left for the current part, and what to do next |
| `doctor` | the computer | a check of Windows, Python, the Python packages, Word and Git, with the fixes |

## Install

You need Windows, desktop Microsoft Word, Python 3.11 or later (with the `py` launcher) and Claude Code. In Claude Code:

```
/plugin install thesis --marketplace mcce-lab/agentic-thesis-kit
```

Or from a terminal, in two steps:

```powershell
claude plugin marketplace add mcce-lab/agentic-thesis-kit
claude plugin install thesis@agentic-thesis-kit
```

Then make an empty folder for the thesis, open it in Claude Code and type `/thesis:start`. The kit checks the computer (`/thesis:doctor` installs the Python packages it needs, after asking) and sets up the workspace. From there, each skill is one command, `/thesis:<skill>`, or a plain request such as "find papers on my topic" or "place Chapter 1 in the report". `/thesis:status` says where the thesis stands at any time.

### Update

```powershell
claude plugin marketplace update agentic-thesis-kit
claude plugin update thesis@agentic-thesis-kit
```

A workspace made by an earlier version keeps working. `/thesis:status` suggests `kit.py update` when the workspace is older than the kit: `update --dry-run` shows what it would add, and `update --set-version --brief` adds it and rewrites the workspace's `AGENTS.md`, keeping the old one in `.cache/`.

### Other agents

The skills follow the open [Agent Skills](https://agentskills.io) format, so other agents can use them with `npx skills add mcce-lab/agentic-thesis-kit`. That route installs the skills without the kit's `engine/` folder and without the Claude Code safety hook, so the skills that call the engine (`ideate`, `proposal`, `literature`, `audit`, `report`, `revise`, `supervisor`, `progress`, `experiments` and `figures`) need the plugin install.

### Bringing a report you already have

Make an empty folder, type `/thesis:start` and choose "I have a report to fix". Then `/thesis:revise` asks for the Word file and the supervisor's notes in whatever form you have them (comments in the file, an email, a photo). Close the report in Word while the kit works on it. The kit works on a copy, shows every change before it makes it, and keeps the file you brought as a read-only snapshot.

### Writing in Word for the web

The free Word in the browser can edit the report from any computer. It does not replace desktop Word, because it cannot make or update captions, citations and cross-references. Ask the kit to "prepare the report for Word online", upload the copy it makes to OneDrive, and write. When you bring the file back, the kit says what changed and which citations were lost, makes the typed ones live and checks the report. You still need one Windows computer with desktop Word, before and after. [Word for the web](docs/word-for-the-web.md) lists what works, every limit and what was not tested.

## Demo thesis

[`examples/demo-thesis/`](examples/demo-thesis/) is a fictional thesis on intrusion detection for home IoT networks, run through every skill: topic candidates and the proposal, seven real sources checked against their records with notes and a gap list, Chapter 1 in the draft format, the supervisor's records and rules, a weekly progress summary, a pilot experiment on synthetic data with its recorded runs, results table and figures, and the reference check of a report with Chapter 1 placed. Every check the kit offers passes on it.

## How it is built

- **The kit and the thesis stay apart.** The kit is installed once and updated. The thesis lives in the students' own private workspace, which the kit creates and never overwrites when it updates.
- **University rules live in packs.** Everything that belongs to one university or program (its Word template, chapters, deliverables, grading and course rules) sits in one folder under [`packs/`](packs/). A new template or another university means a new pack, not a change to the kit.
- **Word does the formatting.** The report engine drives desktop Word through its own object model, so every style, caption, field and reference is Word's. It never edits a `.docx` file's internals and never changes the template. Word for the web is a place to edit in between, not a second engine. A self-test runs every operation on a copy of each pack's template.
- **Claude Code first, other agents welcome.** The skills are plain Agent Skills; a hook adds safety in Claude Code by keeping the template, the snapshots, the files the supervisor returned and the recorded runs read-only.

The design is in [`docs/design.md`](docs/design.md), every settled decision with its reason is in [`docs/decisions.md`](docs/decisions.md), and every change is in the [changelog](CHANGELOG.md).

## Principles

- **The thesis is the students' work.** The kit finds sources, checks claims and keeps the format right. Choices and judgement stay with the students, and the drafts mark the places only they can fill.
- **No invented citations or results.** Every citation points to a source the kit found and checked, and every result to a recorded run.
- **The template is read-only.** The kit works in copies and never changes the template's styles or layout.
- **The kit never sends anything.** It drafts messages to the supervisor; the students send them.
- **Honest about AI.** Follow the university's policy on AI use. The kit does not try to fool AI detectors.

## Contributing

Contributions are welcome: a pack for another program or university, a fix, or support for another agent. [CONTRIBUTING.md](CONTRIBUTING.md) covers the setup, the project rules, adding a pack and the checks to run before a pull request. Use the [issue forms](https://github.com/mcce-lab/agentic-thesis-kit/issues/new/choose) for bugs, feature requests and new packs, and open an issue before a large change. [ACCESSIBILITY.md](ACCESSIBILITY.md) describes what the kit does for accessible reports, its known limits and how to report a barrier. Everyone taking part follows the [Code of Conduct](https://github.com/mcce-lab/.github/blob/main/CODE_OF_CONDUCT.md), and security issues are reported privately as the [security policy](https://github.com/mcce-lab/.github/blob/main/SECURITY.md) describes.

## Licence

[Apache License 2.0](LICENSE). University templates shipped in packs belong to their universities and are not covered by it; see [`NOTICE`](NOTICE).

## Note

This is a student project. It is not affiliated with or endorsed by Lebanese International University or any other university.
