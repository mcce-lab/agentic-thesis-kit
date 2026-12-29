---
name: start
description: Start a thesis workspace in the current folder with agentic-thesis-kit. Use when a student says they want to start their thesis, set up the kit, or begin a new thesis folder. Asks where the students are and which program pack to use, checks the machine (Word, Python, packages), then creates the workspace (thesis.yaml, the brief, folders, a read-only copy of the university's Word template and a working report). Never overwrites anything.
---

# Start a thesis workspace

The kit's folder is `${CLAUDE_PLUGIN_ROOT}` (in Claude Code; with another agent, the folder this kit was installed in). Run its scripts with `py` on Windows, never `py -I`.

Work through the steps in order. Each step says what must be true before the next one. Look at files with the agent's own file tools (read, list, search), not the shell: they work under restricted permissions. Use the shell only for the kit's commands.

## 1. Check the folder

- Look for `thesis.yaml` in the current folder and the folders above it, with the file tools (for example a search for `thesis.yaml` in each folder above). If one exists, this is already a workspace: say so, run the `status` skill instead, and stop.
- List what is in the folder. If it is not empty, show the student the list and ask whether to make the workspace here anyway. The kit never overwrites a file, but the student should know what is already there.

## 2. Ask the student

Ask these together, in one message (use a question form if the agent has one). Say the names are kept only in this folder.

1. **Where are you?** One of: I have nothing yet (`nothing`), I have an idea (`idea`), I have my sources (`sources`), I only need to write the report (`report`), I have a report to fix (`fix`).
2. **Which program?** Show the packs: `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" packs`. If the student's program has no pack, say that only the listed programs are supported for now, and stop.
3. **Which part** of the course is under way (A or B), if the pack has parts.
4. **The team's names** (optional), the **supervisor's name** (optional) and a **working title** if there is one.

## 3. Check the machine

Run `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" doctor`.

- Every line `[ok]`: go on.
- Missing Python packages: show the list and ask the student whether to install them for their user account. Only after a clear yes, run `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" doctor --install`, then run `doctor` again.
- No Word or not Windows: say that writing and sources work anywhere, but placing text in the Word report needs Windows with desktop Word. Once a report exists, it can be edited on any computer in the free Word for the web and brought back (the `report` skill), so one Windows computer in the group is enough. Go on if the student agrees.
- Anything else: explain it in one sentence and follow the `doctor` skill.

## 4. Create the workspace

```
py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" init . --pack PACK --entry ENTRY [--part A|B] [--member "NAME" ...] [--supervisor "NAME"] [--title "TITLE"]
```

Check the output: every file is listed as `made` or `kept`, and it ends with `template copy checked`. If it says the folder is already a workspace, stop and run `status`.

What it makes: `thesis.yaml`, `AGENTS.md` and `CLAUDE.md` (the brief for agents), `rules/supervisor.md` and `rules/project.md`, `sources/references.bib`, `drafts/README.md` (the draft format), `notes/README.md` (the note format), `ideas/README.md` (the format of the topic candidates), `report/template/template.docx` (read-only), `report/thesis.docx` (the working report), `report/VERSIONS.md`, `log/CHANGELOG.md`, `log/questions.md` (questions for the supervisor), `log/meetings/README.md` (the format of a record of an exchange with the supervisor), `experiments/plan.md` and `experiments/README.md` (the experiment plan and the format of the runs), `data/datasets.yaml` (the register of datasets), `code/README.md`, `.gitignore` (which keeps `data/` out of git), and the folders `ideas/`, `sources/papers/`, `notes/`, `drafts/figures/`, `drafts/edits/`, `code/figures/`, `data/`, `experiments/runs/`, `report/versions/`, `log/meetings/`, `log/progress/`, `.cache/`.

## 5. Offer version control

Ask whether to keep the workspace in a private git repository (recommended). Only after a yes: `git init`, then a first commit of everything. Tell the student that git cannot merge Word files, so only one person changes the report at a time. Never push anywhere without their OK.

## 6. Say what comes next

Give the student a short summary: where the workspace is, what was made, and the next step for their entry point.

| Entry | Next step |
|---|---|
| `nothing` | Choose a topic with the `ideate` skill (`/thesis:ideate`): three to five candidates from a program course or an interest, each checked against recent papers and the program's topic checks, with one-page summaries for the first supervisor meeting. |
| `idea` | Write the proposal with the `proposal` skill (`/thesis:proposal`): it checks the idea like a candidate, includes its first sources, agrees the research questions and writes `drafts/proposal.md`. |
| `sources` | Bring the sources in with the `literature` skill: a folder of PDFs or a BibTeX or Zotero export. Each is checked against its record, filed and noted. |
| `report` | Write a chapter with the `write` skill, then place it with the `report` skill. If some chapters are already in Word, start with the `revise` skill. |
| `fix` | Take the report in with the `revise` skill (`/thesis:revise`): it reads the Word file, says what state it is in and what to do in which order, keeps the original untouched, and answers the supervisor's notes with edits the students agree to. Ask for the Word file, and for the notes in whatever form they have them. |

Whatever the entry: after each meeting or message from the supervisor, the `supervisor` skill (`/thesis:supervisor`) keeps it as a record and turns its decisions into rules the other skills follow; each week, the `progress` skill (`/thesis:progress`) writes the week's summary from what the workspace logged. When the experiments start (Part B, or earlier for a pilot), the `experiments` skill (`/thesis:experiments`) writes the plan and records every run, and the `figures` skill (`/thesis:figures`) makes the plots and diagrams.

A workspace made by an older kit is brought up to date with `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" update --dry-run`, then `update --set-version --brief` after the students agree (`--brief` rewrites `AGENTS.md`, keeping the old one in `.cache/`).

Read the pack's template guide (`templates/<id>/guide.md` in the pack) before writing any chapter.
