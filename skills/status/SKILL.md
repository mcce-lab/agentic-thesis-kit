---
name: status
description: Say where a thesis workspace stands and what to do next. Use when a student asks "where am I", "what's next", "what's left for Part A", or opens their thesis folder after a break. Reads thesis.yaml, the pack's deliverables, the drafts, the logs, the supervisor's rules and the report's last check, and checks that the template is unchanged. Changes nothing unless the student agrees.
---

# Where the thesis stands

The kit's folder is `${CLAUDE_PLUGIN_ROOT}`. Run its scripts with `py` on Windows, never `py -I`.

## 1. Gather the facts

Run `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" status`. It prints the pack, template, part and stage; whether the template and its workspace copy are unchanged; the number of bib entries and PDFs; the catalogue's counts (included, candidates, excluded), the notes and whether there is a gap list; the topic candidates, their summaries and the students' choice; the proposal and how many of its sections are written; the exchanges with the supervisor, the active rules, the open questions and actions, and the progress summaries; the experiments (planned, run, counted, failed, excluded, and those with no counted run yet), the datasets and the figures (stale ones, and pictures with no record); the drafts; the report's last save; the snapshots; the result of the last report check; and the result of the last reference check (`log/checks/`), with whether the report changed since.

If it says a template **CHANGED**: stop. Tell the student the template must never change and that it has to be restored (from the pack, or from git) before any other work. Nothing else matters until then.

Then read, in this order, and only what exists:
1. `thesis.yaml`: the part, the stage, the entry point.
2. The pack's `pack.yaml`: the current part's `deliverables`, and `chapters` (which chapter belongs to which part). The pack is named in `thesis.yaml`; its folder is `${CLAUDE_PLUGIN_ROOT}/packs/<pack>/`, or `packs/<pack>/` in the workspace if the students keep their own copy.
3. The supervisor layer: `py "${CLAUDE_PLUGIN_ROOT}/engine/supervisor.py" open` (the open questions and the actions not done) and `py "${CLAUDE_PLUGIN_ROOT}/engine/supervisor.py" check` (whether the records, rules and questions link up and the settings match the rules).
4. The last ten entries of `log/CHANGELOG.md`, the newest record in `log/meetings/`, and the newest summary in `log/progress/`.
5. Each draft in `drafts/`: its `## Changes` list (the last entry says how far it got) and its `## Notes`.

## 2. Tell the student

In a short message, plain language:
- **Where they are:** the part and stage, what is done (drafts written, chapters placed, sources collected), and the last check's result.
- **What is next:** the one or two next steps, from the part's deliverables and the stage. Name the skill that does each (`ideate` for topic candidates, `proposal` for the proposal, `literature` to find and note sources, `audit` to check them, `experiments` to plan, run and record experiments, `figures` for plots and diagrams, `write` for a chapter, `report` to place and check it, `revise` for a report they brought or notes on a chapter already in it).
  - With the entry `fix` and the report still the empty template: `revise`, which starts by reading the students' Word file. With an intake in `log/checks/`, its list says what is left. With open comments or notes from the supervisor on a chapter in the report: `revise`.
  - With a copy of the report out in Word for the web (`kit.py status` notes it): ask whether the students are done with it. If so, `report` brings it back; until then nothing else changes the report.
  - At the stage `ideate`: with no candidates yet, `ideate`; with candidates but no choice, the students choose (often after the first supervisor meeting, with the summaries in `ideas/`); with a choice, `proposal`. `py "${CLAUDE_PLUGIN_ROOT}/engine/ideas.py" check` says what the candidates still lack.
  - With experiments planned but no counted run, or in Part B before Chapter 7: `experiments`. With stale figures, or results without figures: `figures`. `experiments.py check` and `figures.py check` say what is wrong.
  - At the stage `proposal`: with no `drafts/proposal.md`, `proposal`; with sections not written yet or a check that does not pass (`ideas.py check`), finish it with `proposal`; with a finished proposal, `literature`, which takes its research questions. For what each included source still lacks (a PDF, its text, a note), run `py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py" list`.
- **What needs them:** open questions for the supervisor and actions past their date (the `supervisor` skill), a setting that does not match a rule, unverified sources or numbers flagged in the drafts, a lock file showing the report may be open in Word, and a reference check that needs attention or is older than the report. Before a report is sent to the supervisor, list the active rules marked `people` (`supervisor.py rules --for report`) for the students to check on the pages, and suggest the reference check (the `audit` skill, check 6) if the report changed since the last one.
- **The week:** if the week has no summary in `log/progress/` yet and the program grades weekly progress (the pack's `progress:`), suggest the `progress` skill.
- **An older workspace:** if `kit.py status` notes that the workspace was made with an older kit, run `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" update --dry-run` and show what it would add. Run `update` (with `--set-version`, and `--brief` if it notes that `AGENTS.md` predates the kit's skills) only after the students agree; it never overwrites, and `--brief` keeps the old brief in `.cache/`.

Do not invent progress. If something cannot be told from the files, say so.

## 3. Update the stage, only if the student agrees

If the work has moved on (for example, every Part A chapter is drafted), suggest the new `stage:` value (ideate, proposal, literature, write, report). Change `thesis.yaml` only after the student says yes, and add a line to `log/CHANGELOG.md` with the date.
