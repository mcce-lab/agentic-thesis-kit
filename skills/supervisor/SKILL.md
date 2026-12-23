---
name: supervisor
description: Keep what the supervisor says and sends, in a workspace made by agentic-thesis-kit. Use after a meeting, an email, a message, a voice note or a report returned with comments ("the supervisor said ...", "here are my meeting notes", "he sent the chapter back"), and before one ("prepare for the meeting", "what do we send"). Writes one dated record per exchange, turns decisions into rules the other skills follow (each with its scope, check and source), keeps the questions and the actions, and drafts what to send. Never sends anything and never adds a rule the students did not agree to.
---

# The supervisor

The kit's folder is `${CLAUDE_PLUGIN_ROOT}`. This skill uses the engine `py "${CLAUDE_PLUGIN_ROOT}/engine/supervisor.py"` (written `SUP` below), and for a returned Word file `py "${CLAUDE_PLUGIN_ROOT}/engine/word.py"` (written `WORD`). Run them with plain `py` (never `py -I`) from inside the workspace (the folder with `thesis.yaml`). Write each command out in full every time, one command per call: do not put it in a shell variable or chain several commands. Each command's result decides the next step.

## Rules that are never broken

1. **Nothing is invented.** A record holds what the students give you: their notes, a photo you transcribe, a transcript, an email, the comments in a file. Where something is unclear, ask; do not fill gaps with what a supervisor "usually" wants.
2. **The students decide.** Propose each rule, setting, question and action, and add it only after they agree. A point they are not sure they understood becomes a question, not a rule.
3. **The template never changes.** A rule that would change the template's structure, styles, fonts or layout is not applied: stop, tell the students, and let them confirm it with the supervisor. Record it as a question.
4. **The kit never sends anything** (D43). Draft a message; the students send it themselves.
5. **Files the supervisor sent back stay unchanged.** Keep them with `SUP keep`; never edit, convert or overwrite one. Work on the working report (`report/thesis.docx`), not on the returned copy.
6. **Private stays private.** The supervisor's words, names and files stay in the workspace. Do not paste them anywhere else.

## 0. Read first

1. `thesis.yaml` (the pack, the part, the stage and the `report:` settings).
2. `rules/supervisor.md` and `rules/project.md` (their legends say what each column means), `log/questions.md`, and `log/meetings/README.md` (the record format).
3. The newest record in `log/meetings/`, and what is still open: `SUP open`.
4. The pack's `rules.md` (`${CLAUDE_PLUGIN_ROOT}/packs/<pack>/rules.md`): the program's rules, so a supervisor rule that repeats one is not added twice.

Then ask which path this is: **after an exchange** (section 1) or **before one** (section 2). Old notes or emails the students bring in are taken one exchange at a time, oldest first, through section 1.

## 1. After an exchange

### 1.1 Take in what the students give

| What they give | How to take it in |
|---|---|
| Notes they typed | read them as they are |
| A photo of handwritten notes | transcribe it, show the transcription, and ask the students to correct it before using it |
| A voice message | the kit has no speech-to-text: ask for their transcript or summary, and say in the record that the notes are a summary |
| An email or a chat message | read the text they paste or the file they give |
| A Word file with comments or tracked changes | `WORD comments PATH --out .cache/comments.md`: every comment (`C1`, `C2`, ...) and tracked change (`T1`, `T2`, ...) with its heading and page, read through Word; nothing is accepted or changed. Keep these IDs in the record: the `revise` skill answers each note by its ID |
| A marked-up PDF | read it; list each mark with its page |

Ask what is missing: the date, the channel, who took part, which snapshot was reviewed (its version from `report/VERSIONS.md`).

### 1.2 Write the record

1. Make the skeleton: `SUP new "SHORT TITLE" --channel CHANNEL --date YYYY-MM-DD --who "WHO" --reviewed "WHAT" --notes-from "WHERE THE NOTES COME FROM, AND BY WHOM"`. The channel is `meeting`, `email`, `message`, `voice`, `comments` or `sent`. `--reviewed` is a snapshot by its version and SHA-256 (from `report/VERSIONS.md`), or `nothing`.
2. Under `## What was said`, write one point per line, in the students' words, close to what they gave. Do not soften or strengthen what the supervisor said.
3. Mark each point that decides something. Leave the mark for now (`→ ?`) and settle it in 1.3.
4. Under `## Actions`, one row per thing to do: what, who, by when (a date, or `next meeting`), `no`.
5. If the supervisor sent a file back, keep it: `SUP keep PATH-TO-FILE RECORD-NAME`. It is copied next to the record, read-only, with its SHA-256 in the record.

### 1.3 Turn decisions into rules, questions or nothing

Go through the marked points with the students, one at a time. For each, propose one of:

- **A rule.** Propose its text (short, checkable, in the supervisor's sense), the skills it applies to and how it is checked:
  - **Applies to:** the skills that must follow it (`write` for how text is written, `report` for anything in Word, `literature` for sources, `ideate` and `proposal` for the topic and the proposal), or `all`.
  - **Check:** `report.<setting> = <value>` when a `thesis.yaml` setting does it (`report.table_design.style = Grid Table 4 - Accent 1`, `report.keep_tables_whole = true`, `report.figure_width = 0.9`); a kit check (`audit`, `xrefs`, `claims`, `verify`, `check-notes`, `ideas check`, `experiments check`, `figures check`) when one already tests it; otherwise `people`. A rule about results ("report three seeds") applies to `experiments` and `write`; one about figures ("use the department's colours") applies to `figures`, and a palette is the setting `report.figure_palette`.
  - A rule that only repeats the template or a program rule is not added: say which rule already covers it.
  - After the students agree: `SUP rule add "TEXT" --applies SKILLS --check CHECK --source RECORD-NAME`.
  - A rule that changes an earlier one: `SUP rule replace S3 "NEW TEXT" --source RECORD-NAME` (it keeps the old rule, marked as replaced). A rule the supervisor dropped: `SUP rule withdraw S3 --source RECORD-NAME`.
  - A rule whose check is a setting: show the change it makes to `thesis.yaml`, and after the students agree, `SUP apply S7`. Until then `SUP check` lists the mismatch.
- **An answer to a question** in `log/questions.md`: `SUP question answer Q2 RECORD-NAME` (add `--rule S7` if the answer became a rule).
- **A new question**, when the point is unclear or would change the template: `SUP question add "TEXT"`.
- **Nothing:** the point decides nothing for the report or the work (`→ no rule`).

Then write the mark at the end of each point in the record: `→ S7`, `→ Q3`, `→ S7, Q2` or `→ no rule`. Every rule from this record must appear in one of its points.

### 1.4 Check and report

1. `SUP check`. Fix what it lists (a missing field, a mark with no rule, a setting that does not match after the students agreed) until it ends with `RESULT: PASS`. A note about a rule whose source is not a record is fine for rules written before the kit kept records.
2. Tell the students, in a short message: the record's file, the rules added or changed (with the skills they apply to), the settings changed, the questions opened or answered, the actions with their dates, and any point you were not sure about.
3. Notes that ask for changes to a chapter already in the report are answered with the `revise` skill, which ends in a before-and-after table to send back.
4. If the exchange changes what is next (a chapter approved, a rewrite asked for), suggest it, and suggest a `stage:` change in `thesis.yaml` only if a stage is done. Change it only after they say yes, with a line in `log/CHANGELOG.md`.

## 2. Before an exchange

1. **What changed since the last exchange:** the newest record's date, then `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" progress` (this week) and, if the last exchange was earlier, `--week` for the weeks in between. Or the newest summary in `log/progress/` (the `progress` skill writes one).
2. **What is open:** `SUP open`: the questions and the actions not done. Ask the students which questions to raise, and whether any new ones should be added (`SUP question add`).
3. **What to send, if anything:** a snapshot of the report and its PDF, made with the `report` skill (`WORD snapshot`, then `WORD pdf`). Name it by its version and SHA-256 from `report/VERSIONS.md`. The snapshot itself is never edited. Before it is sent, check its references and citations with the `audit` skill's check 6 (`py "${CLAUDE_PLUGIN_ROOT}/engine/refcheck.py" run report/versions/FILE.docx --hidden`), and tell the students what still needs attention.
4. **What changed in the report,** if they saw an earlier version: the before-and-after table of the last round of edits (`log/checks/<date>-edits-<name>.md`), or `WORD compare report/versions/OLD.docx --marked .cache/changes.docx`, a copy with every difference as a tracked change.
5. **A draft message,** short and polite, in the students' voice: what they send, what changed since the last exchange, the questions, numbered. Show it; the students edit it and send it themselves.
6. **After they say it went:** a `sent` record (`SUP new "TITLE" --channel sent --date ... --reviewed "v05, sha256 ..."`), with what was sent, to whom, by which channel, and the questions as points ending in `→ Q1` and so on. Then `SUP question asked Q1 RECORD-NAME` for each question asked, and `SUP check`.

## What the checks cannot judge

`SUP check` proves that every record, rule, question and file links up and that the settings match the rules. It cannot tell whether a record says what the supervisor meant, or whether a rule marked `people` was followed: the students check those, and `status` lists the `people` rules before a report is sent.
