# Pack: LIU MCCE

For students of the M.S. in Computer and Communication Engineering (MCCE) at Lebanese International University (LIU), writing the thesis courses CENG695A (Part A) and CENG695B (Part B).

This pack is part of agentic-thesis-kit, an independent project. It is not an official LIU tool.

## What is in it

| File | What it holds |
|---|---|
| `pack.yaml` | The program: courses, parts, deliverables, grading, chapters per part, topic domains and checks, what the first supervisor meeting needs, the proposal's sections, and the weekly progress summary's sections. Taken only from the public MCCE thesis guide, <https://mcce.khaledsaeed.tech/thesis> (read 2026-12-06). |
| `rules.md` | The template's rules (T) and the program's rules (P), each with an ID and a source. |
| `templates/cce-2025-2026/template.docx` | The CCE 2025–2026 Word template, unchanged. |
| `templates/cce-2025-2026/profile.yaml` | What the kit's engine needs to know about the template: styles, captions, chapters, page setup, and the file's SHA-256. |
| `templates/cce-2025-2026/guide.md` | What each part of the template asks for, for students and agents. |

## Topic and proposal

The kit's `ideate` and `proposal` skills read two blocks of `pack.yaml`:

- **`topic:`** The requirement (AI at the core, rule P5), the five topic checks each candidate is scored against (P9), the nine program courses as domains, and what the first meeting needs (P8): `shortlist` (three candidates get a one-page summary), `summary` (its sections: problem, gap, ML method, data, preliminary approach) and `most_cited` (each summary lists the ten most cited papers of the last five years).
- **`proposal:`** The public guide names no proposal document: Part A's first deliverable is the topic agreed with the supervisor (P3). So the block says `official: false` and gives the kit's default sections, with the plan across Parts A and B. A format the supervisor gives wins over it.

## Progress

The kit's `progress` skill reads **`progress:`**: the period (a week), how often the students meet the supervisor (weekly, from the guide) and how progress is graded (30% of CENG695A, from the guide). The guide gives no format for a progress report, so the block says `official: false` and gives the kit's default sections: done, meetings and rules, open questions and actions, next, blocked. A format the supervisor gives wins over it.

## Figures

The kit's `figures` skill reads **`figures:`**: the font (Times New Roman, the template's body font), the smallest text size in a figure at its placed size (8 pt), the minimum resolution of a photo or screenshot at its placed width (300 dpi) and the format for each kind of figure (SVG for plots and diagrams, PNG for photos and screenshots). Only the font comes from the template, so the block says `official: false`. The template's own figure rules (centred, caption below, numbered by chapter, cited in the text) are T8, T10 and T11 in `rules.md`.

## Where the template comes from

`template.docx` is the thesis template of the CCE program at LIU, as shared by the thesis coordinator in the program's thesis Classroom at the start of Part A (2025–2026 cohort). It is included byte for byte, so that students can start without looking for the file. Its SHA-256 is:

```
94b7903b2c65a670e1ee586d460896a39c715ceabd33fc90081c092232ad3bcd
```

**The template belongs to Lebanese International University.** It is not covered by the kit's Apache License (see the repository's `NOTICE`). The university can ask for its removal by opening an issue on the repository.

## Replacing the template

When the department publishes a new template:

1. Make a new folder under `templates/`, for example `templates/cce-2026-2027/`, and put the new file in it as `template.docx`, unchanged.
2. Copy `profile.yaml` from the previous template, then check every value against the new file: style names, caption samples, chapter titles and what the template asks of each (`asks:`), the title page's placeholders, anchors for the self-test, and the number of expected field errors. Write the new file's SHA-256 in `sha256`. Copy and update `guide.md` the same way.
3. Run the engine's self-test on it: `py engine/selftest.py --pack liu-mcce --template cce-2026-2027`. Every check must pass.
4. Add the template to `templates.available` in `pack.yaml`, and make it the `default` when it is the current one.

A student switches a workspace to another template by setting `template:` in their `thesis.yaml`. A report that is already placed does not move by itself: its chapters are written out as drafts (`word.py export`) and placed again in the new template.
