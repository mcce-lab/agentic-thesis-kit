# LIU MCCE rules

The rules of the template and the program, each with an ID and a source. Skills and checks point to these IDs. A supervisor's rules and the students' own decisions are not here: they live in the student's workspace (`rules/supervisor.md`, `rules/project.md`).

- **Template rules (T)** come from the CCE 2025–2026 Word template: its instruction text, its sample captions and tables, and its styles. The guide (`templates/cce-2025-2026/guide.md`) shows how to follow them.
- **Program rules (P)** come from the public MCCE thesis guide (<https://mcce.khaledsaeed.tech/thesis>, read 2026-12-06). It notes that rules can change between cohorts, so students confirm anything binding with their supervisor or the thesis coordinator.
- **Checked by** names the engine check that enforces a rule, where one exists. Everything else is checked by people.

IDs are never renumbered or reused.

## Template rules

| ID | Rule | Source | Checked by |
|---|---|---|---|
| T1 | The template file is never changed. Work in a copy. Its SHA-256 is in `profile.yaml`. | kit principle; the file itself | every engine run (hash before and after) |
| T2 | Keep the template's structure and formatting: page setup, sections, headers and footers, page numbers, styles. Replace only its instruction and placeholder text. | template instructions | audit section 1 |
| T3 | Use the template's styles for everything, and never format by hand on top of them: Body for text, Body Bulleted for bullets, Heading 1–4 for chapters and sections, Figure Style for figures, Caption below figures, Caption_table above chapter tables, table col head and table body in tables, references for the reference list. | template instructions and styles | audit sections 2 and 4 |
| T4 | Text paragraphs are justified, through the Body style. | Body style | audit section 3 |
| T5 | Chapters use Heading 1, sections Heading 2, subsections Heading 3, sub-subsections Heading 4. Never skip a level, never go below Heading 4 in a chapter, never type a heading number. Appendix titles use Heading 5 and their sections Heading 6–8. | template instructions | audit section 5 |
| T6 | Headings are typed in title case: capitals for principal words, lower case for articles, prepositions and conjunctions unless first. | template instructions | audit section 5 (warning) |
| T7 | The chapter titles are the template's, and so are the six section titles of Chapter 5 and the two of Chapter 7 (see `profile.yaml`). Other sections are the authors' choice. The template lets authors choose other titles; do so only if the supervisor agrees. | template | `word.py intake` (lists other chapter titles); people |
| T8 | Figures are centred and inline with text. The caption goes below, numbered by chapter as in "Figure 1‑1.", and ends with a period. | template sample captions | audit section 8 |
| T9 | Table captions go above the table, numbered by chapter as in "Table 1.1.", in Caption_table, which shows them in small capitals. | template sample captions | audit section 8 |
| T10 | Every figure and table is cited in the text with a Word cross-reference, and explained. | template instructions ("Figure Citation in the Text", "Table Citation in the Text") | link check section 2 (cited); people (explained) |
| T11 | Everything that numbers itself comes from Word: headings, captions, cross-references, citations, the table of contents and the lists of figures and tables. Never type a number. | template instructions | audit section 8; link check section 1 |
| T12 | References use IEEE style, numbered in the order they are first cited, in the `references` style. | template sample references | link check section 3 |
| T13 | The List of Symbols and Abbreviations lists every symbol, abbreviation and acronym used, sorted alphanumerically. | template instructions | people |
| T14 | The abstract is about 200–250 words, fits on one page, covers topic, method, results and conclusions, has no references or acronyms, and ends with up to five keywords separated by semicolons. | template instructions | people |
| T15 | Highlighted text in the template is a placeholder. No new text is highlighted. | template | audit section 6 |
| T16 | Chapter 1 opens with an overview of the chapter that cross-references its sections. | template instructions (Chapter 1 example) | people |
| T17 | Each chapter covers what the template's text asks of it: the points under `asks` in `profile.yaml`, explained in the template's `guide.md`, section 5. | template instructions (each chapter) | `kit.py checklist --chapter N`, answered with the students |
| T18 | Every master thesis covers the non-technical aspects: economical and financial, project management, ethical and social, environmental and sustainability, standards. They form Chapter 5 or are embedded in the other chapters. | template instructions (Chapter 5) | `kit.py checklist --chapter 5` |
| T19 | Chapter 7 shows only the code that is critical, of special interest or non-standard. The complete source code is given separately, in an appendix or with the report. | template instructions (Chapter 7) | people |
| T20 | The conclusion is short and introduces no new material. | template instructions (Chapter 8) | people |
| T21 | None of the template's instruction or example text stays in a finished chapter. | template instructions | `word.py intake` (counts it by chapter) |
| T22 | The title page carries the thesis title, both students with their IDs, the campus, the exact degree (one line per discipline when the two students' differ), the semester, the supervisor and the two committee members. | template (title page and "Approved By" table) | `word.py title-page --dry-run` (lists what is open) |

## Program rules

| ID | Rule | Source | Checked by |
|---|---|---|---|
| P1 | The thesis is two courses: CENG695A (Part A, fall) and CENG695B (Part B, spring), 3 credits each. | MCCE thesis guide | people |
| P2 | Students work in groups of two. | MCCE thesis guide | people |
| P3 | Part A delivers: the topic agreed with the supervisor, Chapters 1–5 complete, Chapter 6 as a preliminary design, references from the systematic literature review, and the report and presentation. | MCCE thesis guide | `status` skill |
| P4 | Part B delivers: Chapter 6 updated and detailed, Chapters 7 and 8, the abstract, dedication and acknowledgements, and the final report and presentation. | MCCE thesis guide | `status` skill |
| P5 | Whatever the domain, the topic has AI at its core. | MCCE thesis guide | `ideate` skill (scored for each candidate); people |
| P6 | The highlighted parts of the template (dedication, acknowledgements, abstract, Chapters 7 and 8) are filled in Part B. | MCCE thesis guide | people |
| P7 | References found with an AI tool are verified in a database before use. | MCCE thesis guide | `write` skill (verification step) |
| P8 | For the first meeting, the students bring three candidate topics, each with the ten most cited papers of the last five years and a one-page summary: problem, gap, ML method, data and a preliminary approach. | MCCE thesis guide (first meeting) | `ideas.py check` |
| P9 | A candidate topic passes the topic checks: AI at its core; data, a simulator or hardware available; a clear baseline; a gap named in recent papers; doable by two students in about seven months. | MCCE thesis guide (topic checks) | `ideas.py check` (each check scored, with evidence); people |
| P10 | The students meet their supervisor weekly, and weekly progress is 30% of the CENG695A grade. | MCCE thesis guide | `progress` skill (a weekly summary with evidence); `supervisor` skill (a record per meeting) |
