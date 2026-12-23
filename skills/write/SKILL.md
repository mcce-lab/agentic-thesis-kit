---
name: write
description: Write or revise a thesis chapter or section from the students' sources, in a thesis workspace made by agentic-thesis-kit. Use for drafting, revising, editing how the text reads, checking claims against sources, or checking a draft for copied wording. Every section goes through five steps - read the rules, draft from sources, verify, edit for reading, overlap check - and ends as a Markdown draft in drafts/ that the report skill can place in Word.
---

# Write a chapter

The kit's folder is `${CLAUDE_PLUGIN_ROOT}`. Run its scripts with `py` on Windows (never `py -I`), `python3` elsewhere. The workspace is the folder with `thesis.yaml`.

A chapter that is already in the report is changed there, with the `revise` skill; its new text still goes through steps 0 to 4 below (`word.py export --chapter N` writes the chapter as Markdown for the checks).

Every section goes through all five steps, in order. Do not skip the edit or the overlap check because a section is short. Work on one chapter at a time; finish and check it before starting the next.

## 0. Read the rules, every time

Read these before writing, and follow them over anything in this skill that disagrees:
1. `thesis.yaml`: the pack, the template, the part.
2. The template guide, `packs/<pack>/templates/<template>/guide.md` in the kit: its section for this chapter says what the chapter must contain and what the template's sample text asks for. `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" checklist --chapter N` prints the same points one by one.
3. The pack's `rules.md`: the program's rules.
4. The supervisor's and the students' rules for writing: `py "${CLAUDE_PLUGIN_ROOT}/engine/supervisor.py" rules --for write`. It prints the active rules from `rules/supervisor.md` and `rules/project.md` that apply to writing, and how each is checked. Follow every one, and say in your report to the students which ones the draft follows. A rule that would change the template: stop and ask.
5. `drafts/README.md`: the draft format the report skill reads.
6. Earlier chapters' drafts: their `## Promises this chapter makes`, which this chapter may have to keep.

## 1. Draft from sources

- Write the draft as `drafts/chN_<short-name>.md` in the format of `drafts/README.md`: `##`, `###`, `####` headings with their numbers, `[@key]` citations, `[XREF: ...]` cross-references, `[FIGURE ...]` and `[TABLE ...]` blocks.
- Use only what is in the workspace: `sources/papers/`, `notes/`, `ideas/`, and the students' own results.
- **Results come from recorded runs, never typed** (Chapters 6 and 7 above all). A result in a sentence carries its run, `0.91 [RUN: E1/pca f1 mean]`; a results table is pasted from `py "${CLAUDE_PLUGIN_ROOT}/engine/experiments.py" table E1 ...` with its `<!-- RUNTABLE -->` line. A result not yet run is `[AUTHORS: result of E2]`, and what a result means is `[AUTHORS: ...]` until the students write it. The `experiments` skill makes the runs and tables.
- Cite with keys from `sources/references.bib`. If a source is not there, add it with the `literature` skill (`py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py" add DOI --subject S --why W`), which checks it against its registered record and writes the entry, then cite it. **Never invent a citation, a key, a number or a quotation.**
- Write about a source in your own words, from understanding it, not by editing its sentences. Word-for-word text goes in quotation marks, with a citation.
- Follow what the template asks each chapter to do (the guide). For example, an introduction says why the domain matters; a problem statement says what specific problem the thesis solves.
- State a gap with its scope: "among the N studies reviewed, none measured X on Y", not "no paper has studied this".
- Never type a figure, table, section, chapter or citation number: use the markers. Word numbers everything when the draft is placed.
- Figures go in `drafts/figures/`, each made or brought in by the `figures` skill with its record (`NAME.fig.yaml`). A figure based on a paper is redrawn and its caption ends "Adapted from [@key]."
- End the draft with `## Abbreviations used` (each abbreviation the chapter uses: `- ABBR: Meaning`), `## Changes` (dated lines), and, if useful, `## Notes` (open questions, unverified items) and `## Promises this chapter makes` (what later chapters must deliver).

## 2. Verify every claim

- Run the number check: `py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py" claims drafts/chN_<name>.md`. It looks up every number in each cited sentence and table row in the cited sources' text and notes, and gives the page. Resolve every number it does not find: fix it, fix the citation, or show where the source has it. Numbers in sentences without a citation must be the students' own results, and every result carries its `[RUN: ...]` marker: the claims check counts those as traced, and `py "${CLAUDE_PLUGIN_ROOT}/engine/experiments.py" check` compares each with its run. Run it when the draft has results, and fix every `!!` line.
- Check every claim against the PDF or the note it came from, not against memory. Note where it is (page, table, section).
- Check that each cited work says what the sentence claims, at the right scope (the dataset, the setting, the model size, the year).
- Prefer peer-reviewed sources. Say when a source is a preprint if the claim depends on it.
- Articles, blog posts and vendor pages support motivation and context, not research claims.
- Flag anything not verified to the students, in the draft's `## Notes` and in your message. Never leave it silently in the text.

## 3. Edit for reading

Edit for how the text reads to the committee. Keep every technical term, number and citation exact: never swap a term for a synonym.

| Problem | Example | Instead |
|---|---|---|
| Claimed importance | "a pivotal shift", "underscores the importance of" | State the finding or its effect |
| Empty closing clause | "..., highlighting its relevance" | Delete it, or give a sourced interpretation |
| Vague attribution | "experts argue", "widely regarded" | Name the source and its scope |
| Vague relation | "linked to", "associated with" | Say cause, correlation or co-occurrence |
| Inflated verbs | "serves as", "stands as", "boasts" | "is", "has" |
| Stock words in clusters | "delve", "crucial", "landscape", "leverage" | Plain words |
| Invented contrast | "not merely X, but Y" | State the claim |
| Reflex triplets | "fast, reliable and scalable" | List what the evidence supports |
| Synonym cycling | study, work, investigation, paper for one thing | Repeat the plain term |
| Formula endings | "Despite these challenges, the future is promising" | End on findings and specific open questions |
| Summaries that repeat the section | "In summary, this section showed..." | Delete, unless the template asks for one |
| Chatbot leftovers | "Here is...", placeholders, stray Markdown | Remove or fill in |

Also:
- Prefer short sentences and defined terms. Vary sentence shape only where it has become repetitive.
- Add critical appraisal: what a result means for this thesis and where it falls short.
- Mark what only the students can write with `[AUTHORS: ...]`: their decisions, their results, the problems they met, their judgement. Generic text cannot replace these.

These patterns follow Wikipedia's "Signs of AI writing" advice page, which treats them as signs of weak writing, not proof of authorship. One use is not a problem; look for clusters.

**Limits:** do not tune text against AI detectors or report detector scores as a goal. No invisible characters, look-alike letters or automatic word swapping. Make no promise about what a detector will say.

## 4. Overlap check

Run it on the edited draft before it goes into the report.

1. Extract the papers' text once (again only when papers are added; files already there are skipped):
   ```
   py "${CLAUDE_PLUGIN_ROOT}/skills/write/scripts/pdftext.py" .cache/papers_text sources/papers
   ```
2. Check the draft:
   ```
   py "${CLAUDE_PLUGIN_ROOT}/skills/write/scripts/overlap_check.py" drafts/chN_<name>.md --sources .cache/papers_text
   ```
   For text already placed in the report, export it first, read-only: `py "${CLAUDE_PLUGIN_ROOT}/engine/word.py" text .cache/thesis.txt`, then check `.cache/thesis.txt`.

It reports runs of 8 or more words shared with a paper. Deal with every run:
- **Copied wording:** put it in quotation marks with a citation, or rewrite it from understanding the source, and cite it.
- **Standard terms and titles** (a dataset's or a method's name): leave them.
- **Quoted text that is already cited:** leave it.

Rewriting only to break up a match does not fix copying; a close paraphrase still needs its source. Say what the check cannot see when you report the result: paraphrase, web pages, and papers without a PDF in `sources/papers/`. A clean result does not prove the text is original; step 1 is what makes it so.

## 5. Hand over

- Go through the chapter's checklist (`kit.py checklist --chapter N`) and tell the students which points it answers, where, and which it does not.
- Add a dated line to the draft's `## Changes` and to `log/CHANGELOG.md`.
- Check that every `[@key]` is in the bib: `py "${CLAUDE_PLUGIN_ROOT}/engine/word.py" place drafts/chN_<name>.md --chapter N --dry-run` lists the blocks and any key missing from the bib (it needs no Word).
- Tell the students what is unverified and what needs `[AUTHORS: ...]` input, then offer the `report` skill to place the chapter in Word.
