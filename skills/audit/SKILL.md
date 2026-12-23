---
name: audit
description: Check a thesis's sources and claims, in a workspace made by agentic-thesis-kit. Use before a draft is handed in or placed in the report, before a report goes to the supervisor, when a student asks whether their references are right, whether a link still works, whether a source really exists or says what the text claims, whether a paper was retracted, or how well their sources cover the field. Checks each bib entry against its registered record, every number in the drafts against the cited sources, the notes and the gap list, the coverage of the field, and the report's own reference list and citations (every link, landing page and record, and every cited sentence against its source). Reports only; changes nothing without the students' agreement.
---

# Audit the sources and claims

The kit's folder is `${CLAUDE_PLUGIN_ROOT}`. The engine is `py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py"` (written `LIT` below). Run it with plain `py`, never `py -I`, from inside the workspace. Write each command out in full, one per call.

The audit **reports and never edits** (decision D27). Every check writes its report to `.cache/audit/`. A fix is made only after the students agree to it, and a cited key never changes.

First read the rules about sources and claims: `py "${CLAUDE_PLUGIN_ROOT}/engine/supervisor.py" rules --for audit`. A supervisor's rule (only peer-reviewed sources, no sources older than a given year) is checked with the rest, and its findings are reported like the others.

Run the checks in this order. Each one ends with a `RESULT:` line. Checks 1 to 5 read the drafts and the sources; check 6 reads the report in Word, and is the one to run before a report goes to the supervisor, after references were added to it, or when the students ask about the report's references. When the students ask only about the report's references (for example `/thesis:audit report`), run check 6, then report (7).

## 1. Every source exists and its entry is right

```
py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py" verify
```

For each bib entry it fetches the registered record again (by DOI or arXiv ID, or by title for an entry with neither) and compares the title, authors, year, venue, type, volume and pages. It also checks the drafts, the bib and the catalogue against each other.

| Finding | What to do |
|---|---|
| `FAIL ... NOT FOUND` | The work could not be found. Search for it (`LIT search "TITLE"`). If it does not exist, the citation must go: tell the students at once. |
| `FAIL title does not match` / `first author differs` | The entry names the wrong work, or the DOI is wrong. Find the right record; never just copy the record's title over the entry. |
| `FAIL ... RETRACTED` | The work was retracted. It must not be cited as evidence. Tell the students which sentences cite it. |
| `WARN year / venue / pages / volume` | Correct the entry from the record, after the students agree. |
| `WARN cited as a preprint, but it is published` | Offer to cite the published version (add its DOI with `LIT add`). The key stays. |
| `FAIL ... cited in ... but is not in the bib` | A draft cites a key with no entry: find and add the source, or remove the citation. |
| `WARN ... the catalogue excludes it` | The students excluded a source they cite: ask which is right. |
| `INFO a web page or software` | No registry holds it. Open the URL and check it by hand. |

## 2. Every number in the drafts is in a cited source

First bring the sources' text up to date:

```
py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py" text
```

It extracts the text of every PDF in `sources/papers/` that has none, and extracts again any text whose pages do not match its PDF (text made by an older kit). Then, for each draft in `drafts/`:

```
py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py" claims drafts/chN_name.md
```

It checks every number in each cited sentence and table row against the cited sources' text (`.cache/papers_text/`, made by `LIT fetch` and `LIT text`) and their notes, and gives the page where each number was found (`--verbose` lists them all).
- **Not found in any cited source:** read the sentence and the source (`LIT read KEY --find "WORDS"` shows each place a phrase occurs, with its page). Either the number is wrong, the citation points to the wrong source, or the source writes it differently (a percentage as a fraction, say). Report which, with the page.
- **Not checked (no text and no note):** get the paper's text (`LIT fetch`, or a PDF the students download), or write its note, then run the check again.
- **Numbers in sentences without a citation:** each is either the students' own result, or it needs a citation. A result must carry its run (`[RUN: ...]`) or come from a generated results table: the claims check counts those as traced to runs.
- **Results:** if the workspace has experiments, run `py "${CLAUDE_PLUGIN_ROOT}/engine/experiments.py" check`. It compares every `[RUN: ...]` result and every generated table cell with the recorded runs, and checks the plan, the datasets' hashes and the runs' records. Report each `!!` line, and the notes: experiments planned with no runs, runs whose code had uncommitted changes, and test runs made before the last validation run (a choice made after seeing test results makes them optimistic). Also run `py "${CLAUDE_PLUGIN_ROOT}/engine/figures.py" check`: a plot made before its runs changed shows old results.
- **Rounded:** fine, unless the rounding changes the meaning.

A found number does not prove the sentence right. Then check the claims themselves:

## 3. Every cited sentence says what its source says

The `claims` report counts the cited sentences with no number. Read each cited sentence against its note, or against the source's text where the note is silent. Check:
- the source says it, at the same scope: the dataset, the setting, the model size, the year;
- a preprint is named as a preprint where the claim depends on it;
- motivation sources (articles, vendor pages) are not used for research claims.

**Many sentences:** in Claude Code, give each chapter (or each source) to a subagent, with the draft, the notes and the text paths. Ask it to return, for each cited sentence, "supported", "partly supported" or "not supported", with the page. Read every "partly" and "not supported" yourself before you report it.

## 4. The notes and the gap list

```
py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py" check-notes
```

It checks that each note's facts have IDs and a location, that their numbers are in the source's text, and that every `key:ID` in `notes/gaps.md` exists. It does not check the page a fact gives: to check one, run `LIT read KEY --find "WORDS"`, which gives the PDF page. Report a wrong page; do not change a note without the students' agreement.

## 5. Coverage of the field

```
py "${CLAUDE_PLUGIN_ROOT}/engine/lit.py" coverage
```

It lists the included sources by year and kind, the works that several included sources cite but the catalogue lacks, and the most cited works that cite the set. These are leads, not proof of a gap. Say which ones the students should look at, and why. Adding them is the `literature` skill's work.

## 6. The report's references and citations

This check reads the report itself, through Word and read-only (decision D59), so it needs Windows and desktop Word. It follows only citations made by Word's own cross-references: if it reports citations typed by hand or made by a reference manager, make them live first (the `revise` skill, section 4). It checks what the students' readers will see: every entry in the report's reference list and every citation in its text, tables and captions.

```
py "${CLAUDE_PLUGIN_ROOT}/engine/refcheck.py" run --hidden
```

It takes `report/thesis.docx`, or a snapshot (`refcheck.py run report/versions/FILE.docx --hidden`, the version the supervisor will read). The records are asked for again, as in check 1; the pages it opened are cached in `.cache/scholar/` (`--refresh` opens them again, `--offline` uses only the cache, and `--only KEY,KEY` checks only those entries again). It ends with `RESULT: PASS` or `RESULT: ATTENTION: N item(s)`. The report of the check is `log/checks/<date>-references-<name>.md`. It lists everything, the correct entries and citations too, so the students can see what was checked.

**The entries** (decision D60). For each entry it checks:
- the entry's text is the bib's, in the citation style (a difference means the bib changed after the entry was placed: `WORD sync-refs`, after the students agree);
- it has a locator (a DOI, an arXiv ID or a URL) and, for a web page, software or a dataset, an access date (IEEE asks for one);
- its link opens and lands on the right page: the page's title against the entry's title;
- a DOI is registered (doi.org), and the record (Crossref, DataCite, arXiv, OpenAlex) matches the entry, as in check 1;
- an arXiv entry's cited version exists and is not withdrawn, with its licence (it matters for a figure adapted from a paper);
- a GitHub link's repository and pinned commit exist;
- the source has text in the workspace for its claims.

| Finding | What to do |
|---|---|
| `FAIL HTTP 404: the link is broken` / `doi.org does not know this DOI` / `no such commit` | The link is broken. Find the right one (`LIT search "TITLE"`, the repository's history) and propose the fix. |
| `FAIL cites v3, but the latest is v2` / `arXiv has no paper with this ID` | The arXiv ID or version is wrong: check it on arXiv and propose the fix. |
| `FAIL the entry's bookmark ... names no key in the bib` | The entry was typed by hand, or its source was removed from the bib: put the source back, or rebuild the list from the bib (`WORD sync-refs`, the `report` skill). |
| `WARN the entry differs from the bib` | The bib changed after the entry was placed. Check the bib, then `WORD sync-refs` on a test copy (the `report` skill). |
| `WARN year / venue / type` | As in check 1. |
| `BY HAND` | The site refused an automated reader, or showed a robot check. **Never work around it** (no other user agent, no captcha). Ask the students to open the link in a browser, or open it in the browser yourself if they want, and record the result in `log/checks/verdicts.yaml` under `links:` (below). |
| `WARN no answer` / `not checked` | A service did not answer: run the check again later (`--only KEY`). |
| `note` | Worth knowing, nothing to fix: a newer arXiv version, a page that moved, a licence. Mention the ones that matter. |

It also checks the citations against each other: every entry is cited and every citation points to an entry, each shows its entry's number, and, in a numbered style, the entries are numbered by first citation and each group is in ascending order (`WORD sort-cites` fixes a group).

**The claims** (decision D61). Every pair of a cited sentence and a source it cites is one claim. The run writes `.cache/refcheck/<name>/worksheet.md`, with each claim, its sentence, and the facts it found in the source (each number and quoted phrase, with its page, and the note's facts), and `todo.yaml`, with the claims that have no verdict yet. Read each claim against its source, as in check 3, and fill in its verdict in a copy of `todo.yaml`:

```yaml
claims:
  mirsky2018kitsune#1a2b3c4d5e:
    verdict: supported          # supported | partly | not supported | not checkable
    where: Section V-E, p. 13   # where the source says it
    evidence: on one core of a Raspberry Pi, about 5,400 packets per second with an ensemble of 35
    note: ''                    # what is wrong or what to change (needed for partly and not supported)
    severity: ''                # fix | minor | info (needed for partly and not supported)
```

The evidence is a short paraphrase in your own words: quote at most a few words. `py "${CLAUDE_PLUGIN_ROOT}/engine/refcheck.py" find KEY "PATTERN"` shows where a phrase or number is in the source, with its page. Then add the verdicts and write the report again, with no Word and no network:

```
py "${CLAUDE_PLUGIN_ROOT}/engine/refcheck.py" merge FILE.yaml
py "${CLAUDE_PLUGIN_ROOT}/engine/refcheck.py" report
```

`merge` refuses an incomplete verdict and says why. A verdict is kept in `log/checks/verdicts.yaml` under its claim's fingerprint (the bib key and the sentence without its citation numbers), so it carries over to later runs while the sentence and the source stay the same: renumbering does not lose it, and a changed sentence is read again.

**Many claims:** in Claude Code, give each chapter (or each group of sources) to a subagent, with its part of the worksheet, the source texts' paths, the YAML format above, and a file to write. Each subagent writes its verdicts to its own file; merge them all at once (`merge A.yaml B.yaml`). Read every "partly" and "not supported" yourself before you report it.

**A link checked by hand** goes in `log/checks/verdicts.yaml`, under `links:`, then `refcheck.py report`:

```yaml
links:
  garcia2020iot23:
    status: ok                  # ok | warn | fail
    how: opened in a browser on 2026-12-14
    detail: the dataset's page names the same captures and version
```

The check never changes the report, the bib or the drafts. Commit `log/checks/` with the rest of the workspace: the report of the check is the record of what was checked, and the verdicts save the next check from reading the same claims again.

## 7. Report

Tell the students, in one short message:
- the results of the checks (FAIL, WARN and OK counts), and of the supervisor's rules for the audit;
- every FAIL, with the sentence or entry and what must happen;
- the WARNs worth their time, and the fixes you propose;
- what the audit could not check: sources without text or notes, links the students must open by hand, paraphrase.

Then, only for the fixes they accept, change the bib entry, note or draft, run the check again, and add a dated line to `log/CHANGELOG.md`.
