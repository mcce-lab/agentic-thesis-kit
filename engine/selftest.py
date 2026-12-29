"""Self-test of the Word engine against one pack template, on copies only.

    py engine/selftest.py --pack PACK [--template ID] [--hidden] [--only 1,2,9]

It needs no workspace: it works on byte copies of the pack's template in
%TEMP%/agentic-thesis-kit/selftest-<pack>-<template>/word-tests/ and cites the
two real papers in engine/tests/selftest.bib. Run it after any change to the
engine, and when a pack gets a new template, before anyone uses it.
Anchors in the template's sample text come from the profile's `selftest:` keys.

Checks:
 1. guards: the template cannot be opened for editing, nothing is written into
    the snapshots folder, and a failed edit is not saved
 2. replace in place keeps the style and removes the placeholder highlight
 3. updating every field on a fresh copy gives exactly the template's own
    expected 'Error!' results (profile: template_facts)
 4. PDF export of page 1 and PNG rendering
 5. the audit passes an untouched copy and an updated copy
 6. the audit catches deliberately broken content (made through Word on a copy)
    and accepts correct content (a cross-reference, a table caption that keeps
    with its table)
 7. citing, syncing and renumbering references
 8. citation groups: an unsorted "[2], [1]" in a paragraph and in a table cell
    is flagged by the link check and sorted by sort_citations()
 9. placing two test drafts (engine/tests/selftest_ch1.md and _ch3.md): text,
    headings, a figure (alternative text from its sidecar), a table, citations, a RUN
    marker dropped with its number kept, cross-references across chapters
    and abbreviations; then the audit and the link check pass, and placing
    over a placed chapter is refused
10. comments: a comment and a tracked insertion, made through Word on a copy,
    are listed with their heading and page, and reading changes nothing
11. every chapter of the template can be placed, and the result passes the audit
12. the reference check reads the placed test drafts through Word: each entry
    with its bib key and the bib's text, each citation with its number, sentence,
    group, bullet and table row; the citations are consistent, and reading
    changes nothing
13. a report written without the kit (built through Word from tests/student_ch1.md and
    _ch3.md: typed citations, captions and numbers, text in the wrong style, a comment,
    a tracked change): the survey counts each, the tracked change is settled, the styles
    are set, and what was typed becomes live; then the audit and the link check pass
14. edits in a written report: each kind of edit is applied and nothing else changes, an
    edit that is not found and an open tracked change are refused, the comment is marked
    as resolved, the comparison lists what changed, a chapter is written out as a draft,
    and the title page is filled
15. a report that comes back from Word for the web (made through desktop Word as the web
    editor saves one: field codes without their outer spaces, a symbol replaced in a footer
    that prints nowhere, a sentence typed with "[1]", a citation deleted): the audit does not
    take the template's own captions for the students', the report is not changed while the copy
    is out, what was lost and typed is named, a copy whose caption is gone is not taken, and a
    good one becomes the report with its numbers refreshed
"""
from __future__ import annotations

import argparse
import re
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import audit  # noqa: E402
import place_draft  # noqa: E402
import refs  # noqa: E402
import wordlib as wl  # noqa: E402
import workspace  # noqa: E402
import xrefs  # noqa: E402

TESTS = Path(__file__).resolve().parent / "tests"
KEY_A, KEY_B = "mirsky2018kitsune", "meidan2018nbaiot"  # both in tests/selftest.bib
results: list[tuple[str, bool, str]] = []


def check(name: str, ok: bool, detail: str = "") -> None:
    results.append((name, ok, detail))
    print(f"[{'PASS' if ok else 'FAIL'}] {name}" + (f" -- {detail}" if detail and not ok else
                                                     (f" ({detail})" if detail else "")), flush=True)


def insert_after(doc, n: int, text: str, style):
    """Insert a new paragraph after paragraph n, through Word; return it."""
    doc.Paragraphs(n).Range.InsertParagraphAfter()
    p = doc.Paragraphs(n + 1)
    p.Style = style
    p.Range.InsertBefore(text)
    p = doc.Paragraphs(n + 1)
    p.Range.HighlightColorIndex = wl.wdNoHighlight  # a new paragraph can inherit a placeholder's highlight
    return p


def violations(text: str) -> str:
    return "; ".join(ln.strip() for ln in text.splitlines() if ln.strip().startswith("VIOLATION"))[:400]


def sample_table(proj, doc):
    first = proj.profile.need("captions.sample_table_first_cell")
    return next(t for t in doc.Tables if wl.para_text(t.Cell(1, 1).Range.Paragraphs(1)).strip() == first)


# --------------------------------------------------------------------------
def t1_guards(proj, visible):
    with wl.WordSession(proj, visible=visible) as ws:
        try:
            ws.open(proj.profile.template_file)
            check("refuse to open the pack template for editing", False, "it opened!")
        except PermissionError:
            check("refuse to open the pack template for editing", True)
    check("the snapshots folder is protected", proj.is_protected(proj.paths["snapshots"] / "x_v01_test.docx"))
    c = wl.make_test_copy(proj, "st_guard")
    h0 = wl.sha256(c)
    try:
        with wl.edit(proj, c, visible=visible) as (ws, doc):
            wl.replace_paragraph_text(doc, 2, "X", expect_old="NOT THIS PARAGRAPH")
    except ValueError:
        pass
    check("a failed edit leaves the file unsaved", wl.sha256(c) == h0)
    check("no lock files left", not wl.lock_files(proj.test_dir), str(wl.lock_files(proj.test_dir)))


def t2_replace(proj, visible):
    prof = proj.profile
    old, new = prof.need("selftest.title_page_placeholder"), "Test City, Test Country"
    c = wl.make_test_copy(proj, "st_replace")
    with wl.edit(proj, c, visible=visible) as (ws, doc):
        i = wl.find_paragraphs(doc, old, "exact")
        check("test setup: the title page placeholder is found once", len(i) == 1, str(i))
        wl.replace_paragraph_text(doc, i[0], new, expect_old=old)
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(c, read_only=True)
        p = doc.Paragraphs(i[0])
        want = prof.need("selftest.title_page_placeholder_style")
        check("replace keeps the style", wl.style_name(p) == want, wl.style_name(p))
        check("replace sets the text", wl.para_text(p) == new, wl.para_text(p))
        check("replace removes the highlight", wl.content_range(p).HighlightColorIndex == 0,
              str(wl.content_range(p).HighlightColorIndex))


def t3_update(proj, visible):
    want = proj.profile.get("template_facts.expected_field_errors_after_update", 0)
    c = wl.make_test_copy(proj, "st_update")
    with wl.edit(proj, c, visible=visible) as (ws, doc):
        res = wl.update_all(doc)
    check(f"update gives the template's {want} expected 'Error!' results", len(res["errors"]) == want,
          f"{len(res['errors'])} errors")


def t4_pdf(proj, visible):
    c = proj.test_dir / "st_update.docx"
    if not c.exists():
        c = wl.make_test_copy(proj, "st_update")
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(c, read_only=True)
        pdf = wl.export_pdf(doc, proj.test_dir / "st_update_p1.pdf", 1, 1)
    pngs = wl.pdf_pages_to_png(pdf, proj.test_dir / "png")
    check("PDF of page 1 exported and rendered", pdf.exists() and len(pngs) == 1, str(pngs[0]))


def t5_audit_clean(proj, visible):
    text, code = audit.run_audit(proj, wl.make_test_copy(proj, "st_untouched"))
    check("audit passes an untouched copy", code == 0 and "0 violation(s)" in text, violations(text))
    c = proj.test_dir / "st_update.docx"
    if not c.exists():
        t3_update(proj, visible)
    want = proj.profile.get("template_facts.expected_field_errors_after_update", 0)
    text, code = audit.run_audit(proj, c)
    n = text.count("template's own example text")
    check(f"audit passes the updated copy, {want} expected errors listed", code == 0 and n == want,
          f"code {code}, {n} expected errors; {violations(text)}")
    text, code = xrefs.run_check(proj, c)
    (proj.test_dir / "st_update_xrefs.txt").write_text(text, encoding="utf-8")
    n = text.count("in the template's own example text")
    check(f"the link check passes the updated copy, its {want} sample errors listed as expected",
          code == 0 and n >= want, f"code {code}, {n} expected; {text.split('## Violations')[-1].strip()[:300]}")
    # ... but an 'Error!' in the students' own text is still a violation
    b = wl.make_test_copy(proj, "st_xref_broken", c)
    with wl.edit(proj, b, visible=visible) as (ws, doc):
        st = proj.styles(doc)
        sec = wl.find_paragraphs(doc, proj.profile.need("selftest.body_anchor"), "exact")[0]
        p = insert_after(doc, sec, "Our sentence points to ", st.body)
        r = wl.content_range(p)
        r.Collapse(0)                                   # wdCollapseEnd
        doc.Fields.Add(r, -1, "REF _Ref999999999 \\h", False)
        wl.update_all(doc)
    text, code = xrefs.run_check(proj, b)
    found = text.split("## Violations")[-1]
    check("the link check flags an 'Error!' in new text", code == 1 and "_Ref999999999" in found
          and "'Error!' in" in found, found.strip()[:300])


def t6_audit_broken(proj, visible):
    prof = proj.profile
    fig, tab = prof.get("captions.figure.label", "Figure"), prof.get("captions.table.label", "Table")
    c = wl.make_test_copy(proj, "st_broken")
    with wl.edit(proj, c, visible=visible) as (ws, doc):
        st = proj.styles(doc)
        sec = wl.find_paragraphs(doc, prof.need("selftest.body_anchor"), "exact")[0]
        insert_after(doc, sec, "Our sentence typed in Normal after a heading.", prof.style_ref("normal"))
        p = insert_after(doc, sec + 1, "Our Body sentence with a direct font size.", st.body)
        p.Range.Font.Size = 14
        insert_after(doc, sec + 2, f"As {fig} 1-1 shows and as [3] says, typed numbers are wrong.", st.body)
        p = insert_after(doc, sec + 3, "Our highlighted Body sentence.", st.body)
        wl.content_range(p).HighlightColorIndex = 7
        p = insert_after(doc, sec + 4, "Our left-aligned Body sentence.", st.body)
        p.Format.Alignment = 0
        ch2 = wl.find_paragraphs(doc, prof.need("selftest.chapter_2_title_shown"), "exact")[0]
        insert_after(doc, ch2, "A Level Three Heading Straight After a Chapter Title", prof.style_ref("headings.3"))
        doc.Styles(st.body).Font.Size = 13  # a style change
        # correct content: a cross-reference field, and a table caption that keeps with its table
        good = insert_after(doc, sec + 5, "Correct text citing ", st.body)
        r = wl.content_range(good)
        r.Collapse(wl.wdCollapseEnd)
        r.InsertCrossReference(ReferenceType=fig, ReferenceKind=3, ReferenceItem=1, InsertAsHyperlink=True)
        wl.content_range(doc.Paragraphs(sec + 6)).InsertAfter(" in the text.")
        doc.Paragraphs(sec + 6).Range.InsertParagraphAfter()
        sample = prof.need("captions.table.sample")
        cap_src = [i for i in wl.find_paragraphs(doc, sample, "contains")
                   if wl.style_name(doc.Paragraphs(i)) == st.table_caption][0]
        doc.Paragraphs(sec + 7).Range.FormattedText = doc.Paragraphs(cap_src).Range.FormattedText
        r = doc.Paragraphs(sec + 7).Range
        if r.Find.Execute(FindText=sample):  # r becomes the found text
            r.Text = "Our test table caption"
        doc.Paragraphs(sec + 7).Format.KeepWithNext = True
        wl.update_all(doc)  # rebuilding the contents shifts paragraph indices: look up by text
        good = doc.Paragraphs(wl.find_paragraphs(doc, "Correct text citing", "startswith")[0])
        cap = doc.Paragraphs([i for i in wl.find_paragraphs(doc, "Our test table caption", "contains")
                              if wl.style_name(doc.Paragraphs(i)) == st.table_caption][0])
        check("test setup: the cross-reference paragraph has a REF field",
              good.Range.Fields.Count == 1 and good.Range.Fields(1).Type == wl.wdFieldRef, wl.para_text(good))
        check("test setup: the copied caption has its style, a SEQ field and Keep with next",
              wl.style_name(cap) == st.table_caption and any(f.Type == wl.wdFieldSequence for f in cap.Range.Fields)
              and cap.Format.KeepWithNext == -1, repr(wl.para_text(cap)))
        body, normal, h3 = st.body, st.normal, st.headings[2]
    text, code = audit.run_audit(proj, c)
    (proj.test_dir / "st_broken_audit.txt").write_text(text, encoding="utf-8")
    expect = {
        "style change caught": f"style {body!r} differs from the template",
        "Normal paragraph caught": f"(ours) style {normal!r}",
        "direct font size caught": "direct font.Size = 14.0",
        "typed figure number caught": "typed figure number",
        "typed citation caught": "typed citation number",
        "own highlight caught": "(ours) highlighted text",
        "unjustified body text caught": f"[{body}] not justified",
        "skipped heading level caught": f"{h3} after level 1 skips a level",
    }
    for name, needle in expect.items():
        check(name, needle in text, "" if needle in text else f"missing: {needle!r}")
    ours = [ln for ln in text.splitlines() if ("Correct text citing" in ln or "Our test table caption" in ln)
            and ("VIOLATION" in ln or "WARNING" in ln)]
    check("a correct cross-reference and a kept-with-next caption are not flagged", not ours, "; ".join(ours))
    check("the broken copy fails the audit", code == 1)


def t7_cite(proj, visible):
    prof = proj.profile
    c = wl.make_test_copy(proj, "st_cite")
    want_err = prof.get("template_facts.expected_field_errors_after_update", 0)
    with wl.edit(proj, c, visible=visible) as (ws, doc):
        st = proj.styles(doc)
        n = wl.find_paragraphs(doc, prof.need("selftest.intro_anchor"), "startswith")[0]
        insert_after(doc, n, "Citation test A. Citation test B.", st.body)
        refs.cite_after_text(proj, doc, n + 1, "test A.", [KEY_A])
        refs.cite_after_text(proj, doc, n + 1, "test B.", [KEY_B, KEY_A])
        order = refs.sync_references(proj, doc)
        res = wl.update_all(doc)
        cites = [f.Result.Text for f in doc.Paragraphs(n + 1).Range.Fields]
        _, rp = refs.references_block(proj, doc)
        check("cite + sync: the list is in order of first citation", order == [KEY_A, KEY_B], str(order))
        check("cite + sync: the list holds exactly the cited sources (template samples gone)", len(rp) == 2,
              f"{len(rp)} entries")
        check("cite + sync: citations show [1] [2] [1]", cites == ["[1]", "[2]", "[1]"], str(cites))
        check("cite + sync: no new 'Error!' fields", len(res["errors"]) == want_err, f"{len(res['errors'])} errors")
        entry = wl.para_text(doc.Paragraphs(rp[0]))
        check("the entry text comes from the .bib in the citation style", "Kitsune" in entry and "NDSS" in entry,
              entry[:120])
        doc.Paragraphs(n + 1).Range.Fields(1).Delete()  # remove the first citation, then re-sync
        order = refs.sync_references(proj, doc)
        wl.update_all(doc)
        cites = [f.Result.Text for f in doc.Paragraphs(n + 1).Range.Fields]
        check("removing a citation renumbers the rest", order == [KEY_B, KEY_A] and cites == ["[1]", "[2]"],
              f"{order} {cites}")
    text, code = audit.run_audit(proj, c)
    check("audit passes the cited copy", code == 0, violations(text))


def t8_sort(proj, visible):
    prof = proj.profile
    c = wl.make_test_copy(proj, "st_sortcites")
    with wl.edit(proj, c, visible=visible) as (ws, doc):
        st = proj.styles(doc)
        n = wl.find_paragraphs(doc, prof.need("selftest.intro_anchor"), "startswith")[0]
        insert_after(doc, n, "Sort test A here, test B here, and test C here.", st.body)
        refs.cite_after_text(proj, doc, n + 1, "test A", [KEY_A])          # [1]
        refs.cite_after_text(proj, doc, n + 1, "test B", [KEY_B])          # [2]
        refs.cite_after_text(proj, doc, n + 1, "test C", [KEY_B, KEY_A])   # "[2], [1]"
        r = sample_table(proj, doc).Cell(2, 2).Range
        r.MoveEnd(wl.wdCharacter, -1)  # without the end-of-cell mark
        r.Text = "Cell test"
        refs.cite_keys(proj, doc, r.End, [KEY_B, KEY_A])                   # "[2], [1]" in a table cell
        refs.sync_references(proj, doc)
        wl.update_all(doc)
        planted = refs.unsorted_groups(proj, doc)
        check("sort test setup: two unsorted groups planted (paragraph and table cell)",
              len(planted) == 2 and all(g["shown"] == ["[2]", "[1]"] for g in planted),
              str([g["shown"] for g in planted]))
    text, _ = xrefs.run_check(proj, c)
    flagged = [ln for ln in text.splitlines() if "citation group not in ascending order" in ln]
    check("the link check flags both unsorted groups, one in a table cell",
          len(flagged) == 2 and sum("table cell" in ln for ln in flagged) == 1, "; ".join(flagged)[:300])
    with wl.edit(proj, c, visible=visible) as (ws, doc):
        n = wl.find_paragraphs(doc, "Sort test A", "startswith")[0]
        before = wl.para_text(doc.Paragraphs(n))
        smart = ws.word.Options.SmartCutPaste
        log = refs.sort_citations(proj, doc, ws.word)
        p = doc.Paragraphs(n)
        cell = sample_table(proj, doc).Cell(2, 2).Range
        check("sort-cites: the paragraph reads [1], [2] and nothing else moved",
              wl.para_text(p) == before.replace("[2], [1]", "[1], [2]") and "[1], [2]" in wl.para_text(p),
              repr(wl.para_text(p)))
        check("sort-cites: the table cell reads [1], [2]", [f.Result.Text for f in cell.Fields] == ["[1]", "[2]"]
              and cell.Text.startswith("Cell test[1], [2]"), repr(cell.Text))
        check("sort-cites: two groups changed, Smart Cut and Paste restored",
              len(log) == 2 and ws.word.Options.SmartCutPaste == smart, "; ".join(log)[:200])
    text, _ = xrefs.run_check(proj, c)
    flagged = [ln for ln in text.splitlines() if "citation group not in ascending order" in ln]
    check("the link check finds no unsorted group after sort-cites", not flagged, "; ".join(flagged)[:300])


def t9_place(proj, visible):
    prof = proj.profile
    d1, d3 = TESTS / "selftest_ch1.md", TESTS / "selftest_ch3.md"
    check("dry run: both test drafts parse and cite only keys in the .bib",
          place_draft.dry_run(proj, d1) == 0 and place_draft.dry_run(proj, d3) == 0)
    c = wl.make_test_copy(proj, "st_place")
    place_draft.place(proj, c, d1, 1, visible)
    place_draft.place(proj, c, d3, 3, visible)
    fig, tab = prof.get("captions.figure.label", "Figure"), prof.get("captions.table.label", "Table")
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(c, read_only=True)
        st = proj.styles(doc)
        h, nxt = place_draft.chapter_bounds(proj, doc, 1)
        ch1 = [doc.Paragraphs(i) for i in range(h + 1, nxt)]
        # Word returns the text of an All Caps style in capitals: compare without case
        heads = [(wl.style_name(p), wl.para_text(p).casefold()) for p in ch1 if st.heading_level(wl.style_name(p))]
        check("chapter 1: three headings at levels 2, 2 and 3",
              heads == [(st.headings[1], "first section"), (st.headings[1], "second section"),
                        (st.headings[2], "a subsection")], str(heads))
        lo, hi = doc.Paragraphs(h).Range.End, doc.Paragraphs(nxt).Range.Start
        rng = doc.Range(lo, hi)
        check("chapter 1: one picture, in the figure style", rng.InlineShapes.Count == 1
              and wl.style_name(rng.InlineShapes(1).Range.Paragraphs(1)) == st.figure, str(rng.InlineShapes.Count))
        check("chapter 1: one table of 3 rows and 2 columns", rng.Tables.Count == 1
              and rng.Tables(1).Rows.Count == 3 and rng.Tables(1).Columns.Count == 2, str(rng.Tables.Count))
        check("chapter 1: the table's first row is marked as its header row",
              rng.Tables.Count == 1 and bool(rng.Tables(1).Rows(1).HeadingFormat)
              and not rng.Tables(1).Rows(2).HeadingFormat)
        caps = [p for p in ch1 if wl.style_name(p) in st.captions]
        check("chapter 1: the picture's alternative text comes from its sidecar",
              rng.InlineShapes.Count == 1 and rng.InlineShapes(1).AlternativeText
              == "Three boxes joined by arrows, drawn for the self-test.", rng.InlineShapes(1).AlternativeText
              if rng.InlineShapes.Count else "")
        check("chapter 1: two captions, each with a SEQ field",
              len(caps) == 2 and all(any(f.Type == wl.wdFieldSequence for f in p.Range.Fields) for p in caps),
              str([wl.para_text(p) for p in caps]))
        text = rng.Text
        check("no marker is left as text", not any(m in text for m in ("[@", "XREF", place_draft.OPEN, "[FIGURE",
                                                                         "[TABLE", "[RUN")), text[:200])
        grp = next((wl.para_text(p) for p in ch1 if "a group written in the wrong order" in wl.para_text(p)), "")
        check("the citation group was sorted to [1], [2]", grp.endswith("order [1], [2]."), repr(grp))
        _, rp = refs.references_block(proj, doc)
        check("the reference list holds the two cited papers", len(rp) == 2, f"{len(rp)} entries")
        h3, n3 = place_draft.chapter_bounds(proj, doc, 3)
        ch3 = " ".join(wl.para_text(doc.Paragraphs(i)) for i in range(h3 + 1, n3))
        label = prof.get("numbering.chapter_label", "Chapter")
        sep = prof.get("captions.figure.separator", "-")
        want = [f"{label} 1 introduced", "Section 1.2.1", f"{tab} 1.1", f"{fig} 1{sep}1"]
        miss = [w for w in want if w not in ch3]
        check("chapter 3: cross-references to chapter 1 show their numbers", not miss, f"missing {miss} in {ch3[:200]!r}")
        check("chapter 3: a RUN marker is dropped and its number kept",
              "reached 0.91 on the test split" in ch3 and "[RUN" not in ch3, ch3[-120:])
        title = prof.need("lists.abbreviations_title").strip().upper()
        i = next(i for i, p in enumerate(doc.Paragraphs, 1)
                 if wl.style_name(p) == st.unnumbered_title and wl.para_text(p).strip().upper() == title)
        listed = [wl.para_text(doc.Paragraphs(i + k)) for k in (1, 2)]
        check("the abbreviations list holds the draft's entries, sorted",
              listed == ["IDS: Intrusion Detection System", "IoT: Internet of Things"], str(listed))
    text, code = audit.run_audit(proj, c)
    (proj.test_dir / "st_place_audit.txt").write_text(text, encoding="utf-8")
    check("the audit passes the placed copy", code == 0, violations(text))
    text, code = xrefs.run_check(proj, c)
    (proj.test_dir / "st_place_xrefs.txt").write_text(text, encoding="utf-8")
    check("the link check passes the placed copy", code == 0, text.split("## Violations")[-1].strip()[:400])
    # A table placed by an older kit has no header row: the audit flags it, `tables` sets it.
    old = wl.make_test_copy(proj, "st_place_old_table", c)
    with wl.edit(proj, old, visible=visible) as (ws, doc):
        h, nxt = place_draft.chapter_bounds(proj, doc, 1)
        doc.Range(doc.Paragraphs(h).Range.End, doc.Paragraphs(nxt).Range.Start).Tables(1).Rows(1).HeadingFormat = False
    text, code = audit.run_audit(proj, old)
    check("the audit flags a chapter table with no header row", code != 0 and "not marked as a header row" in text,
          violations(text))
    with wl.edit(proj, old, visible=visible) as (ws, doc):
        lines = audit.set_chapter_tables(proj, ws, doc)
    check("tables: sets the one chapter table and leaves the template's samples alone",
          len(lines) == 1 and "set (" in lines[0] and "STILL" not in lines[0], str(lines))
    text, code = audit.run_audit(proj, old)
    check("the audit passes once the header row is set", code == 0, violations(text))
    h0 = wl.sha256(c)
    try:
        place_draft.place(proj, c, d1, 1, visible)
        check("placing over a placed chapter is refused", False, "it was placed again")
    except RuntimeError as e:
        check("placing over a placed chapter is refused", "no longer holds" in str(e), str(e)[:120])
    check("the refused placement left the file unchanged", wl.sha256(c) == h0)


def t10_comments(proj, visible):
    """A copy with one comment and one tracked insertion, made through Word, is read back
    by comments_and_changes() with its heading, and reading changes nothing."""
    c = wl.make_test_copy(proj, "st_comments")
    anchor = proj.profile.need("selftest.intro_anchor")
    with wl.edit(proj, c, visible=visible) as (ws, doc):
        i = wl.find_paragraphs(doc, anchor, "startswith")
        check("comments test setup: the introduction anchor is found once", len(i) == 1, str(i))
        p = doc.Paragraphs(i[0])
        want_heading = wl.heading_above(p.Range)
        doc.Comments.Add(wl.content_range(p), "Shorten this paragraph.")
        doc.TrackRevisions = True
        r = wl.content_range(p)
        r.Collapse(1)                                   # wdCollapseStart
        r.InsertAfter("Inserted words. ")
        last = [w for w in p.Range.Words if w.Text.strip().isalpha()][-1]
        old_word = last.Text.strip()
        doc.Range(last.Start, last.Start + len(old_word)).Text = "Reworded"
        doc.TrackRevisions = False
    h0 = wl.sha256(c)
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(c, read_only=True)
        items = wl.comments_and_changes(doc)
    kinds = [x["kind"] for x in items]
    com = next((x for x in items if x["kind"] == "comment"), {})
    ins = next((x for x in items if x["kind"] == "insertion"), {})
    check("comments: the comment, the insertion and the reworded word are listed", kinds.count("comment") == 1
          and kinds.count("insertion") == 2 and kinds.count("deletion") == 1, str(kinds))
    pair = [x for x in items if x.get("with")]
    check("comments: the new word and the old one are one change of wording", len(pair) == 2
          and {x["text"] for x in pair} == {old_word, "Reworded"}, str(pair))
    check("comments: the comment's text, the text it is on and its heading", com.get("text") ==
          "Shorten this paragraph." and anchor in com.get("on", "") and com.get("heading") == want_heading
          and want_heading != "(before the first heading)", f"{com} / heading {want_heading!r}")
    check("comments: the insertion's text and page", ins.get("text") == "Inserted words." and ins.get("page", 0) > 0,
          str(ins))
    check("comments: reading the file changed nothing", wl.sha256(c) == h0)
    import edits
    try:
        edits.settle(proj, c, visible, pair[0]["id"], pair[1]["id"], None, None)
        refused = False
    except edits.EditError:
        refused = True
    check("settle: accepting one half of it and rejecting the other is refused", refused and wl.sha256(c) == h0)
    edits.settle(proj, c, visible, "all", None, None, None)
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(c, read_only=True)
        text = wl.para_text(doc.Paragraphs(i[0]))
        left = doc.Revisions.Count
    check("settle: accepted together, the new word stands and the old one is gone",
          left == 0 and "Reworded" in text and not text.rstrip(" .").endswith(old_word), text[-120:])


def t11_every_chapter(proj, visible):
    """Every chapter of the template can be placed, wherever the template puts the page
    break between chapters (in the next title, at the end of the chapter, before empty
    paragraphs, or nowhere), and the result passes the audit."""
    chapters = proj.profile.get("chapters") or []
    check("every chapter: the profile lists the template's chapters", len(chapters) > 0, str(len(chapters)))
    c = wl.make_test_copy(proj, "st_every_chapter")
    tab = proj.profile.get("captions.table.label", "Table")
    placed = []

    def tag(n: int) -> str:          # a word per chapter, with no typed number for the audit to flag
        return "marker " + "".join(chr(97 + int(d)) for d in str(n))

    for ch in chapters:
        n = ch["number"]
        draft = proj.test_dir / f"st_every_ch{n}.md"
        draft.write_text(f"# Chapter {n}: {ch['title']}\n\n## {n}.1 A Section\n\n"
                         f"The self-test placed this paragraph, {tag(n)}.\n\n"
                         f"[TABLE {n}-1: caption=A table placed by the self-test]\n| Item | Value |\n|---|---|\n"
                         f"| One | 1 |\n| Two | 2 |\n[/TABLE]\n\n[XREF: {tab} {n}-1] lists two rows.\n",
                         encoding="utf-8")
        try:
            place_draft.place(proj, c, draft, n, visible)
            placed.append(n)
        except Exception as e:  # report every chapter, not only the first that fails
            check(f"every chapter: chapter {n} is placed", False, f"{type(e).__name__}: {e}")
    check("every chapter: each of the template's chapters is placed",
          placed == [ch["number"] for ch in chapters], f"placed {placed}")
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(c, read_only=True)
        wrong = []
        for n in placed:
            h, nxt = place_draft.chapter_bounds(proj, doc, n)
            rng = doc.Range(doc.Paragraphs(h).Range.End, doc.Paragraphs(nxt).Range.Start)
            if (f"placed this paragraph, {tag(n)}." not in rng.Text or rng.Tables.Count != 1
                    or not rng.Tables(1).Rows(1).HeadingFormat):
                wrong.append(n)
        check("every chapter: each holds its paragraph and one table with a header row", not wrong, f"wrong: {wrong}")
    text, code = audit.run_audit(proj, c)
    (proj.test_dir / "st_every_chapter_audit.txt").write_text(text, encoding="utf-8")
    check("every chapter: the audit passes the copy", code == 0, violations(text))


def t12_refcheck(proj, visible):
    """The reference check's reading of a placed report (inventory.py); its link checks,
    claims and report are covered by the unit tests (tests/test_refcheck.py)."""
    import bib as bibmod
    import inventory
    import links
    import refcheck
    c = wl.make_test_copy(proj, "st_refcheck")
    place_draft.place(proj, c, TESTS / "selftest_ch1.md", 1, visible)
    place_draft.place(proj, c, TESTS / "selftest_ch3.md", 3, visible)
    before = workspace.sha256(c)
    inv = inventory.read(proj, c, visible)
    check("refcheck: reading the report changes nothing", workspace.sha256(c) == before)
    refs_ = inv["references"]
    check("refcheck: two entries, in order of first citation, each with its bib key",
          [(r["number"], r["key"]) for r in refs_] == [("[1]", KEY_A), ("[2]", KEY_B)],
          str([(r["number"], r["key"]) for r in refs_]))
    check("refcheck: each entry's text is the bib's, in the citation style",
          all(links.norm(r["text"]) == links.norm(bibmod.format_entry(proj.bib()[r["key"]], proj.citation_style))
              for r in refs_), " / ".join(r["text"][:80] for r in refs_))
    cites = inv["citations"]
    num = {r["bookmark"].lower(): r["number"] for r in refs_}
    check("refcheck: six citations, each showing its entry's number",
          len(cites) == 6 and all(x["shown"] == num.get(x["bookmark"].lower()) for x in cites),
          str([(x["key"], x["shown"]) for x in cites]))
    group = [x for x in cites if "wrong order" in x["sentence"]]
    check("refcheck: a group's citations share their sentence, each naming the other",
          len(group) == 3 and any(x["key"] == KEY_B and x["co_cited"] == [KEY_A] for x in group),
          str([(x["key"], x["co_cited"], x["sentence"][:60]) for x in group]))
    bullet = [x for x in cites if x["sentence"].startswith("A bullet item cites")]
    row = [x for x in cites if x["kind"] == "table"]
    check("refcheck: a bullet's citation has its item; a table's has its row with the column names",
          len(bullet) == 1 and len(row) == 1 and "First row [1]" in row[0]["sentence"]
          and row[0]["sentence"].startswith("Item: One"), str([x["sentence"] for x in bullet + row]))
    check("refcheck: chapters and sections are named",
          {x["chapter"] for x in cites} == {"Chapter 1", "Chapter 3"} and all(x["section"] for x in cites),
          str(sorted({(x["chapter"], x["section"]) for x in cites})))
    cons = refcheck.consistency(inv, [])
    check("refcheck: the citations are consistent (cited, resolved, numbered, ascending)",
          all(x["status"] == "ok" for x in cons), str([(x["check"], x["status"]) for x in cons]))


def student_report(proj, name: str, visible) -> Path:
    """A report as students write one without the kit, through Word, on a copy: fictional."""
    import bib as bibmod
    c = wl.make_test_copy(proj, name)
    place_draft.place(proj, c, TESTS / "student_ch1.md", 1, visible)
    place_draft.place(proj, c, TESTS / "student_ch3.md", 3, visible)
    with wl.edit(proj, c, visible=visible) as (ws, doc):
        st = proj.styles(doc)

        def para(text):
            return doc.Paragraphs(wl.find_paragraphs(doc, text, "startswith")[0])
        p = para("STUDENT PICTURE")
        r = wl.content_range(p)
        r.Text = ""
        pic = doc.InlineShapes.AddPicture(str(TESTS / "selftest_figure.svg"), False, True, r)
        pic.LockAspectRatio, pic.Width = -1, 250
        p.Style = st.normal
        for text in ("Figure 3.1:", "Table 3-1:", "Smart homes", "A home network connects", "The method are"):
            q = para(text)
            q.Style = st.normal
            if text.endswith(":"):
                q.Format.Alignment = 1
        r = wl.content_range(para("STUDENT TABLE"))
        r.Text = ""
        t = doc.Tables.Add(r, 2, 2)
        for k, text in enumerate(("Method", "Source", "Autoencoder", "[1]")):
            t.Cell(k // 2 + 1, k % 2 + 1).Range.Text = text
        # the reference list, typed over the template's samples
        _, idx = refs.references_block(proj, doc)
        for i in reversed(idx[1:]):
            doc.Paragraphs(i).Range.Delete()
        doc.Paragraphs(idx[0]).Range.InsertParagraphAfter()
        for i, key in zip((idx[0], idx[0] + 1), (KEY_A, KEY_B)):
            wl.content_range(doc.Paragraphs(i)).Text = bibmod.format_entry(proj.bib()[key], proj.citation_style)
        # what a supervisor leaves in the file
        r = para("The method are").Range
        r.Find.Execute(FindText="The method are fast", MatchCase=True)
        doc.Comments.Add(r, "Grammar.")
        doc.TrackRevisions = True
        r = wl.content_range(para("This chapter gives the background."))
        r.InsertAfter(" It is short.")
        doc.TrackRevisions = False
    return c


def link_keys(proj, path, visible) -> None:
    """What `lit.py match` does, without the network: the two entries' keys."""
    import linker
    linker.references(proj, path, visible)
    f = proj.paths["report_references"]
    data = linker.load_list(f)
    for e, key in zip(data["entries"], (KEY_A, KEY_B)):
        e["key"] = key
    linker.save_list(f, data)


def t13_existing_report(proj, visible):
    import edits
    import intake
    import linker
    c = student_report(proj, "st_student", visible)
    proj.paths["report_references"].unlink(missing_ok=True)
    h0 = wl.sha256(c)
    with wl.WordSession(proj, visible=visible) as ws:
        s = intake.survey(proj, ws, c)
    check("existing report: reading it changes nothing", wl.sha256(c) == h0)
    state = {r["n"]: r["state"] for r in s["chapters"]}
    check("existing report: chapters 1 and 3 are written, the others not started",
          state[1] == state[3] == "written" and all(v == "not started" for n, v in state.items() if n not in (1, 3)),
          str(state))
    check("existing report: typed captions, citations and numbers are counted",
          (s["typed_captions"], s["typed_citations"], s["typed_mentions"]) == (2, 4, 4),
          str((s["typed_captions"], s["typed_citations"], s["typed_mentions"])))
    check("existing report: the entries, the comment and the tracked change are counted",
          (s["entries"], s["comments_open"], s["changes"]) == (2, 1, 1),
          str((s["entries"], s["comments_open"], s["changes"])))
    out, code = xrefs.run_check(proj, c, visible=visible)
    check("existing report: the link check names what is typed by hand",
          code == 1 and "4 citation(s) typed by hand" in out and "2 caption number(s) typed" in out, violations(out))
    try:
        linker.tidy(proj, c, visible, False)
        refused = False
    except (RuntimeError, ValueError):
        refused = True
    check("existing report: nothing is changed while a tracked change is open", refused and wl.sha256(c) == h0)
    edits.settle(proj, c, visible, "all", None, None, None)
    linker.tidy(proj, c, visible, False)
    link_keys(proj, c, visible)
    linker.link(proj, c, visible, False, False, set(), {"captions", "citations", "numbers"})
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(c, read_only=True)
        texts = [wl.para_text(p) for p in doc.Paragraphs]
        fields = sum(1 for f in doc.Fields if "ref_" in f.Code.Text.lower())
    want = "Smart homes have many devices, and many are not secure [1], [2]. Attacks grow each year."
    check("existing report: citations are live, numbered by first citation and ascending", want in texts and fields == 5,
          f"{fields} citation fields; " + next((t for t in texts if t.startswith("Smart homes")), "missing"))
    out, code = audit.run_audit(proj, c, visible=visible)
    check("existing report: the audit passes afterwards", code == 0, violations(out))
    out, code = xrefs.run_check(proj, c, visible=visible)
    check("existing report: the link check passes afterwards", code == 0, violations(out))


def t14_edits(proj, visible):
    import compare
    import edits
    import intake
    import linker
    c = student_report(proj, "st_edits", visible)
    work = proj.paths["cache"]
    f = work / "edits.yaml"
    f.write_text("- find: The method are fast\n  with: The method is fast\n", encoding="utf-8")
    h0 = wl.sha256(c)

    def refused(fn) -> bool:
        try:
            return bool(fn())
        except (RuntimeError, ValueError, KeyError):
            return True
    check("edits: refused while a tracked change is open",
          refused(lambda: edits.revise(proj, c, f, visible, False)) and wl.sha256(c) == h0)
    edits.settle(proj, c, visible, None, "all", None, None)
    f.write_text("- find: Attacks grow each year.\n  with: Attacks grow [@meidan2018nbaiot].\n", encoding="utf-8")
    h1 = wl.sha256(c)
    check("edits: a new citation is refused while the others are typed numbers",
          refused(lambda: edits.revise(proj, c, f, visible, False)) and wl.sha256(c) == h1)
    link_keys(proj, c, visible)
    linker.link(proj, c, visible, False, False, set(), {"captions", "citations", "numbers"})
    old = work / "word-tests" / "st_edits_before.docx"
    old.write_bytes(c.read_bytes())
    h1 = wl.sha256(c)
    f.write_text("- find: Words that are nowhere\n  with: Other words\n", encoding="utf-8")
    check("edits: text that is not found is refused, and nothing is saved",
          refused(lambda: edits.revise(proj, c, f, visible, False)) and wl.sha256(c) == h1)
    f.write_text("""- id: C1
  why: grammar
  find: The method are fast
  with: The method is fast
- in: "1.1"
  find: Attacks grow each year.
  with: Attacks grow each year [@meidan2018nbaiot].
- insert after: This chapter gives the background.
  text: |
    A new paragraph refers to Chapter [XREF: 1].

    - a new bullet
- insert after: This chapter gives the background.
  text: A second new paragraph.
- delete: An older remark that nobody needs.
- find: Our work is better than all previous works.
  with:
- done: C1
""", encoding="utf-8")
    part = work / "edits-part.yaml"
    part.write_text("- delete: Our work is better than all previous works.\n", encoding="utf-8")
    h2 = wl.sha256(c)
    check("edits: one sentence is not enough to delete its paragraph",
          refused(lambda: edits.revise(proj, c, part, visible, False)) and wl.sha256(c) == h2)
    code = edits.revise(proj, c, f, visible, False, work / "edits-table.md")
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(c, read_only=True)
        texts = [wl.para_text(p) for p in doc.Paragraphs]
        resolved = wl.is_resolved(doc.Comments(1))
    check("edits: a wording, a citation, new paragraphs and a deletion are applied", code == 0
          and any(re.search(r"^The method is fast enough .*\[\d\]\.$", t) for t in texts)
          and any(re.search(r"Attacks grow each year \[\d\]\.$", t) for t in texts)
          and "A new paragraph refers to Chapter 1." in texts
          and "a new bullet" in texts and "A second new paragraph." in texts
          and texts.index("a new bullet") + 1 == texts.index("A second new paragraph.")
          and "An older remark that nobody needs." not in texts, " / ".join(t for t in texts if "Attacks" in t))
    check("edits: the answered comment is marked as resolved", resolved)
    compare.compare(proj, old, c, visible, work / "compare.md", None)
    text = (work / "compare.md").read_text(encoding="utf-8")
    table = (work / "edits-table.md").read_text(encoding="utf-8")
    check("edits: the table shows new text as Word shows it",
          "A new paragraph refers to Chapter 1. / a new bullet |" in table and "[XREF" not in table, table)
    check("compare: 2 paragraphs changed, 3 added, 1 removed", "2 paragraph(s) changed, 3 added, 1 removed" in text,
          text.splitlines()[2])
    intake.export(proj, c, "3", work / "export", visible)
    draft = (work / "export" / "ch3.md").read_text(encoding="utf-8")
    check("export: the chapter as a draft, with its picture, table and headings",
          "## 3.1 Home Networks" in draft and "[FIGURE 3-1:" in draft and "[TABLE 3-1: caption=Methods used]" in draft
          and "| Autoencoder |" in draft and "\n- a new bullet" in draft, draft)
    ids = [x["id"] for x in proj.profile.get("title_page.fields") or []]
    if ids:
        intake.title_page(proj, c, {ids[0]: "A Short Title"}, visible, False)
        with wl.WordSession(proj, visible=visible) as ws:
            doc = ws.open(c, read_only=True)
            left = {x["id"]: x for x in intake.title_fields(proj, doc)}
            found = [x["index"] for x in left.values()]
        check("title page: a field is filled, and every other placeholder is found",
              left[ids[0]]["index"] is None and all(found[1:]), str(left))
    f.write_text("""- insert after: Figure 3-1. A home network.
  text: A paragraph between two captions.
- insert before: Detection
  text: |
    [TABLE 3-9: caption=A second table | widths=50,50]
    | One | Two |
    |---|---|
    | first | second |
    [/TABLE]
""", encoding="utf-8")
    code = edits.revise(proj, c, f, visible, False, work / "edits-table-2.md")
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(c, read_only=True)
        marks = [re.sub(r"\s+", " ", wl.para_text(p).replace("\x1e", "-")).strip() for p in doc.Paragraphs]
    at = max((i for i, t in enumerate(marks) if t.lower() == "detection"), default=0)
    check("edits: text put in before a caption or a heading takes no cross-reference with it", code == 0
          and any(re.fullmatch(r"A home network connects many cheap devices \[\d\]\. Figure 3-1 shows one, and "
                               r"Table 3\.1 lists the methods\.", t) for t in marks)
          and "Table 3.2. A second table" in marks, " / ".join(t for t in marks if "Table 3" in t or "Figure 3" in t))
    check("edits: a table put in before a heading leaves no empty line", marks[at - 2] == "second",   # then its row's end
          " / ".join(marks[max(0, at - 4):at + 1]))


def as_the_web_saves(doc) -> None:
    """What Word for the web does to a file it saves (seen on 2026-12-29), through Word."""
    for f in doc.Fields:
        if f.Type in (wl.wdFieldSequence, 10):                     # SEQ, STYLEREF: a caption's number
            f.Code.Text = f.Code.Text.strip()
    foot = doc.Sections(1).Footers(3)                              # even pages: switched off in the template
    if not foot.Exists:
        foot.Range.InsertAfter("\u25a1")


def t15_web(proj, visible):
    import shutil
    import webcopy
    shutil.rmtree(workspace.web_folder(proj), ignore_errors=True)
    report, work = proj.paths["report"], proj.paths["cache"]
    draft = wl.make_test_copy(proj, "st_web_report")
    place_draft.place(proj, draft, TESTS / "selftest_ch1.md", 1, visible)
    report.write_bytes(draft.read_bytes())
    kept = []

    def snapshot(src, label, note=None):
        dest = proj.paths["snapshots"] / f"web_v{len(kept)}_{label}.docx"
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(src.read_bytes())
        kept.append(label)
        return dest

    webcopy.out(proj, False, False, snapshot)
    h0 = wl.sha256(report)
    try:
        with wl.edit(proj, report, visible=visible):
            pass
        refused = False
    except RuntimeError as e:
        refused = "web-back" in str(e)
    check("web: the report is not changed while a copy is out", refused and wl.sha256(report) == h0)

    good = wl.make_test_copy(proj, "st_web_good", webcopy.copy_path(proj))
    with wl.edit(proj, good, visible=visible) as (_, doc):
        as_the_web_saves(doc)
    out, code = audit.run_audit(proj, good, visible=visible)
    check("web: a file saved by the web editor still passes the audit", code == 0, violations(out))
    with wl.edit(proj, good, visible=visible) as (_, doc):
        cites = [f for f in doc.Fields if "ref_" in f.Code.Text.lower()]
        n_cites = len(cites)
        p = cites[0].Result.Paragraphs(1)
        wl.content_range(p).InsertAfter(" This was typed on the web [1].")
        cites[0].Delete()
    bad = wl.make_test_copy(proj, "st_web_bad", good)
    with wl.edit(proj, bad, visible=visible) as (_, doc):
        doc.Bookmarks.ShowHidden = True
        name = next(f.Code.Text.split()[1] for f in doc.Fields
                    if f.Code.Text.split()[:1] == ["REF"] and f.Code.Text.split()[1].startswith("_Ref"))
        doc.Bookmarks(name).Range.Paragraphs(1).Range.Delete()
    code = webcopy.back(proj, bad, None, True, False, visible, work / "web-bad.md", snapshot)
    check("web: a copy whose text refers to something deleted is not taken", code == 1 and wl.sha256(report) == h0
          and name.lower() in (work / "web-bad.md").read_text(encoding="utf-8"))
    code = webcopy.back(proj, good, None, True, False, visible, work / "web-good.md", snapshot)
    text = (work / "web-good.md").read_text(encoding="utf-8")
    check("web: the deleted citation and the typed one are named", "Citations deleted: " in text
          and "1 citation(s)" in text and "This was typed on the web [1].** |" in text, text[:900])
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(report, read_only=True)
        left = sum(1 for f in doc.Fields if "ref_" in f.Code.Text.lower())
        errors = len(wl.field_errors(doc))
    check("web: the good copy is the report now, refreshed, and nothing is out", code == 0 and left == n_cites - 1
          and kept == ["to-web", "from-web"] and not workspace.web_copy(proj) and errors == 0,
          f"{left} of {n_cites} citations, {kept}, {errors} errors")
    report.unlink()


TESTS_IN_ORDER = [t1_guards, t2_replace, t3_update, t4_pdf, t5_audit_clean, t6_audit_broken, t7_cite, t8_sort,
                  t9_place, t10_comments, t11_every_chapter, t12_refcheck,
                  t13_existing_report, t14_edits, t15_web]


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--pack", help="the pack to test (default: the only pack in the kit)")
    ap.add_argument("--template", help="the template id (default: the pack's default template)")
    ap.add_argument("--hidden", action="store_true", help="do not show the Word windows")
    ap.add_argument("--only", help="run only these checks, e.g. 1,9")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    pack = a.pack
    if not pack:
        packs = sorted(p.name for p in workspace.KIT_PACKS.iterdir() if (p / "pack.yaml").exists())
        if len(packs) != 1:
            ap.error(f"name a pack with --pack ({', '.join(packs)})")
        pack = packs[0]
    proj = workspace.for_pack(pack, a.template)
    print(f"[selftest] pack {pack}, template {proj.profile.id}, work folder {proj.test_dir}")
    only = {int(x) for x in a.only.split(",")} if a.only else None
    wl.check_template(proj)
    began = time.monotonic()
    for n, t in enumerate(TESTS_IN_ORDER, 1):
        if only and n not in only:
            continue
        print(f"\n== {n}. {t.__name__[3:]} ==", flush=True)
        start = time.monotonic()
        try:
            t(proj, not a.hidden)
        except Exception as e:  # one broken group must not hide the others
            check(f"{t.__name__} ran to the end", False, f"{type(e).__name__}: {e}")
        print(f"   ({n}. took {time.monotonic() - start:.0f} s)", flush=True)
    wl.check_template(proj)
    failed = [r for r in results if not r[1]]
    print(f"\n{len(results) - len(failed)}/{len(results)} checks passed "
          f"in {(time.monotonic() - began) / 60:.0f} min")
    for name, _, detail in failed:
        print(f"  FAILED: {name} -- {detail}")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
