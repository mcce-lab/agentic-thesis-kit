"""Command line for the report: every change goes through Word itself.

Run it from anywhere inside a thesis workspace (the folder with thesis.yaml),
or pass --workspace PATH. PATH arguments default to the workspace's report.

    py engine/word.py check-template                       # the template's hash, from the profile
    py engine/word.py test-copy NAME [--from PATH]          # byte copy into .cache/word-tests/
    py engine/word.py find "TEXT" [PATH] [--how exact|startswith|contains]
    py engine/word.py replace --index N --expect OLD --text NEW [PATH]
    py engine/word.py update [PATH]                         # all fields, contents, lists; then save
    py engine/word.py place DRAFT --chapter N [PATH] [--replace-placed] [--dry-run]
    py engine/word.py cite --para N --after TEXT KEY [KEY ...] [--path PATH]
    py engine/word.py sync-refs [PATH]                      # rebuild the reference list, then update
    py engine/word.py tables [PATH]                         # chapter tables: header row, design, kept whole
    py engine/word.py sort-cites [PATH]                     # citation groups ascending, then update
    py engine/word.py audit [PATH] [--out FILE]             # read-only, see audit.py
    py engine/word.py xrefs [PATH] [--out FILE]             # read-only link check, see xrefs.py
    py engine/word.py check [PATH]                          # audit + xrefs, both must pass
    py engine/word.py pdf OUT.pdf [PATH] [--pages 1-3 | --chapter N] [--png DIR]
    py engine/word.py text OUT.txt [PATH]                   # main text, read-only (overlap check)
    py engine/word.py comments [FILE] [--out FILE]          # comments and tracked changes, read-only
    py engine/word.py snapshot --label ch1                  # dated read-only copy of the report
    py engine/word.py web-out [--again | --cancel]          # a copy to edit in Word for the web (webcopy.py)
    py engine/word.py web-back FILE [--take]                # what came back from there; make it the report

A report the students already have (the `revise` skill; intake.py, linker.py, edits.py, compare.py):

    py engine/word.py intake [FILE]                         # its state and what to do, read-only
    py engine/word.py adopt FILE [--replace | --keep-only]  # keep it as it came; a copy is the report
    py engine/word.py settle [--accept T1,T3|all] [--reject T2] [--resolve C1] [--delete-comments ...]
    py engine/word.py tidy [PATH] [--dry-run]               # the template's styles, hand formatting off
    py engine/word.py references [PATH]                     # its reference entries, for lit.py match
    py engine/word.py link [PATH] [--dry-run] [--skip IDS]  # typed captions, citations, numbers: live
    py engine/word.py revise EDITS.yaml [PATH] [--dry-run]  # agreed edits, in place, all or none
    py engine/word.py export [PATH] --chapter N|all         # chapters as Markdown drafts, read-only
    py engine/word.py title-page [PATH] [--set ID=TEXT]     # fill or list the placeholders
    py engine/word.py compare OLD [NEW] [--marked OUT.docx] # what changed between two versions

Every command checks the template's hash before and after, uses a Word
instance of its own (visible unless --hidden), and quits only that instance.
Commands that change a document save it only if they succeed. The template and
the snapshots are never opened for editing.
"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import re
import stat
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import wordlib as wl  # noqa: E402
import workspace  # noqa: E402

wdActiveEndPageNumber = 3  # physical page, counted from the first page


def arg_path(proj, p) -> Path:
    """A path from the command line, from the current folder or else the workspace's root."""
    return workspace.file_arg(p, proj.root).resolve() if proj.root else Path(p).resolve()


def doc_path(proj, a) -> Path:
    p = getattr(a, "path", None)
    return arg_path(proj, p) if p else proj.paths["report"]


def cmd_check_template(proj, a) -> int:
    wl.check_template(proj)
    return 0


def cmd_test_copy(proj, a) -> int:
    dest = wl.make_test_copy(proj, a.name, arg_path(proj, a.source) if a.source else None)
    print(f"copied to {dest} (sha256 {wl.sha256(dest)[:12]}...)")
    return 0


def cmd_find(proj, a) -> int:
    with wl.WordSession(proj, visible=not a.hidden) as ws:
        doc = ws.open(doc_path(proj, a), read_only=True)
        hits = wl.find_paragraphs(doc, a.text, a.how)
        for i in hits:
            p = doc.Paragraphs(i)
            print(f"{i:5} [{p.Style.NameLocal}] {wl.para_text(p)[:90]!r}")
        if not hits:
            print("no matching paragraph")
    return 0


def cmd_replace(proj, a) -> int:
    with wl.edit(proj, doc_path(proj, a), visible=not a.hidden) as (ws, doc):
        res = wl.replace_paragraph_text(doc, a.index, a.text, expect_old=a.expect,
                                        clear_highlight=not a.keep_highlight)
        print(f"para {res['index']} [{res['style']}]: {res['old']!r} -> {res['new']!r}")
    return 0


def cmd_update(proj, a) -> int:
    with wl.edit(proj, doc_path(proj, a), visible=not a.hidden) as (ws, doc):
        res = wl.update_all(doc)
        for e in res["errors"]:
            print(f"  Error! field: {{{e['code']}}}")
    return 0


def cmd_place(proj, a) -> int:
    import place_draft
    if a.dry_run:
        return place_draft.dry_run(proj, arg_path(proj, a.draft))
    place_draft.place(proj, doc_path(proj, a), arg_path(proj, a.draft), a.chapter, not a.hidden, a.replace_placed)
    return 0


def cmd_pdf(proj, a) -> int:
    """Export the document, a page range or one chapter's pages to PDF (read-only)."""
    first = last = None
    if a.pages:
        first, _, last = a.pages.partition("-")
        first, last = int(first), int(last or first)
    with wl.WordSession(proj, visible=not a.hidden) as ws:
        doc = ws.open(doc_path(proj, a), read_only=True)
        if a.chapter:
            import place_draft
            h, nxt = place_draft.chapter_bounds(proj, doc, a.chapter)
            s, e = doc.Paragraphs(h).Range.Start, doc.Paragraphs(nxt).Range.Start
            first = doc.Range(s, s).Information(wdActiveEndPageNumber)
            last = max(first, doc.Range(e, e).Information(wdActiveEndPageNumber) - 1)
            print(f"[pdf] Chapter {a.chapter}: physical pages {first}-{last}")
        out = wl.export_pdf(doc, a.out, first, last)
    if a.png:
        for f in wl.pdf_pages_to_png(out, a.png):
            print(f"[png] {f}")
    return 0


def cmd_text(proj, a) -> int:
    """The document's main text through Word (read-only), for the overlap check."""
    with wl.WordSession(proj, visible=not a.hidden) as ws:
        doc = ws.open(doc_path(proj, a), read_only=True)
        text = doc.Content.Text
    text = text.replace("\r\x07", "\n").replace("\x07", "\t").replace("\r", "\n").replace("\x0b", "\n")
    text = text.replace("\x0c", "\n").replace("\x1e", "-").replace("\x1f", "").replace("‎", "")
    Path(a.out).parent.mkdir(parents=True, exist_ok=True)
    Path(a.out).write_text(text, encoding="utf-8")
    print(f"[text] {len(text.split())} words -> {a.out}")
    return 0


def cmd_comments(proj, a) -> int:
    """List a Word file's comments and tracked changes, read-only (D41): for a report the
    supervisor sent back. Nothing is accepted or rejected; the file is never saved."""
    path = arg_path(proj, a.file) if a.file else proj.paths["report"]
    before = wl.sha256(path)
    with wl.WordSession(proj, visible=not a.hidden) as ws:
        doc = ws.open(path, read_only=True)
        items = wl.comments_and_changes(doc)
    if wl.sha256(path) != before:
        raise RuntimeError(f"{path.name} changed while it was read; restore it")
    n_c = sum(1 for x in items if x["kind"] == "comment")
    lines = [f"# Comments and tracked changes in {path.name}", "",
             f"{n_c} comment(s), {len(items) - n_c} tracked change(s); sha256 {before}. Read through Word; "
             "nothing was accepted, rejected or saved.", "",
             "| # | Kind | Under | Page | Who | Text | On |", "|---|---|---|---|---|---|---|"]
    for x in items:
        on = x["on"][:120] or (f"one change of wording with {', '.join(x['with'])}" if x.get("with") else "")
        cells = [x["id"], x["kind"] + (" (resolved)" if x.get("resolved") else ""), x["heading"], str(x["page"]),
                 x["author"], x["text"][:300], on]
        lines.append("| " + " | ".join(c.replace("|", "\\|") for c in cells) + " |")
    if any(x.get("with") for x in items):
        lines += ["", "One change of wording is an insertion and a deletion together: accept both for the new words, "
                      "reject both for the old ones."]
    text = "\n".join(lines) + "\n"
    print(text)
    if a.out:
        out = arg_path(proj, a.out)
        if proj.is_protected(out) or "meetings" in out.parts and out.parent.name != "meetings":
            raise PermissionError(f"{out} is in a read-only folder; write the list elsewhere (.cache/)")
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(text, encoding="utf-8", newline="\n")
        print(f"[comments] {len(items)} item(s) -> {out}")
    return 0


def cmd_cite(proj, a) -> int:
    """Cite one or more .bib keys after a text in a paragraph, then sync and update."""
    import refs
    with wl.edit(proj, doc_path(proj, a), visible=not a.hidden) as (ws, doc):
        refs.cite_after_text(proj, doc, a.para, a.after, a.keys)
        order = refs.sync_references(proj, doc)
        res = wl.update_all(doc)
        print(f"cited {', '.join(a.keys)} in paragraph {a.para}; reference list: {len(order)} entries")
        for e in res["errors"]:
            print(f"  Error! field: {{{e['code']}}}")
    return 0


def cmd_tables(proj, a) -> int:
    """Apply the workspace's table settings to every chapter table: the header row, the
    table design and keeping tables whole. The template's own sample tables are left alone."""
    import audit
    with wl.edit(proj, doc_path(proj, a), visible=not a.hidden) as (ws, doc):
        lines = audit.set_chapter_tables(proj, ws, doc)
        for line in lines:
            print(f"  {line}")
        print(f"{len(lines)} chapter table(s) checked and set to the workspace's table settings")
    return 1 if any("STILL:" in line for line in lines) else 0


def cmd_adopt(proj, a) -> int:
    import intake
    return intake.adopt(proj, arg_path(proj, a.file), a.replace,
                        lambda src, label, note: take_snapshot(proj, src, label, note), a.keep_only)


def cmd_intake(proj, a) -> int:
    import intake
    return intake.intake(proj, doc_path(proj, a), not a.hidden, arg_path(proj, a.out) if a.out else None)


def cmd_export(proj, a) -> int:
    import intake
    if a.chapter != "all" and not a.chapter.isdigit():
        raise ValueError("--chapter takes a number or `all`")
    return intake.export(proj, doc_path(proj, a), a.chapter,
                         arg_path(proj, a.out) if a.out else proj.paths["cache"] / "export", not a.hidden)


def cmd_title_page(proj, a) -> int:
    import intake
    bad = [x for x in a.set or [] if "=" not in x]
    if bad:
        raise ValueError(f"--set takes ID=TEXT, not {bad[0]!r}")
    return intake.title_page(proj, doc_path(proj, a), dict(x.split("=", 1) for x in a.set or []), not a.hidden,
                             a.dry_run, a.approval_own_page)


def cmd_compare(proj, a) -> int:
    import compare
    return compare.compare(proj, arg_path(proj, a.old), arg_path(proj, a.new) if a.new else proj.paths["report"],
                           not a.hidden, arg_path(proj, a.out) if a.out else None,
                           arg_path(proj, a.marked) if a.marked else None)


def cmd_web_out(proj, a) -> int:
    import webcopy
    return webcopy.out(proj, a.again, a.cancel, lambda *x: make_snapshot(proj, *x))


def cmd_web_back(proj, a) -> int:
    import webcopy
    return webcopy.back(proj, arg_path(proj, a.file), arg_path(proj, a.base) if a.base else None, a.take, a.replace,
                        not a.hidden, arg_path(proj, a.out) if a.out else None, lambda *x: make_snapshot(proj, *x))


def cmd_references(proj, a) -> int:
    import linker
    return linker.references(proj, doc_path(proj, a), not a.hidden)


def cmd_tidy(proj, a) -> int:
    import linker
    return linker.tidy(proj, doc_path(proj, a), not a.hidden, a.dry_run)


def cmd_link(proj, a) -> int:
    import linker
    return linker.link(proj, doc_path(proj, a), not a.hidden, a.dry_run, a.unlink_manager,
                       {x for part in a.skip or [] for x in part.split(",")},
                       set(a.only or ["captions", "citations", "numbers"]))


def cmd_revise(proj, a) -> int:
    import edits
    return edits.revise(proj, doc_path(proj, a), arg_path(proj, a.edits), not a.hidden, a.dry_run,
                        arg_path(proj, a.out) if a.out else None)


def cmd_settle(proj, a) -> int:
    import edits
    if not (a.accept or a.reject or a.resolve or a.delete_comments):
        raise ValueError("say what to do: --accept, --reject, --resolve or --delete-comments")
    return edits.settle(proj, doc_path(proj, a), not a.hidden, a.accept, a.reject, a.resolve, a.delete_comments)


def cmd_sync_refs(proj, a) -> int:
    import refs
    with wl.edit(proj, doc_path(proj, a), visible=not a.hidden) as (ws, doc):
        order = refs.sync_references(proj, doc)
        res = wl.update_all(doc)
        print(f"reference list rebuilt: {len(order)} entries, in order of first citation")
        for n, k in enumerate(order, 1):
            print(f"  [{n}] {k}")
        for e in res["errors"]:
            print(f"  Error! field: {{{e['code']}}}")
    return 0


def cmd_sort_cites(proj, a) -> int:
    import refs
    path = doc_path(proj, a)
    with wl.WordSession(proj, visible=not a.hidden) as ws:
        doc = ws.open(path, read_only=True)
        bad = refs.unsorted_groups(proj, doc)
        for g in bad:
            print(f"  out of order: {', '.join(g['shown'])} ({', '.join(g['keys'])})")
    if not bad:
        print("every citation group is already in ascending order; nothing changed")
        return 0
    with wl.edit(proj, path, visible=not a.hidden) as (ws, doc):
        log = refs.sort_citations(proj, doc, ws.word)
        res = wl.update_all(doc)
        for ln in log:
            print("  " + ln)
        if res["errors"]:
            raise RuntimeError(f"'Error!' fields after sorting: {res['errors']}; not saving")
        if refs.unsorted_groups(proj, doc):
            raise RuntimeError("a citation group is still out of order; not saving")
    print(f"sorted {len(bad)} citation group(s)")
    return 0


def _report(text: str, out: str | None) -> None:
    sys.stdout.reconfigure(encoding="utf-8")
    print(text)
    if out:
        Path(out).parent.mkdir(parents=True, exist_ok=True)
        Path(out).write_text(text, encoding="utf-8")


def cmd_audit(proj, a) -> int:
    import audit
    text, code = audit.run_audit(proj, doc_path(proj, a), visible=not a.hidden)
    _report(text, a.out)
    return code


def cmd_xrefs(proj, a) -> int:
    import xrefs
    text, code = xrefs.run_check(proj, doc_path(proj, a), visible=not a.hidden)
    _report(text, a.out)
    return code


def cmd_check(proj, a) -> int:
    import audit
    import xrefs
    path = doc_path(proj, a)
    t1, c1 = audit.run_audit(proj, path, visible=not a.hidden)
    t2, c2 = xrefs.run_check(proj, path, visible=not a.hidden)
    out = proj.paths["cache"] / "checks"
    out.mkdir(parents=True, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M")
    (out / f"audit_{stamp}.txt").write_text(t1, encoding="utf-8")
    (out / f"xrefs_{stamp}.txt").write_text(t2, encoding="utf-8")
    sys.stdout.reconfigure(encoding="utf-8")
    print(t1.split("SUMMARY")[-1].strip())
    print(t2.split("## Violations")[-1].strip())
    print(f"\nfull reports: {out / f'audit_{stamp}.txt'} and {out / f'xrefs_{stamp}.txt'}")
    print("CHECK: " + ("PASS" if c1 == 0 and c2 == 0 else "FAIL"))
    return 1 if (c1 or c2) else 0


def cmd_snapshot(proj, a) -> int:
    return take_snapshot(proj, proj.paths["report"], a.label, a.note)


def take_snapshot(proj, src: Path, label: str, note: str | None = None) -> int:
    make_snapshot(proj, src, label, note)
    return 0


def make_snapshot(proj, src: Path, label: str, note: str | None = None) -> Path:
    """A read-only copy of a report in the snapshots folder, named thesis_vNN_<label>.docx,
    with its hash recorded in the versions log."""
    if wl.own_lock_files(src):
        raise SystemExit("the report seems to be open in Word (a ~$ lock file is next to it): "
                         "save and close it, then take the snapshot")
    label = re.sub(r"[^A-Za-z0-9_-]+", "-", label).strip("-")
    snaps = proj.paths["snapshots"]
    snaps.mkdir(parents=True, exist_ok=True)
    nums = [int(m.group(1)) for f in snaps.glob("*.docx") if (m := re.search(r"_v(\d+)", f.stem))]
    n = max(nums, default=0) + 1
    dest = snaps / f"{proj.paths['report'].stem}_v{n:02d}_{label}.docx"
    data = src.read_bytes()
    dest.write_bytes(data)
    os.chmod(dest, stat.S_IREAD)
    digest = wl.sha256(dest)
    log = proj.paths["versions_log"]
    if not log.exists():
        log.parent.mkdir(parents=True, exist_ok=True)
        log.write_text("# Report versions\n\nRead-only snapshots of the report, newest last. Never edit one; "
                       "to go back, copy it over the report and say so in the log.\n\n"
                       "| Version | Date | File | SHA-256 | What it holds |\n|---|---|---|---|---|\n",
                       encoding="utf-8")
    rel = dest.relative_to(proj.root) if proj.root else dest
    with log.open("a", encoding="utf-8") as f:
        f.write(f"| v{n:02d} | {dt.date.today().isoformat()} | `{rel.as_posix()}` | `{digest[:16]}…` | "
                f"{note or label} |\n")
    print(f"snapshot v{n:02d}: {dest} (read-only, sha256 {digest[:12]}...), recorded in {log.name}")
    return dest


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--hidden", action="store_true", help="do not show the Word window")
    ap.add_argument("--workspace", type=Path, help="the thesis workspace (default: the one around this folder)")
    sub = ap.add_subparsers(dest="cmd", required=True)

    sub.add_parser("check-template").set_defaults(fn=cmd_check_template)

    s = sub.add_parser("test-copy")
    s.add_argument("name")
    s.add_argument("--from", dest="source")
    s.set_defaults(fn=cmd_test_copy)

    s = sub.add_parser("find")
    s.add_argument("text")
    s.add_argument("path", nargs="?")
    s.add_argument("--how", default="contains", choices=["exact", "startswith", "contains"])
    s.set_defaults(fn=cmd_find)

    s = sub.add_parser("replace")
    s.add_argument("path", nargs="?")
    s.add_argument("--index", type=int, required=True)
    s.add_argument("--expect", required=True, help="the paragraph's current text (guard)")
    s.add_argument("--text", required=True)
    s.add_argument("--keep-highlight", action="store_true")
    s.set_defaults(fn=cmd_replace)

    s = sub.add_parser("update")
    s.add_argument("path", nargs="?")
    s.set_defaults(fn=cmd_update)

    s = sub.add_parser("place", help="place a Markdown chapter draft (see place_draft.py)")
    s.add_argument("draft")
    s.add_argument("path", nargs="?")
    s.add_argument("--chapter", type=int, required=True)
    s.add_argument("--replace-placed", action="store_true")
    s.add_argument("--dry-run", action="store_true")
    s.set_defaults(fn=cmd_place)

    s = sub.add_parser("pdf")
    s.add_argument("out")
    s.add_argument("path", nargs="?")
    s.add_argument("--pages", help="physical pages, e.g. 1-1 or 3-5")
    s.add_argument("--chapter", type=int, help="only this chapter's pages")
    s.add_argument("--png", help="also render the PDF pages to PNG in this folder")
    s.set_defaults(fn=cmd_pdf)

    s = sub.add_parser("text")
    s.add_argument("out")
    s.add_argument("path", nargs="?")
    s.set_defaults(fn=cmd_text)

    s = sub.add_parser("comments", help="list a Word file's comments and tracked changes (read-only)")
    s.add_argument("file", nargs="?", help="default: the report")
    s.add_argument("--out", help="also write the list here (for example .cache/comments.md)")
    s.set_defaults(fn=cmd_comments)

    s = sub.add_parser("adopt", help="make a report the students already have the workspace's report")
    s.add_argument("file")
    s.add_argument("--replace", action="store_true", help="also when the report already holds work (snapshot first)")
    s.add_argument("--keep-only", action="store_true",
                   help="only keep a read-only copy; for a report that is not built on the template")
    s.set_defaults(fn=cmd_adopt)

    s = sub.add_parser("intake", help="what state a report is in and what to do about it (read-only)")
    s.add_argument("path", nargs="?")
    s.add_argument("--out", help="where to write it (default: log/checks/)")
    s.set_defaults(fn=cmd_intake)

    s = sub.add_parser("export", help="chapters of the report as Markdown drafts, with their pictures (read-only)")
    s.add_argument("path", nargs="?")
    s.add_argument("--chapter", required=True, metavar="N|all")
    s.add_argument("--out", help="the folder to write to (default: .cache/export/)")
    s.set_defaults(fn=cmd_export)

    s = sub.add_parser("title-page", help="fill the title page's placeholders, or list the open ones")
    s.add_argument("path", nargs="?")
    s.add_argument("--set", action="append", metavar="ID=TEXT", help="repeat for each field")
    s.add_argument("--dry-run", action="store_true")
    s.add_argument("--approval-own-page", action="store_true",
                   help="start the \"Approved By\" table on a page of its own, so that no row is cut off "
                        "(ask the supervisor)")
    s.set_defaults(fn=cmd_title_page)

    s = sub.add_parser("compare", help="what changed between two versions of the report (read-only)")
    s.add_argument("old")
    s.add_argument("new", nargs="?", help="default: the report")
    s.add_argument("--out", help="where to write the list (default: log/checks/)")
    s.add_argument("--marked", metavar="FILE.docx", help="also a copy with the differences as tracked changes")
    s.set_defaults(fn=cmd_compare)

    s = sub.add_parser("web-out", help="a copy of the report to edit in Word for the web (see webcopy.py)")
    s.add_argument("--again", action="store_true", help="a new copy, although one is out and was never edited")
    s.add_argument("--cancel", action="store_true", help="no copy is to come back; the report can be changed again")
    s.set_defaults(fn=cmd_web_out)

    s = sub.add_parser("web-back", help="what a copy edited in Word for the web changed and lost; take it in")
    s.add_argument("file", help="the copy downloaded from Word for the web")
    s.add_argument("--base", metavar="FILE", help="the version it was made from (default: what web-out noted)")
    s.add_argument("--take", action="store_true", help="make it the workspace's report (snapshot first)")
    s.add_argument("--replace", action="store_true", help="also when the report here changed since (snapshot first)")
    s.add_argument("--out", help="where to write what was found (default: log/checks/)")
    s.set_defaults(fn=cmd_web_back)

    s = sub.add_parser("references", help="list the report's own reference entries, for lit.py match (read-only)")
    s.add_argument("path", nargs="?")
    s.set_defaults(fn=cmd_references)

    s = sub.add_parser("tidy", help="the template's styles for the students' paragraphs, hand formatting off")
    s.add_argument("path", nargs="?")
    s.add_argument("--dry-run", action="store_true")
    s.set_defaults(fn=cmd_tidy)

    s = sub.add_parser("link", help="typed captions, citations and numbers become Word's own")
    s.add_argument("path", nargs="?")
    s.add_argument("--dry-run", action="store_true")
    s.add_argument("--only", action="append", choices=["captions", "citations", "numbers"], help="repeat to combine")
    s.add_argument("--skip", nargs="+", metavar="ID", help="leave these out (the IDs of the dry run)")
    s.add_argument("--unlink-manager", action="store_true",
                   help="turn Zotero, Mendeley, EndNote or Word-source citations into the kit's own")
    s.set_defaults(fn=cmd_link)

    s = sub.add_parser("revise", help="apply a YAML file of edits to the report (see edits.py)")
    s.add_argument("edits")
    s.add_argument("path", nargs="?")
    s.add_argument("--dry-run", action="store_true", help="check that every edit can be applied; change nothing")
    s.add_argument("--out", help="where to write the before-and-after table (default: log/checks/)")
    s.set_defaults(fn=cmd_revise)

    s = sub.add_parser("settle", help="accept or reject tracked changes, resolve or delete comments")
    s.add_argument("path", nargs="?")
    s.add_argument("--accept", metavar="T1,T3|all")
    s.add_argument("--reject", metavar="T2|all")
    s.add_argument("--resolve", metavar="C1,C2|all")
    s.add_argument("--delete-comments", metavar="C1|resolved|all")
    s.set_defaults(fn=cmd_settle)

    s = sub.add_parser("cite", help="cite .bib keys after a text in a paragraph, then sync and update")
    s.add_argument("--path")
    s.add_argument("--para", type=int, required=True, help="paragraph index (see `find`)")
    s.add_argument("--after", required=True, help="text the citation goes right after")
    s.add_argument("keys", nargs="+")
    s.set_defaults(fn=cmd_cite)

    for name, fn in (("sync-refs", cmd_sync_refs), ("sort-cites", cmd_sort_cites)):
        s = sub.add_parser(name)
        s.add_argument("path", nargs="?")
        s.set_defaults(fn=fn)

    for name, fn in (("audit", cmd_audit), ("xrefs", cmd_xrefs)):
        s = sub.add_parser(name)
        s.add_argument("path", nargs="?")
        s.add_argument("--out")
        s.set_defaults(fn=fn)

    s = sub.add_parser("tables", help="set every chapter table to the workspace's table settings "
                                      "(header row, table design, kept whole)")
    s.add_argument("path", nargs="?")
    s.set_defaults(fn=cmd_tables)

    s = sub.add_parser("check", help="audit and link check together; both must pass")
    s.add_argument("path", nargs="?")
    s.set_defaults(fn=cmd_check)

    s = sub.add_parser("snapshot", help="a dated read-only copy of the report")
    s.add_argument("--label", required=True, help="what it holds, e.g. ch1")
    s.add_argument("--note", help="a longer note for the versions log")
    s.set_defaults(fn=cmd_snapshot)

    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        proj = workspace.load(a.workspace)
        return a.fn(proj, a)
    except (RuntimeError, ValueError, KeyError, OSError) as e:   # a refusal or a wrong argument, said plainly
        if os.environ.get("THESIS_DEBUG"):
            raise
        text = e.args[0] if isinstance(e, KeyError) and e.args else e
        print(f"\n!! {text}")
        return 2


if __name__ == "__main__":
    sys.exit(main())
