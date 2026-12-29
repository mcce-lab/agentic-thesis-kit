"""Take in a report the students already have, and see what it needs.

  word.py adopt FILE [--replace]    keep the file as it came, as a read-only snapshot, and make a
                                    copy of it the workspace's report
  word.py intake [FILE]             read a report and say what state it is in: is it built on the
                                    template, which chapters are written, what was typed by hand
                                    that Word should make, the comments and tracked changes, and
                                    what to do about it, in order. Read-only
  word.py export --chapter N|all    a chapter of the report as a Markdown draft (the format of
                                    drafts/README.md) with its pictures, so that it can be read,
                                    checked against its sources, or moved into the template
  word.py title-page [--set ID=TEXT]    fill the title page's placeholders

Nothing is judged here that a person must judge: the survey counts and lists.
"""
from __future__ import annotations

import base64
import datetime as dt
import hashlib
import re
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

import audit
import bib as bibmod
import docmap
import linker
import wordlib as wl

WD_STAT_WORDS, WD_STAT_PAGES = 0, 2
PKG = "{http://schemas.microsoft.com/office/2006/xmlPackage}"


# --------------------------------------------------------------------------
# Adopting a file
# --------------------------------------------------------------------------
def check_file(path: Path) -> None:
    if not path.exists():
        raise FileNotFoundError(f"{path} was not found")
    if path.suffix.lower() != ".docx":
        raise ValueError(f"{path.name} is not a .docx file. Open it in Word and use File > Save As > Word Document "
                         "(.docx); from Google Docs, use File > Download > Microsoft Word")
    if path.read_bytes()[:2] != b"PK":
        raise ValueError(f"{path.name} is not a readable .docx file: locked with a password (in Word: File > Info > "
                         "Protect Document > Encrypt with Password, empty the box, and save), renamed from another "
                         "format, or damaged")
    if wl.asks_first(path) == "password":
        raise ValueError(f"{path.name} cannot be read: {wl.ASKS['password']}")


def adopt(proj, source: Path, replace: bool, snapshot, keep_only: bool = False) -> int:
    """`snapshot(source, label, note)` makes the read-only copy (word.py's own)."""
    check_file(source)
    if keep_only:
        snapshot(source, "as-received", f"as the students brought it: {source.name}; not the report itself")
        return 0
    report = proj.paths["report"]
    if source.resolve() == report.resolve():
        raise ValueError("this file is the workspace's report already; look at it with `word.py intake`")
    wl.refuse_while_out(proj)
    if wl.own_lock_files(source):
        raise RuntimeError(f"{source.name} seems to be open in Word: save and close it first")
    if report.exists():
        if wl.own_lock_files(report):
            raise RuntimeError(f"{report.name} seems to be open in Word: save and close it first")
        untouched = hashlib.sha256(report.read_bytes()).hexdigest() == proj.profile.sha256
        if not untouched and not replace:
            raise RuntimeError(f"{report.name} is no longer the empty template: it holds work. To put "
                               f"{source.name} in its place, use --replace (a snapshot of it is taken first)")
        if not untouched:
            snapshot(report, "before-replacing", f"the report before {source.name} took its place")
    data = source.read_bytes()
    snapshot(source, "as-received", f"as the students brought it: {source.name}")
    report.parent.mkdir(parents=True, exist_ok=True)
    report.write_bytes(data)
    print(f"{source.name} is now the workspace's report: {report}")
    print("next: word.py intake")
    return 0


# --------------------------------------------------------------------------
# The survey
# --------------------------------------------------------------------------
def instruction_kinds(paras: list[dict]) -> Counter:
    return Counter(p["kind"] for p in paras if not p["empty"])


def chapter_rows(proj, paras, lines, outline, st, doc) -> list[dict]:
    """One row per chapter: what is written, what is still the template's text."""
    labels = docmap.labels_of(proj)
    starts = [c.start for c in outline.chapters] + [outline.limit]
    fixed = {c["number"]: c for c in proj.profile.get("chapters", [])}
    rows = []
    for k, c in enumerate(outline.chapters):
        n = int(re.search(r"\d+", c.number).group())
        ours = own = left = words = figs = tabs = 0
        for p, ln in zip(paras, lines):
            if not starts[k] < ln.start < starts[k + 1] or p["empty"]:
                continue
            h = outline.head(ln.start)
            if h is not None and h.number and not h.number[0].isdigit() and not h.number.startswith(outline.label):
                continue                              # an appendix after the last chapter
            if p["kind"] == "template":
                left += 0 if ln.level else 1
                continue
            own += 1
            if not ln.level:
                ours += 1
                words += len(ln.shown.split())
            cap = docmap.typed_caption(ln.text, labels) if ln.style in st.captions else \
                docmap.is_caption_text(ln.text, labels) if not ln.table else None
            if cap:
                figs += cap["kind"] == "figure"
                tabs += cap["kind"] == "table"
        state = "written" if ours and not left else "not started" if not ours else "partly: template text left"
        want = fixed.get(n, {})
        title_ok = not want.get("fixed") or " ".join(want["title"].split()).casefold() == c.shown.casefold()
        rows.append({"n": n, "title": c.shown, "state": state, "left": left, "words": words, "figures": figs,
                     "tables": tabs, "title_ok": title_ok, "want": want.get("title", ""), "start": c.start})
    return rows


def survey(proj, ws, path: Path) -> dict:
    """Everything the intake report says about one file. Read-only."""
    doc = ws.open(path, read_only=True)
    tpl = ws.open(wl.make_test_copy(proj, "_intake_reference_template"), read_only=True)
    ws.word.ScreenUpdating = False
    st = proj.styles(doc)
    out: dict = {"file": path.name, "locked": wl.protection(doc)}
    names = {s.NameLocal for s in doc.Styles}
    base = {audit.base_name(n) for n in names}
    wanted = {st.body, st.bullet, st.figure, st.table_caption, st.table_header, st.table_cell, st.reference}
    out["missing_styles"] = sorted(wanted - base)
    tnames = {s.NameLocal for s in tpl.Styles}
    out["changed_styles"] = [] if out["missing_styles"] else sorted(
        audit.styles_to_compare(tpl, doc, tnames & names)[0])
    out["sections"] = (doc.Sections.Count, tpl.Sections.Count)
    doc.Repaginate()
    out["pages"] = doc.ComputeStatistics(WD_STAT_PAGES)
    out["words"] = doc.ComputeStatistics(WD_STAT_WORDS)
    paras = audit.collect_paragraphs(doc)
    audit.classify(audit.collect_paragraphs(tpl), paras, st.generated)
    fields = docmap.read_fields(doc)
    lines = docmap.read_lines(proj, doc, fields)
    outline = docmap.Outline(proj, lines, st)
    out["chapters"] = chapter_rows(proj, paras, lines, outline, st, doc)
    out["has_references_title"] = outline.references is not None

    labels, words = docmap.labels_of(proj), docmap.mention_labels(proj)
    typed_caps, live_caps, no_caption, mentions, author_year = [], [], [], [], []
    body = [ln for ln in lines if outline.first <= ln.start < outline.limit]
    kinds = {ln.index: p["kind"] for ln, p in zip(lines, paras)}
    wrong = Counter()
    for ln in body:
        if kinds[ln.index] not in ("ours", "edited") or not ln.shown:
            continue
        seq = any(re.search(r"\bSEQ\b", f.code) for f in ln.fields)
        cap = None if ln.table or ln.level else docmap.is_caption_text(ln.text, labels)
        if seq and ln.style in st.captions:
            live_caps.append(ln)
        elif cap:
            typed_caps.append(ln)
        elif linker.picture_line(ln):
            near = [linker.neighbour(lines, ln.index - 1, s) for s in (1, -1)]
            if not any(x and (x.style in st.captions or docmap.is_caption_text(x.text, labels)) for x in near):
                no_caption.append(ln)
        if not cap and (ln.style not in st.allowed and not ln.level or ln.table and (
                st.heading_level(ln.style) or ln.style == st.unnumbered_title)):
            wrong[ln.style] += 1
        if ln.style not in st.generated and not cap and not ln.level:
            mentions += [m for m in docmap.typed_mentions(ln, words) if not m["other"]]
            author_year += docmap.AUTHOR_YEAR.findall(docmap.flat(ln.text))
    entries, cites, _ = linker.survey_references(proj, doc, lines, outline, fields)
    own_refs = [e for e in entries if kinds.get(e["index"]) != "template"]
    out.update(typed_captions=len(typed_caps), live_captions=len(live_caps), typed_mentions=len(mentions),
               no_caption=[f"{outline.where(ln.start)}, para {ln.index}" for ln in no_caption],
               wrong_styles=dict(wrong), author_year=len(author_year), typed_citations=len(cites),
               kit_citations=sum(1 for f in fields if f.bookmark.lower().startswith(bibmod.BOOKMARK_PREFIX)),
               entries=len(own_refs), uncited=[e["n"] for e in own_refs if not e["cited"]],
               with_key=sum(1 for e in own_refs if e["key"]))
    managers = Counter(f.manager for f in fields if f.manager)
    for cc in doc.ContentControls:
        if "MENDELEY_CITATION" in (cc.Tag or ""):
            managers["Mendeley"] += 1
    out["managers"] = dict(managers)
    out["floating"] = sum(1 for s in doc.Shapes if s.Type in (11, 13))      # pictures not in line with text
    out["equations"] = doc.OMaths.Count
    out["comments"] = doc.Comments.Count
    out["comments_open"] = sum(1 for i in range(1, doc.Comments.Count + 1) if not wl.is_resolved(doc.Comments(i)))
    out["changes"] = doc.Revisions.Count
    out["tracking"] = bool(doc.TrackRevisions)
    out["title_left"] = [f["id"] for f in title_fields(proj, doc) if f["open"]] if not out["missing_styles"] else []
    out["title_pages"] = title_page_pages(doc)
    front = {}
    for h in outline.heads:
        if h.style == st.unnumbered_title and h.start < outline.first:
            nxt = min([x.start for x in outline.heads if x.start > h.start] + [outline.first])
            mine = [ln for ln in lines if h.start < ln.start < nxt and ln.shown]
            if any(ln.style in st.generated for ln in mine):      # the contents and the lists: Word's own
                continue
            front[h.shown] = (sum(len(ln.shown.split()) for ln in mine if kinds[ln.index] != "template"),
                              any(kinds[ln.index] == "template" for ln in mine))
    out["front"] = front
    out["heading_problems"] = [f"{h.number} {h.shown[:60]}" for h in outline.heads
                               if h.level and kinds[h.index] in ("ours", "edited") and linker.TYPED_HEADING.match(h.text)
                               and h.number]
    ws.close(tpl)
    ws.close(doc)
    return out


def steps(s: dict, proj) -> list[str]:
    """What to do, in the order that works."""
    out = []
    if s["missing_styles"]:
        f = s["file"]
        out.append("The report is not built on the university's template (its styles "
                   f"{', '.join(s['missing_styles'][:4])} are missing), so its chapters move into a fresh copy of it. "
                   f"Keep the file as it came: `word.py adopt \"{f}\" --keep-only`.")
        if s["comments"] or s["changes"]:
            out.append(f"Write down the notes in it first (`word.py comments \"{f}\"`): {s['comments_open']} open "
                       f"comment(s), {s['changes']} tracked change(s). Accept or reject the changes in Word.")
        out.append(f"Get its sources into the bib: `word.py references \"{f}\"`, `lit.py match`, `lit.py match --add`.")
        out.append(f"Write its chapters out as drafts: `word.py export \"{f}\" --chapter all --out drafts`. The "
                   "pictures come along; citations become [@key] where the source is in the bib; equations are done "
                   "again in Word.")
        out.append("Go through each draft with the students against the original and the notes, and against "
                   "`kit.py checklist --chapter N`. Then place it (`word.py place`), check (`word.py check`) and take a "
                   "snapshot.")
        return out
    if s.get("locked"):
        out.append(f"The file cannot be changed: {s['locked']}. Do this in the students' own Word, then read it again.")
    if s["comments"] or s["changes"]:
        out.append(f"List the notes in the file (`word.py comments`): {s['comments_open']} open comment(s), "
                   f"{s['changes']} tracked change(s). Keep them as a record (the `supervisor` skill).")
    if s["changes"]:
        out.append("Go through the tracked changes with the students and accept or reject each one (`word.py settle "
                   "--accept T1,... --reject T2,...`). The next steps refuse to run while any is open.")
    if s["changed_styles"]:
        out.append(f"{len(s['changed_styles'])} style(s) no longer match the template: "
                   f"{', '.join(s['changed_styles'][:8])}. The audit says how; put each back by hand in Word "
                   "(Modify Style), or place the chapters in a fresh copy of the template.")
    if s["sections"][0] != s["sections"][1]:
        out.append(f"The report has {s['sections'][0]} section(s) and the template {s['sections'][1]}: a section "
                   "break was added or deleted, which moves margins, headers and page numbers. Check it in Word.")
    if s["wrong_styles"] or s["heading_problems"]:
        n = sum(s["wrong_styles"].values())
        out.append(f"Give {n} paragraph(s) the template's styles (`word.py tidy --dry-run`, then `word.py tidy`).")
    if s["managers"]:
        out.append(f"Citations made by {', '.join(s['managers'])}: decide with the students whether they keep that "
                   "program or hand its citations to the kit (`word.py link --unlink-manager`)."
                   + (f" {s['typed_citations']} more are typed by hand: a report has one reference list, so these "
                      "either go into that program too, or all go to the kit." if s["typed_citations"] else ""))
    if s["entries"] and s["with_key"] < s["entries"]:
        out.append(f"Check the {s['entries']} reference(s) against their records: `word.py references`, then "
                   "`lit.py match`, then `lit.py match --add`.")
    if s["author_year"]:
        out.append(f"{s['author_year']} citation(s) in the form (Author, year): the program uses numbered IEEE "
                   "citations; replace each with `word.py revise` and [@key].")
    if s["typed_captions"] or s["typed_citations"] or s["typed_mentions"]:
        out.append(f"Make what was typed by hand live: {s['typed_captions']} caption(s), {s['typed_citations']} "
                   f"citation(s), {s['typed_mentions']} figure, table, section or chapter number(s) (`word.py link "
                   "--dry-run`, then `word.py link`, then `word.py tables`).")
    if s["no_caption"]:
        out.append(f"{len(s['no_caption'])} picture(s) without a caption: {'; '.join(s['no_caption'][:5])}.")
    if s["floating"]:
        out.append(f"{s['floating']} picture(s) float over the text: set each to 'In Line with Text' in Word.")
    part = [r for r in s["chapters"] if r["state"].startswith("partly")]
    if part:
        out.append("Template text is still inside " + ", ".join(f"Chapter {r['n']} ({r['left']} paragraph(s))"
                                                                for r in part) + ": replace or delete it.")
    if s["title_left"]:
        out.append(f"Fill the title page: {', '.join(s['title_left'])} (`word.py title-page`).")
    out.append("Answer the notes with edits in one file (`word.py revise`), chapter by chapter, reading each chapter "
               "against what the template asks for (`kit.py checklist --chapter N`).")
    out.append("Check the whole report (`word.py check`) and take a snapshot (`word.py snapshot`).")
    return out


def as_text(s: dict, proj) -> str:
    L = [f"# The state of {s['file']}", "",
         f"{dt.datetime.now():%Y-%m-%d %H:%M}, read through Word; nothing was changed. {s['pages']} pages, "
         f"{s['words']} words.", ""]
    if s["missing_styles"]:
        L += [f"**Not built on the template {proj.profile.id}**: no {', '.join(s['missing_styles'])} style.", ""]
    else:
        L += [f"Built on the template {proj.profile.id}" + (
            f", but {len(s['changed_styles'])} style(s) were changed: {', '.join(s['changed_styles'][:12])}."
            if s["changed_styles"] else "; its styles are unchanged."), ""]
    if s["chapters"]:
        L += ["| Chapter | State | Words | Figures | Tables | Template text left |", "|---|---|---|---|---|---|"]
        for r in s["chapters"]:
            title = f"{r['n']} {r['title']}" + ("" if r["title_ok"] else f" (the template's title is {r['want']!r})")
            L.append(f"| {title} | {r['state']} | {r['words'] or ''} | {r['figures'] or ''} | {r['tables'] or ''} | "
                     f"{r['left'] or ''} |")
        L.append("")
    else:
        L += ["No chapter title numbered by Word was found.", ""]
    if s["front"]:
        L += ["Front matter: " + "; ".join(f"{k.capitalize()}: " + (f"{n} words" if n else "")
                                           + (" and " if n and left else "") + ("template text" if left else "")
                                           + ("empty" if not n and not left else "")
                                           for k, (n, left) in s["front"].items()) + ".", ""]
    L += ["| What | Made by Word | Typed by hand |", "|---|---|---|",
          f"| Captions | {s['live_captions']} | {s['typed_captions']} |",
          f"| Citations | {s['kit_citations']}" + "".join(f", {n} by {k}" for k, n in s["managers"].items())
          + f" | {s['typed_citations']}" + (f", {s['author_year']} as (Author, year)" if s["author_year"] else "")
          + " |", f"| Figure, table, section and chapter numbers in the text | | {s['typed_mentions']} |", "",
          f"References: {s['entries']} entries, {s['with_key']} with a bib key"
          + (f"; never cited: {', '.join(f'[{n}]' for n in s['uncited'])}" if s["uncited"] else "") + ".",
          f"Notes in the file: {s['comments']} comment(s) ({s['comments_open']} open), {s['changes']} tracked "
          "change(s)" + ("; change tracking is on" if s["tracking"] else "") + ".",
          f"Equations: {s['equations']}; floating pictures: {s['floating']}.", ""]
    if s["wrong_styles"]:
        L += ["Paragraphs in a style the template does not use for text: "
              + ", ".join(f"{n} in {k}" for k, n in s["wrong_styles"].items()) + ".", ""]
    if s["title_pages"] and s["title_pages"] != 1:
        L += [f"The title page, with its \"Approved By\" table, runs over {s['title_pages']} pages.", ""]
    L += ["## What to do, in this order", ""]
    L += [f"{n}. {t}" for n, t in enumerate(steps(s, proj), 1)]
    return "\n".join(L) + "\n"


def intake(proj, path: Path, visible: bool, out: Path | None) -> int:
    check_file(path)
    before = wl.sha256(path)
    with wl.WordSession(proj, visible=visible) as ws:
        s = survey(proj, ws, path)
    if wl.sha256(path) != before:
        raise RuntimeError(f"{path.name} changed while it was read; restore it")
    text = as_text(s, proj)
    print(text)
    dest = out or proj.paths["checks"] / f"{dt.date.today().isoformat()}-intake-{path.stem}.md"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(text, encoding="utf-8", newline="\n")
    print(f"written to {dest}")
    return 0


# --------------------------------------------------------------------------
# A chapter as a draft
# --------------------------------------------------------------------------
IMAGE_TYPES = {"image/png": ".png", "image/jpeg": ".jpg", "image/x-emf": ".emf", "image/x-wmf": ".wmf",
               "image/gif": ".gif", "image/tiff": ".tif", "image/bmp": ".bmp", "image/svg+xml": ".svg"}


def pictures(rng) -> list[tuple[str, bytes]]:
    """(extension, bytes) of the pictures in a range, as Word itself writes them out, in
    their full size. Of a drawing kept twice (SVG and its PNG), the PNG is taken."""
    root = ET.fromstring(rng.WordOpenXML)
    got = []
    for part in root:
        kind = IMAGE_TYPES.get(part.get(PKG + "contentType", ""))
        data = part.find(PKG + "binaryData")
        if kind and data is not None and data.text:
            got.append((kind, base64.b64decode(data.text)))
        elif kind == ".svg" and len(part):
            continue
    flat_ = [g for g in got if g[0] != ".svg"]
    return flat_ or got


def draft_text(line: docmap.Line, by_bm: dict, keys: dict[int, str], outline: docmap.Outline, labels: dict,
               known: set, words: dict) -> str:
    """A paragraph in the draft format: live citations as [@key], live numbers as [XREF: ...],
    typed ones too when it is certain what they mean."""
    marks: list[tuple[int, int, str]] = []
    i = 0
    while i < len(line.text):
        w = line.owner[i]
        if w < 0:
            i += 1
            continue
        j = i
        while j < len(line.text) and line.owner[j] == w:
            j += 1
        f = line.fields[w]
        shown = docmap.tidy(f.shown)
        if f.bookmark.lower() in by_bm:
            marks.append((i, j, f"[@{by_bm[f.bookmark.lower()]}]"))
        elif f.bookmark:
            cap = docmap.typed_caption(shown + " x", labels)
            chap = re.fullmatch(rf"{re.escape(outline.label)}\s+(\d+)\.?", shown)
            if cap:
                marks.append((i, j, f"[XREF: {labels[cap['kind']]} {cap['id']}]"))
            elif chap:
                marks.append((i, j, f"{outline.label} [XREF: {chap.group(1)}]"))
            elif re.fullmatch(r"\d+(\.\d+)*\.?", shown):
                marks.append((i, j, f"[XREF: {shown.rstrip('.')}]"))
        i = j
    for c in docmap.typed_citations(line):
        if all(n in keys for n in c["numbers"]):
            marks.append((c["a"], c["b"], ", ".join(f"[@{keys[n]}]" for n in c["numbers"])))
    for m in docmap.typed_mentions(line, words):
        if m["other"] or m["plural"]:
            continue
        if m["kind"] in labels and (m["kind"], m["id"]) in known:
            marks.append((m["a"], m["b"], f"[XREF: {labels[m['kind']]} {m['id']}]"))
        elif m["kind"] == "chapter":
            marks.append((m["a"], m["b"], f"{outline.label} [XREF: {m['id']}]"))
        elif m["kind"] == "section" and ("section", m["id"]) in known:
            marks.append((m["num_a"], m["num_b"], f"[XREF: {m['id'].replace('-', '.')}]"))
    out, at = "", 0
    for a, b, t in sorted(marks):
        if a < at:
            continue
        out += line.text[at:a] + t
        at = b
    out += line.text[at:]
    return " ".join("".join(c for c in out.replace("\x1e", "-").replace("\x0b", " ").replace("\x0c", " ")
                            if c not in docmap.HIDDEN and c != "\x01").split())


SMALL = {"a", "an", "the", "and", "or", "nor", "but", "of", "in", "on", "at", "to", "for", "by", "with", "from", "as",
         "into", "over", "per", "via", "vs"}


def title_case(text: str) -> str:
    """A title that Word shows in capitals, in title case. Abbreviations are lost in capitals,
    so this is a start to correct by hand; a title in mixed case is left alone."""
    if not text.isupper():
        return text
    words = text.lower().split(" ")
    return " ".join(w if k and w in SMALL else "/".join(x[:1].upper() + x[1:] for x in w.split("/"))
                    for k, w in enumerate(words))


def caption_draft(line: docmap.Line, cap: dict, *a) -> str:
    """A caption's text in the draft format, without its label and number."""
    s = draft_text(line, *a)
    k = s.find(cap["text"][:12])
    if k < 0:                                     # the label itself became [XREF: ...]
        s = re.sub(r"^\[XREF: [^\]]*\]\s*[.:-]?\s*", "", s)
        k = 0
    return s[k:].strip()


FRONT = {"ABSTRACT", "ACKNOWLEDGEMENTS", "ACKNOWLEDGMENTS", "ACKNOWLEDGEMENT", "ACKNOWLEDGMENT", "DEDICATION",
         "TABLE OF CONTENTS", "CONTENTS", "LIST OF FIGURES", "LIST OF TABLES", "LIST OF ABBREVIATIONS",
         "LIST OF SYMBOLS AND ABBREVIATIONS", "ABBREVIATIONS", "NOMENCLATURE"}
NUMBER = re.compile(r"^\s*(?:chapter\s+)?(\d+(?:\.\d+)*)", re.I)


def _headings(proj, lines, outline, st, doc) -> tuple[list[docmap.Line], bool]:
    """The chapters of a report, by the template's styles or, in a report built on another
    document, by Word's outline levels. The second value says which. In the second case each
    chapter gets the number typed in its title, or its place in the order."""
    if outline.chapters:
        return outline.chapters, True
    out = []
    for ln, p in zip(lines, doc.Paragraphs):
        lv = p.OutlineLevel
        if not (1 <= lv <= 4 and ln.shown and ln.style not in st.generated) or ln.start >= outline.limit:
            continue
        ln.level = lv
        m = NUMBER.match(ln.number or "") or NUMBER.match(ln.shown)
        ln.number = m.group(1) if m else ""
        if lv == 1 and docmap.clean_title(ln.shown) not in FRONT:
            ln.number = (ln.number or str(len(out) + 1)).split(".")[0]
            out.append(ln)
    return out, False


def export(proj, path: Path, which: str, folder: Path, visible: bool) -> int:
    """Write chapters as drafts. Read-only for the report."""
    labels, words = docmap.labels_of(proj), docmap.mention_labels(proj)
    folder.mkdir(parents=True, exist_ok=True)
    notes = []
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(path, read_only=True)
        ws.word.ScreenUpdating = False
        st = proj.styles(doc)
        fields = docmap.read_fields(doc)
        lines = docmap.read_lines(proj, doc, fields)
        outline = docmap.Outline(proj, lines, st)
        chapters, own = _headings(proj, lines, outline, st, doc)
        if not chapters:
            raise RuntimeError("no chapter title was found: give the chapter titles Word's Heading 1 style first")
        wanted = range(1, len(chapters) + 1) if which == "all" else [int(which)]
        entries = linker.survey_references(proj, doc, lines, outline, fields)[0] if outline.references else []
        keys, _ = linker._entry_keys(proj, entries) if entries else ({}, [])
        by_bm = {bibmod.bookmark_name(k).lower(): k for k in proj.bib()}
        known = {("section", ln.number.rstrip(".").replace(".", "-")) for ln in lines if ln.level and ln.number}
        numbers = [int(re.search(r"\d+", c.number).group()) for c in chapters]
        if which == "all":
            wanted = numbers
        for ln in lines:
            c = None if ln.table or ln.level else docmap.is_caption_text(ln.text, labels) or (
                docmap.typed_caption(ln.text, labels) if ln.style in st.captions else None)
            if c:
                known.add((c["kind"], c["id"]))
        for n in wanted:
            if n not in numbers:
                raise ValueError(f"no {outline.label} {n} in {path.name}: it has {', '.join(map(str, numbers))}")
            k = numbers.index(n)
            head = chapters[k]
            stop = chapters[k + 1].start if k + 1 < len(chapters) else outline.limit
            stop = min([stop] + [h.start for h in outline.heads if own and h.start > head.start and h.level
                                 and h.number and not h.number[0].isdigit() and h.number != head.number
                                 and not h.number.startswith(outline.label)])       # an appendix
            mine = [ln for ln in lines if head.start < ln.start < stop]
            sample = st.never.keys() - {st.normal}
            prose = [ln for ln in mine if ln.shown and not ln.level]
            if own and prose and 2 * sum(ln.style in sample for ln in prose) >= len(prose):
                print(f"Chapter {n}: still the template's own text; left out")
                continue
            title = linker.TYPED_HEADING.sub("", head.shown)
            text = [f"# {outline.label} {n}: {title_case(title)}", "", "<!--",
                    f"Written out of {path.name} on {dt.date.today().isoformat()} by `word.py export`, to be read and "
                    "checked.",
                    "While the chapter is in the report, Word is its master: change it there (`word.py revise`)." if own
                    else "The report it comes from is not built on the template: check this draft, then place it "
                    "(`word.py place`).", "-->", ""]
            num = [0, 0, 0]
            skip_table = -1
            pending: list = []                 # a caption that waits for its table or picture
            pics = 0
            for ln in mine:
                if ln.table:
                    t = doc.Range(ln.start, ln.end).Tables(1)
                    if t.Range.Start == skip_table:
                        continue
                    skip_table = t.Range.Start
                    text += _table(doc, t, lines, pending, by_bm, keys, outline, labels, known, words, notes, n)
                    pending = []
                    continue
                if ln.level:
                    lv = min(max(ln.level, 2), 4)
                    num[lv - 2] += 1
                    num[lv - 1:] = [0] * len(num[lv - 1:])
                    title = linker.TYPED_HEADING.sub("", ln.shown)
                    title = title_case(title)
                    text += [f"{'#' * lv} {'.'.join(map(str, [n, *[x or 1 for x in num[:lv - 1]]]))} {title}", ""]
                    continue
                here = doc.Range(ln.start, ln.end)
                got = pictures(here) if here.InlineShapes.Count else []
                cap = docmap.is_caption_text(ln.text, labels) or (
                    docmap.typed_caption(ln.text, labels) if ln.style in st.captions else None)
                if got:
                    pics += 1
                    ext, data = max(got, key=lambda g: len(g[1]))
                    name = f"ch{n}_picture{pics}{ext}"
                    (folder / name).write_bytes(data)
                    after = linker.neighbour(lines, ln.index - 1, 1)
                    c = docmap.typed_caption(after.text, labels) if after else None
                    if c and c["kind"] == "figure":
                        fid = c["id"] if "-" in c["id"] else f"{n}-{pics}"
                        words_ = caption_draft(after, c, by_bm, keys, outline, labels, known, words)
                        text += [f"[FIGURE {fid}: file={_relative(proj, folder / name)} | "
                                 f"caption={words_}]", ""]
                        pending.append(f"skip {after.index}")
                    else:
                        text += [f"<!-- picture {name}, without a caption -->", ""]
                        notes.append(f"Chapter {n}: {name} has no caption")
                    continue
                if f"skip {ln.index}" in pending:
                    pending.remove(f"skip {ln.index}")
                    continue
                if cap and cap["kind"] == "table":
                    pending = [{**cap, "text": caption_draft(ln, cap, by_bm, keys, outline, labels, known, words)}]
                    continue
                if not ln.shown:
                    continue
                if here.OMaths.Count:
                    shown = docmap.plain_letters(ln.shown).replace("--", "-")
                    text += [f"<!-- an equation is here in Word: {shown} -->", ""]
                    notes.append(f"Chapter {n}: an equation in {outline.where(ln.start)}")
                    if len(re.findall(r"[A-Za-z]{3,}", ln.shown)) < 6:
                        continue
                s = docmap.plain_letters(draft_text(ln, by_bm, keys, outline, labels, known, words))
                bullet = ln.style == st.bullet or here.ListFormat.ListType == 2 or linker.TYPED_BULLET.match(ln.text)
                if bullet:
                    text += ["- " + linker.TYPED_BULLET.sub("", s)]
                else:
                    if text[-1].startswith("- "):
                        text.append("")
                    text += [s, ""]
            dest = folder / f"ch{n}.md"
            dest.write_text("\n".join(text).rstrip() + "\n", encoding="utf-8", newline="\n")
            left = sum(len(docmap.typed_citations(ln)) for ln in mine) if not keys else 0
            print(f"Chapter {n}: {dest} ({pics} picture(s)"
                  + (f"; {left} typed citation(s) kept as numbers: no bib keys yet" if left else "") + ")")
    linker.list_some(notes, "to look at")
    return 0


def _relative(proj, path: Path) -> str:
    """A path as the draft format takes it: from the workspace's root when it is inside."""
    try:
        return path.resolve().relative_to(proj.root).as_posix()
    except (ValueError, TypeError):
        return path.resolve().as_posix()


def _table(doc, t, lines, pending, by_bm, keys, outline, labels, known, words, notes, n) -> list[str]:
    """A table in the draft format, or as a comment when its cells are merged."""
    a, b = t.Range.Start, t.Range.End
    cells: dict[tuple[int, int], str] = {}
    mine = [ln for ln in lines if a <= ln.start < b]
    starts = [ln.start for ln in mine]
    for c in t.Range.Cells:
        s, e = c.Range.Start, c.Range.End
        texts = [draft_text(ln, by_bm, keys, outline, labels, known, words) for ln, x in zip(mine, starts) if s <= x < e]
        cells[c.RowIndex, c.ColumnIndex] = " ".join(x for x in texts if x).replace("|", "/")
    rows, cols = max(r for r, _ in cells), max(c for _, c in cells)
    cap = next((x for x in reversed(pending) if isinstance(x, dict)), None)
    out = []
    even = len(cells) == rows * cols and rows > 1
    if cap and even:
        out.append(f"[TABLE {cap['id'] if '-' in cap['id'] else f'{n}-1'}: caption={cap['text']}]")
    else:
        why = "its cells are merged" if not even else "it has no caption"
        out.append(f"<!-- a table ({rows} x {cols}); {why}")
        notes.append(f"Chapter {n}: a table of {rows} x {cols} to do by hand ({why})"
                     + (f": {cap['text'][:60]}" if cap else ""))
    for r in range(1, rows + 1):
        out.append("| " + " | ".join(cells.get((r, c), "") for c in range(1, cols + 1)) + " |")
        if r == 1:
            out.append("|" + "---|" * cols)
    out.append("[/TABLE]" if cap and even else "-->")
    return out + [""]


# --------------------------------------------------------------------------
# The title page
# --------------------------------------------------------------------------
def title_fields(proj, doc) -> list[dict]:
    """The profile's title-page fields: {id, index, text, open} (`open`: still the template's)."""
    wanted = proj.profile.get("title_page.fields") or []
    if not wanted or not doc.Sections.Count:
        return []
    end = doc.Sections(1).Range.End
    shown = []
    for i, p in enumerate(doc.Paragraphs, start=1):
        if p.Range.Start >= end:
            break
        shown.append((i, wl.para_text(p).strip()))
    out = []
    table = doc.Sections(1).Range.Tables(1) if doc.Sections(1).Range.Tables.Count else None
    for f in wanted:
        hit = None
        if f.get("cell"):
            if table is not None:
                try:
                    at = table.Cell(*f["cell"]).Range.Start
                except Exception:  # noqa: BLE001 - the row was deleted
                    at = None
                hit = next(((i, t) for i, t in shown if at is not None and doc.Paragraphs(i).Range.Start == at), None)
        else:
            hit = next(((i, t) for i, t in shown if t == f["placeholder"]), None)
        out.append({"id": f["id"], "index": hit[0] if hit else None, "text": hit[1] if hit else None,
                    "open": bool(hit) and hit[1] == f["placeholder"], "ask": f.get("ask", "")})
    return out


def title_page_pages(doc) -> int:
    """How many pages the title page's section covers: the page its last table row or line
    is on (the section break's own mark sits on the next page by design)."""
    if doc.Sections.Count < 2:
        return 0
    doc.Repaginate()
    r = doc.Sections(1).Range
    at = r.Tables(r.Tables.Count).Range.End - 1 if r.Tables.Count else r.Paragraphs(r.Paragraphs.Count).Range.Start
    return doc.Range(at, at).Information(wl.wdPageOfRange)


def title_page(proj, path: Path, values: dict[str, str], visible: bool, dry: bool, own_page: bool = False) -> int:
    """Type over the title page's placeholders; list what is still open."""
    cfg = proj.config
    known = {f["id"] for f in proj.profile.get("title_page.fields") or []}
    if not known:
        raise ValueError(f"the profile {proj.profile.id} describes no title page")
    unknown = set(values) - known
    if unknown:
        raise ValueError(f"no field {', '.join(sorted(unknown))}; the title page has {', '.join(sorted(known))}")
    auto = {"title": cfg.get("title"), "supervisor": cfg.get("supervisor")}
    want = {**{k: str(v) for k, v in auto.items() if v and k in known}, **values}
    guide = proj.profile.get("title_page.guidance", "")
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(path, read_only=dry)
        fields = title_fields(proj, doc)
        todo = [f for f in fields if f["open"] and f["id"] in want]
        for f in fields:
            if f["open"] and f["id"] in want:
                print(f"  {f['id']}: {want[f['id']]!r}" + (" (would be typed)" if dry else ""))
            elif f["open"]:
                print(f"  {f['id']}: still the template's text {f['text']!r}" + (f". {f['ask']}" if f["ask"] else ""))
            elif f["id"] in values:
                print(f"  {f['id']}: filled already" + (f" ({f['text']!r})" if f["text"] else "")
                      + "; change it with word.py revise")
        if dry or not (todo or own_page):
            return 0
        linker.refuse_open_changes(doc)
        for f in todo:
            wl.replace_paragraph_text(doc, f["index"], want[f["id"]], expect_old=f["text"])
        if guide and not any(f["open"] and f["id"] == "title" and f not in todo for f in fields):
            for i in reversed(wl.find_paragraphs(doc, guide, "startswith")):
                if doc.Paragraphs(i).Range.Start < doc.Sections(1).Range.End:
                    doc.Paragraphs(i).Range.Delete()
                    print("  the template's advice under the title was deleted")
        if own_page and doc.Sections(1).Range.Tables.Count:
            doc.Sections(1).Range.Tables(1).Range.Paragraphs(1).PageBreakBefore = True
            print("  the \"Approved By\" table starts on a page of its own")
        pages = title_page_pages(doc)
        ws.close(doc, save=True)
    print(f"{len(todo)} field(s) filled; the title page covers {pages} page(s)"
          + ("" if pages <= 1 or own_page else ": the \"Approved By\" table runs onto the next page. Shorten the title, or ask "
             "the supervisor whether the table may start on a page of its own (--approval-own-page)"))
    return 0
