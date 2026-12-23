"""Turn what students typed by hand into what Word can keep up to date.

A report written without the kit usually has its citations, its figure and table
numbers and its "see Section 3.2" typed as text, its paragraphs in the wrong style and
its reference list written by hand. The commands here change only that, through Word:

  word.py references   list the report's reference entries in sources/report-references.yaml,
                       with how often each is cited; `lit.py match` then finds each one's
                       record and bib key
  word.py tidy         give the students' own paragraphs the template's styles: Body instead
                       of Normal, bullets, figures, table cells; take off fonts, sizes, colours
                       and alignment set by hand, keeping bold, italic, superscript, subscript
  word.py link         typed captions become captions Word numbers (the template's own fields),
                       typed citations become cross-references to the reference list, which is
                       then written from the .bib, and typed figure, table, section and chapter
                       numbers become cross-references

`tidy` and `link` print what they will do with --dry-run, and each leaves alone what it is
not sure of and lists it. After `link`, every paragraph must read as it did before, apart
from the numbers; if one does not, nothing is saved.
"""
from __future__ import annotations

import datetime as dt
import json
import re
from collections import Counter
from contextlib import contextmanager
from pathlib import Path

import yaml

import audit
import bib as bibmod
import docmap
import refs
import wordlib as wl

LINES_LISTED = 60


# --------------------------------------------------------------------------
# Working safely in Word
# --------------------------------------------------------------------------
@contextmanager
def careful(doc, app):
    """While our changes run: no Smart Cut and Paste (it deletes spaces next to what is
    deleted), no change tracking and no redrawing; all are put back as they were."""
    opts = app.Options
    app.ScreenUpdating = False
    smart, track = opts.SmartCutPaste, doc.TrackRevisions
    opts.SmartCutPaste = False
    doc.TrackRevisions = False
    try:
        yield
    finally:
        opts.SmartCutPaste = smart
        doc.TrackRevisions = track
        app.ScreenUpdating = True


def refuse_open_changes(doc) -> None:
    n = doc.Revisions.Count
    if n:
        raise RuntimeError(f"the report has {n} tracked change(s): the text holds both the old and the new wording. "
                           "Go through them with the students (word.py comments), then accept or reject them "
                           "(word.py settle), and run this again")


def list_some(items: list[str], head: str) -> None:
    if items:
        print(f"{head} ({len(items)}):")
        for s in items[:LINES_LISTED]:
            print(f"  {s}")
        if len(items) > LINES_LISTED:
            print(f"  ... and {len(items) - LINES_LISTED} more")


# --------------------------------------------------------------------------
# The students' own paragraphs, and formatting set by hand
# --------------------------------------------------------------------------
def own_paragraphs(proj, ws, doc) -> tuple[list[dict], int]:
    """The document's paragraphs as the audit sees them (kind: template, edited, ours,
    generated), and how many of the template's own paragraphs are gone."""
    tpl = ws.open(wl.make_test_copy(proj, "_linker_reference_template"), read_only=True)
    try:
        orig = audit.collect_paragraphs(tpl)
        cur = audit.collect_paragraphs(doc)
        removed = audit.classify(orig, cur, proj.styles(doc).generated)
        for p in cur:
            p.pop("orig", None)
    finally:
        ws.close(tpl)
    return cur, len(removed)


def emphasis(doc, a: int, b: int) -> list[tuple[str, int, int]]:
    """Bold, italic, superscript and subscript stretches between two positions."""
    out = []
    font = doc.Range(a, b).Font
    for prop in ("Bold", "Italic", "Superscript", "Subscript"):
        v = getattr(font, prop)
        if v == 0:
            continue
        if v != wl.wdUndefined:
            out.append((prop, a, b))
            continue
        r = doc.Range(a, b)
        f = r.Find
        f.ClearFormatting()
        setattr(f.Font, prop, True)
        f.Text, f.Format, f.Forward, f.Wrap = "", True, True, 0
        while f.Execute() and r.Start < b and r.End > r.Start:
            out.append((prop, r.Start, min(r.End, b)))
            if r.End >= b:
                break
            r.Collapse(wl.wdCollapseEnd)
    return out


def reset_formatting(doc, i: int, style: str | None = None, whole: bool = True) -> None:
    """Give paragraph `i` a style and take off the paragraph and font formatting set by
    hand. Emphasis inside the text stays; emphasis over the whole paragraph stays too,
    unless `whole` is False (captions, headings and cells have their look from the style)."""
    p = doc.Paragraphs(i)
    r = wl.content_range(p)
    a, b = r.Start, r.End
    keep = emphasis(doc, a, b) if b > a else []
    if style:
        if p.Range.ListFormat.ListType and style not in (p.Style.NameLocal, wl.style_name(p)):
            p.Range.ListFormat.RemoveNumbers()
        p.Style = style
    p.Reset()
    p.Range.Font.Reset()
    if b > a:
        doc.Range(a, b).HighlightColorIndex = wl.wdNoHighlight
    own = doc.Paragraphs(i).Style.Font
    for prop, s, e in keep:
        if (s, e) == (a, b) and (not whole or getattr(own, prop)):
            continue
        setattr(doc.Range(s, e).Font, prop, True)


TYPED_HEADING = re.compile(r"^\s*(?:chapter\s+)?\d+(?:\.\d+)*[.:)]?\s+(?=\S)", re.I)
TYPED_BULLET = re.compile(r"^\s*[\u2022\u25cf\u25aa\u00b7*\u2013-]\s+(?=\S)")


def neighbour(lines: list[docmap.Line], k: int, step: int) -> docmap.Line | None:
    """The nearest line before (step -1) or after (1) line k that is not an empty paragraph."""
    k += step
    while 0 <= k < len(lines) and not lines[k].shown and not lines[k].table:
        k += step
    return lines[k] if 0 <= k < len(lines) else None


def picture_line(line: docmap.Line | None) -> bool:
    """A paragraph that holds a picture and no words (Word shows a picture as '/')."""
    return line is not None and not line.table and line.shown.replace(" ", "") in ("/", "//", "\x01")


def caption_gaps(proj, lines: list[docmap.Line], outline: docmap.Outline, st) -> list[int]:
    """Empty paragraphs between a caption and its table or picture."""
    labels = docmap.labels_of(proj)
    out = []
    for k, ln in enumerate(lines):
        if not outline.first <= ln.start < outline.limit or ln.table or not ln.shown:
            continue
        c = docmap.is_caption_text(ln.text, labels)
        if not c:
            continue
        for step in (1, -1):
            other = neighbour(lines, k, step)
            if other is None or not (other.table if c["kind"] == "table" else picture_line(other)):
                continue
            j = other.index - 1
            between = range(min(k, j) + 1, max(k, j))
            if len(between) and all("\x0c" not in lines[i].text for i in between):
                out += [lines[i].index for i in between]
            break
    return sorted(set(out))


def tidy_plan(proj, doc, paras: list[dict], lines: list[docmap.Line], outline: docmap.Outline) -> list[dict]:
    """What `tidy` will do: {i, do, style, text}, in document order. `do` is 'style' (a new
    style), 'format' (same style, hand formatting off), 'number' (a typed heading number
    off) or 'look' (listed for the students, not changed)."""
    st = proj.styles(doc)
    labels = docmap.labels_of(proj)
    plan = []
    values: dict = {}
    rows: dict[int, int] = {}
    plain = {st.normal, "List Paragraph", "Body Text", "No Spacing", "Normal (Web)", *st.never}
    last = max((h.start for h in outline.heads), default=0)
    for k, (p, ln) in enumerate(zip(paras, lines)):
        if p["kind"] not in ("edited", "ours") or p["empty"] or ln.start < outline.first:
            continue
        if ln is outline.references and not outline.own_references:
            plan.append({"i": ln.index, "text": ln.shown[:70], "style": st.unnumbered_title, "do": "style",
                         "was": ln.style})
            continue
        if outline.references is not None and outline.limit <= ln.start and ln.start <= last + 1:
            continue
        if outline.references is not None and ln.start > outline.limit:
            continue                                   # the reference list belongs to `link`
        item = {"i": ln.index, "text": ln.shown[:70], "style": None}
        r = p["p"].Range
        has_picture = r.InlineShapes.Count > 0
        caption = docmap.is_caption_text(ln.text, labels) if not ln.table else None
        numbered = r.ListFormat.ListType
        if not ln.table and (ln.level or ln.style == st.unnumbered_title):
            if ln.level and TYPED_HEADING.match(ln.text) and ln.number:
                plan.append({**item, "do": "number"})
        elif ln.table:
            t = r.Tables(1)
            start = t.Range.Start
            if start not in rows:
                before = neighbour(lines, k, -1)
                after = next((x for x in lines[k:] if not x.table and x.shown), None)
                rows[start] = int(any(x is not None and (x.style in st.captions
                                                         or docmap.is_caption_text(x.text, labels))
                                      for x in (before, after)))
            if not rows[start]:                        # a layout table (an equation and its number)
                continue
            want = st.table_header if r.Cells(1).RowIndex == 1 else st.table_cell
            if ln.style != want:
                item["style"] = want
        elif caption and ln.style not in st.captions:
            continue                                   # `link` turns it into a caption
        elif has_picture and len(ln.shown.strip("/ ").split()) <= 3:
            if ln.style != st.figure:
                item["style"] = st.figure
        elif ln.style in plain or ln.style not in st.allowed:
            bullet = numbered == 2 or bool(TYPED_BULLET.match(ln.text))
            if numbered in (3, 4) and not bullet:
                plan.append({**item, "do": "look", "why": "a numbered list; the template has no style for one: "
                                                          "make it bullets, or keep it as sentences"})
                continue
            item["style"] = st.bullet if bullet else st.body
        if item["style"]:
            plan.append({**item, "do": "style", "was": ln.style})
        else:
            diffs = audit.para_direct_formatting(p["p"], values)
            hard = {k_ for k_ in diffs if k_.split(".")[1] not in audit.EMPHASIS}
            if ln.style in st.captions | {st.table_header, st.table_cell}:
                hard.discard("para.KeepWithNext")
            if hard and not (ln.table and proj.report.get("table_design")):
                plan.append({**item, "do": "format", "why": ", ".join(sorted(x.split(".")[1] for x in hard))})
        if not ln.table and not ln.level and not caption and not has_picture and len(ln.shown.split()) <= 12:
            bold = wl.content_range(p["p"]).Font.Bold
            if bold == -1 and not ln.shown.endswith((".", ":", ";")):
                plan.append({**item, "do": "look", "why": "all bold and short: a heading typed as text? Give it a "
                                                          "heading style (word.py revise, `style: ..., as: heading 2`)"})
    return plan


def remove_idle_styles(proj, ws, doc) -> list[str]:
    """Delete the styles the template does not have and nothing uses. Word's own stay: they
    cannot be deleted, and Word adds them by itself."""
    tpl = ws.open(wl.make_test_copy(proj, "_linker_styles_template"), read_only=True)
    names = {s.NameLocal for s in tpl.Styles}
    ws.close(tpl)
    gone = []
    for name in audit.added_styles(doc, names)[1]:
        s = doc.Styles(name)
        if not s.BuiltIn:
            s.Delete()
            gone.append(name)
    return gone


def tidy(proj, path: Path, visible: bool, dry: bool) -> int:
    session = wl.WordSession(proj, visible=visible)
    with session as ws:
        doc = ws.open(path, read_only=dry)
        refuse_open_changes(doc)
        st = proj.styles(doc)
        paras, _ = own_paragraphs(proj, ws, doc)
        lines = docmap.read_lines(proj, doc)
        outline = docmap.Outline(proj, lines, st)
        plan = tidy_plan(proj, doc, paras, lines, outline)
        before = [docmap.tidy(p["text"]) for p in paras]
        todo = [x for x in plan if x["do"] != "look"]
        gaps = caption_gaps(proj, lines, outline, st)
        if gaps:
            print(f"  {len(gaps):4} empty paragraph(s) between a caption and its table or picture go: para "
                  + ", ".join(map(str, gaps)))
        counts = Counter(f"{x['was']} -> {x['style']}" for x in todo if x["do"] == "style")
        for k, n in counts.most_common():
            print(f"  {n:4} paragraph(s): {k}")
        n_fmt = sum(x["do"] == "format" for x in todo)
        if n_fmt:
            print(f"  {n_fmt:4} paragraph(s): formatting set by hand comes off")
            for x in [x for x in todo if x["do"] == "format"][:LINES_LISTED]:
                print(f"         para {x['i']}: {x['why']} | {x['text'][:60]}")
        list_some([f"para {x['i']}: {x['text']}" for x in todo if x["do"] == "number"],
                  "headings with a typed number that Word already adds")
        list_some([f"para {x['i']} {x['text'][:50]!r}: {x['why']}" for x in plan if x["do"] == "look"],
                  "left for the students")
        if dry:
            print(f"dry run: {len(todo)} paragraph(s) would change; nothing was changed")
            return 0
        idle = remove_idle_styles(proj, ws, doc) if not (todo or gaps) else []
        if not (todo or gaps or idle):
            print("nothing to tidy")
            return 0
        with careful(doc, ws.word):
            numbers = {}
            small = st.captions | {st.table_header, st.table_cell, st.figure}
            for x in todo:
                ln = lines[x["i"] - 1]
                if x["do"] == "number":
                    numbers[x["i"]] = TYPED_HEADING.match(ln.text).end()
                    continue
                target = x["style"] or ln.style
                reset_formatting(doc, x["i"], x["style"], whole=target not in small and not ln.level)
            for i in sorted(numbers, reverse=True):     # last first: a deletion moves what follows
                ln = lines[i - 1]
                doc.Range(ln.pos[0], ln.pos[numbers[i]]).Delete()
            for x in sorted((x for x in todo if x["style"] == st.bullet), key=lambda x: -x["i"]):
                ln = lines[x["i"] - 1]
                m = TYPED_BULLET.match(ln.text)         # the bullet typed as a character
                if m:
                    p = doc.Paragraphs(x["i"]).Range.Start
                    doc.Range(p, p + (ln.pos[m.end()] - ln.pos[0])).Delete()
            for i in reversed(gaps):
                doc.Paragraphs(i).Range.Delete()
        idle = idle or remove_idle_styles(proj, ws, doc)
        list_some(idle, "styles that came with pasted text, used nowhere any more: removed")
        after = [docmap.tidy(wl.para_text(p)) for p in doc.Paragraphs]
        kept = [(i, x) for i, x in enumerate(before, 1) if i not in gaps]
        if len(after) != len(kept):
            raise RuntimeError(f"{len(kept)} paragraphs became {len(after)}; not saving")
        changed = {x["i"] for x in todo if x["do"] == "number" or x["style"] == st.bullet}
        for (i, x), y in zip(kept, after):
            if x != y and i not in changed:
                raise RuntimeError(f"the text of paragraph {i} changed ({x[:50]!r} -> {y[:50]!r}); not saving")
        ws.close(doc, save=True)
        print(f"{len(todo)} paragraph(s) changed; the text itself is as it was")
    return 0


# --------------------------------------------------------------------------
# The reference list, as the report has it
# --------------------------------------------------------------------------
LIST_HEAD = """# The reference list of the report, as the students wrote it, for `lit.py match`.
# key: the source's key in sources/references.bib. `lit.py match` finds each entry's
# registered record and says how sure it is; `lit.py match --add` adds the sure ones to
# the bib. For the others: add the source (lit.py add, or a bib entry by hand for a web
# page, a standard or a book without a DOI) and write its key here.
"""


def manager_items(fields: list[docmap.Field]) -> list[dict]:
    """The sources a manager's citation fields carry with them (title, DOI)."""
    out, seen = [], set()
    for f in fields:
        if not f.manager or "{" not in f.code:
            continue
        try:
            data = json.JSONDecoder().raw_decode(f.code[f.code.index("{"):])[0]
        except ValueError:
            continue
        for it in data.get("citationItems") or []:
            d = it.get("itemData") or {}
            t = str(d.get("title") or "")
            if t and t.lower() not in seen:
                seen.add(t.lower())
                out.append({"title": t, "doi": str(d.get("DOI") or "")})
    return out


def _same(a: str, b: str) -> bool:
    def n(s):
        return re.sub(r"[^a-z0-9]", "", (s or "").lower())
    return bool(n(a)) and n(a) == n(b)


def load_list(path: Path) -> dict:
    if not path.exists():
        return {"entries": []}
    data = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
    data.setdefault("entries", [])
    return data


def save_list(path: Path, data: dict) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(LIST_HEAD + yaml.safe_dump(data, allow_unicode=True, sort_keys=False, width=110),
                    encoding="utf-8", newline="\n")


def survey_references(proj, doc, lines=None, outline=None, fields=None) -> tuple[list[dict], list[dict], list[dict]]:
    """(entries, typed citations, manager items) of an open report. Each entry says how
    often it is cited by a typed number and, for the kit's own entries, its key."""
    st = proj.styles(doc)
    fields = docmap.read_fields(doc) if fields is None else fields
    lines = docmap.read_lines(proj, doc, fields) if lines is None else lines
    outline = docmap.Outline(proj, lines, st) if outline is None else outline
    entries = docmap.read_references(proj, doc, lines, outline)
    by_bm = {bibmod.bookmark_name(k).lower(): k for k in proj.bib()}
    for e in entries:
        marks = [b.Name.lower() for b in doc.Paragraphs(e["index"]).Range.Bookmarks]
        e["key"] = next((by_bm[m] for m in marks if m in by_bm), None)
    cites = []
    for ln in lines:
        if ln.start >= outline.limit or ln.level or ln.style in st.generated:
            continue
        for c in docmap.typed_citations(ln):
            cites.append({**c, "line": ln})
    count = Counter(n for c in cites for n in c["numbers"])
    live = Counter(f.bookmark.lower() for f in fields if f.bookmark)
    for e in entries:
        e["cited"] = count[e["n"]] + (live[bibmod.bookmark_name(e["key"]).lower()] if e["key"] else 0)
    items = manager_items(fields)
    for e in entries:
        if not e["doi"]:
            e["doi"] = next((x["doi"] for x in items if x["doi"] and _same(x["title"], e["title"])), "")
    return entries, cites, items


def template_texts(proj, ws) -> set[str]:
    """Every paragraph of the template, as shown: what the students have not written yet."""
    tpl = ws.open(wl.make_test_copy(proj, "_linker_texts_template"), read_only=True)
    try:
        out = {docmap.tidy(t) for t in re.split(r"[\r\x07]", tpl.Content.Text)}
        return (out | {ln.shown for _, ln in docmap.side_lines(tpl)}) - {""}
    finally:
        ws.close(tpl)


def typed_aside(proj, doc, samples: set[str]) -> list[dict]:
    """Citations and numbers typed in footnotes, endnotes and text boxes. `link` works on the
    main text only, and renumbering it can make these wrong, so they are always listed."""
    words = docmap.mention_labels(proj)
    out = []
    for where, ln in docmap.side_lines(doc):
        if ln.shown in samples:
            continue
        cites = docmap.typed_citations(ln)
        found = [c["text"] for c in cites] + [m["text"] for m in docmap.typed_mentions(ln, words) if not m["other"]]
        if found:
            out.append({"text": f"{', '.join(found)} in {where}: {ln.shown[:80]!r}", "where": where,
                        "numbers": [n for c in cites for n in c["numbers"]]})
    return out


def references(proj, path: Path, visible: bool) -> int:
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(path, read_only=True)
        entries, cites, _ = survey_references(proj, doc)
    dest = proj.paths["report_references"]
    old = load_list(dest)["entries"]
    out = []
    for e in entries:
        was = next((x for x in old if (e["doi"] and x.get("doi") == e["doi"]) or _same(x.get("text"), e["text"])), {})
        out.append({"n": e["n"], "key": e["key"] or was.get("key"), "cited": e["cited"], "title": e["title"],
                    "author": e["author"], "year": e["year"], "doi": e["doi"], "arxiv": e["arxiv"], "url": e["url"],
                    "text": e["text"], **({"found": was["found"]} if was.get("found") else {})})
    save_list(dest, {"report": path.name, "read": dt.date.today().isoformat(), "entries": out})
    known = {e["n"] for e in entries}
    lost = sorted({n for c in cites for n in c["numbers"]} - known)
    print(f"{len(out)} reference entries, {len(cites)} typed citation(s) -> {dest}")
    print(f"  with a bib key: {sum(1 for e in out if e['key'])}; without: {sum(1 for e in out if not e['key'])}")
    list_some([f"[{e['n']}] {e['text'][:90]}" for e in out if not e["cited"]], "never cited in the text")
    twice = Counter(re.sub(r"[^a-z0-9]", "", (e["title"] or "").lower()) for e in out if e["title"])
    list_some([f"[{e['n']}] {e['text'][:90]}" for e in out
               if e["title"] and twice[re.sub(r"[^a-z0-9]", "", e["title"].lower())] > 1], "listed twice")
    if lost:
        print(f"cited, but not in the list: {', '.join(f'[{n}]' for n in lost)}")
    print("next: lit.py match")
    return 0


# --------------------------------------------------------------------------
# Making it live
# --------------------------------------------------------------------------
def unlink_managers(doc) -> tuple[int, int]:
    """Turn a reference manager's citations and list into plain text (their numbers stay
    as they show now). Returns (citations, lists)."""
    n_c = n_l = 0
    for cc in list(doc.ContentControls):
        tag = f"{cc.Tag} {cc.Title}"
        if "MENDELEY_CITATION" in tag:
            cc.LockContentControl = False
            cc.Delete(False)
            n_c += 1
        elif "MENDELEY_BIBLIOGRAPHY" in tag:
            cc.LockContentControl = False
            cc.Delete(False)
            n_l += 1
    for f in reversed(docmap.read_fields(doc)):
        if f.manager or docmap.MANAGER_LISTS.search(f.code):
            hit = next((x for x in doc.Range(f.start, f.end).Fields if x.Code.Start - 1 == f.start), None)
            if hit is None:
                continue
            hit.Unlink()
            if f.manager:
                n_c += 1
            else:
                n_l += 1
    return n_c, n_l


NUM = r"(?:\d+(?:\s?[.-]\s?\d+)*|[A-Z][.-]\d+)"


def masked(proj, text: str) -> str:
    """A paragraph's text without what `link` may change: citation numbers, figure, table,
    section and chapter numbers, and the space before a citation."""
    t = docmap.tidy(text)
    t = re.sub(rf"\s*{docmap.CLUSTER.pattern}", " [#]", t)
    words = [re.escape(w) for w in docmap.mention_labels(proj).values()]
    fig = re.escape(docmap.labels_of(proj)["figure"])
    t = re.sub(rf"\b(?:{fig}s?|Figs?\.)\s*{NUM}", "@figure", t, flags=re.I)
    return re.sub(rf"\b({'|'.join(words)})\s*{NUM}", lambda m: "@" + m.group(1).lower(), t, flags=re.I)


def convert_caption(proj, parts, doc, line: docmap.Line, cap: dict) -> None:
    """Make a typed caption one that Word numbers: the typed 'Figure 3.1:' goes, the
    template's own label and number fields come in, the caption's text stays."""
    st = proj.styles(doc)
    kind = cap["kind"]
    style = st.figure_caption if kind == "figure" else st.table_caption
    hits = line.find(cap["text"])
    if not hits:
        raise RuntimeError(f"paragraph {line.index}: cannot find where the caption's text starts")
    first = hits[-1][0]
    doc.Range(line.pos[0], line.pos[first]).Delete()
    reset_formatting(doc, line.index, style, whole=False)
    src = parts._caption(style, proj.profile.need(f"captions.{kind}.sample"))
    last = src.Range.Fields(src.Range.Fields.Count)
    head = parts.doc.Range(src.Range.Start, last.Result.End + 3)      # the fields, then ". "
    if not (head.Text or "").endswith(". "):
        raise RuntimeError(f"the template's sample caption does not end its number with '. ': {head.Text!r}")
    at = doc.Paragraphs(line.index).Range.Start
    doc.Range(at, at).FormattedText = head.FormattedText
    p = doc.Paragraphs(line.index)
    r = wl.content_range(p)
    if kind == "figure" and proj.profile.get("captions.figure.final_period", True) \
            and not (r.Text or "").rstrip().endswith((".", "?", "!")):
        r.InsertAfter(".")
    if kind == "table" and not proj.profile.get("captions.table.final_period", False) \
            and (r.Text or "").endswith("."):
        doc.Range(r.End - 1, r.End).Delete()
    if kind == "table" and proj.report.get("keep_tables_whole", True):
        doc.Paragraphs(line.index).KeepWithNext = True
    p.Range.HighlightColorIndex = wl.wdNoHighlight
    p.Range.Fields.Update()


def plan_links(proj, doc, lines, outline, numbers: dict | None, keys: dict[int, str],
               samples: set[str]) -> tuple[list, list, list, list]:
    """(captions to convert, replacements, unsure, stuck). `numbers` maps (kind, typed id) to the
    caption's number once the captions are live; None before that, for a dry run.
    `samples`: the template's own paragraphs, which stay as they are. `stuck`: citations that
    cannot become live; once the list is numbered anew they would name another source."""
    st = proj.styles(doc)
    labels, words = docmap.labels_of(proj), docmap.mention_labels(proj)
    captions, swaps, unsure, stuck = [], [], [], []
    ids: Counter = Counter()
    for ln in lines:
        if not outline.first <= ln.start < outline.limit or ln.shown in samples:
            continue
        if ln.level or not ln.exact:           # after some objects positions are not certain: touch nothing
            why = ("a heading holds no citation; move it into the text" if ln.level else
                   "Word counts something in this paragraph differently; replace it by hand in Word")
            stuck += [{"where": f"para {ln.index} {c['text']!r} in {ln.shown[:60]!r}", "why": why}
                      for c in docmap.typed_citations(ln) if any(n in keys for n in c["numbers"])]
        if not ln.exact:
            if docmap.typed_mentions(ln, words) or docmap.is_caption_text(ln.text, labels):
                unsure.append(f"para {ln.index} {ln.shown[:60]!r}: it holds something Word counts differently; "
                              "put its numbers in by hand (References > Cross-reference)")
            continue
        near = [x for x in (neighbour(lines, ln.index - 1, -1), neighbour(lines, ln.index - 1, 1)) if x]
        c = None if ln.table or ln.level or ln.style in st.generated else docmap.is_caption_text(ln.text, labels)
        if c and not any(re.search(r"\bSEQ\b", f.code) for f in ln.fields):
            by_picture = c["kind"] == "figure" and any(picture_line(x) or x.style == st.figure for x in near)
            by_table = c["kind"] == "table" and any(x.table for x in near)
            if by_picture or by_table or ln.style in st.captions:
                captions.append({**c, "line": ln})
                ids[c["kind"], c["id"]] += 1
                continue
            unsure.append(f"para {ln.index} {ln.shown[:60]!r}: reads as a caption, but no "
                          f"{'picture' if c['kind'] == 'figure' else 'table'} is next to it")
    known = dict(numbers or {})
    if numbers is None:
        known = {k: k[1] for k in ids}
        for ln in lines:                                   # captions Word numbers already
            if ln.style in st.captions and any(re.search(r"\bSEQ\b", f.code) for f in ln.fields):
                c = docmap.typed_caption(ln.text, labels)
                if c:
                    known.setdefault((c["kind"], c["id"]), c["id"])
    head = {h.number.rstrip(".").replace(".", "-"): h for h in outline.heads if h.number}
    converting = {c["line"].index for c in captions}
    for ln in lines:
        if ln.start >= outline.limit or ln.level or ln.style in st.generated or ln.shown in samples or not ln.exact or (
                ln.style == st.unnumbered_title and not ln.table):
            continue
        if outline.first and ln.start < outline.first and ln.style not in (st.body, st.normal):
            continue
        for m in docmap.typed_mentions(ln, words):
            if ln.index in converting and m["a"] == 0:
                continue
            if m["other"]:
                continue
            where = f"para {ln.index} {m['text']!r} in {ln.shown[max(0, m['a'] - 30):m['b'] + 30]!r}"
            if m["plural"]:
                unsure.append(f"{where}: a list or range of numbers; name each one ('Figure 3.1 and Figure 3.2')")
                continue
            if m["kind"] in labels:
                if ids[m["kind"], m["id"]] > 1:
                    unsure.append(f"{where}: two captions have this number")
                    continue
                new = known.get((m["kind"], m["id"]))
                if not new:
                    unsure.append(f"{where}: no {m['kind']} has this number")
                    continue
                swaps.append({"line": ln, "a": m["a"], "b": m["b"], "xref": f"{m['kind']}:{new}", "text": m["text"]})
            elif m["kind"] == "chapter":
                if f"{outline.label} {m['id']}" not in {h.number.rstrip(".") for h in outline.chapters}:
                    unsure.append(f"{where}: no such chapter")
                    continue
                swaps.append({"line": ln, "a": m["a"], "b": m["b"], "xref": f"chapter:{m['id']}", "text": m["text"]})
            else:
                if m["id"] not in head:
                    unsure.append(f"{where}: no section has this number now")
                    continue
                swaps.append({"line": ln, "a": m["num_a"], "b": m["num_b"],
                              "xref": f"section:{m['id'].replace('-', '.')}", "text": m["text"]})
        if not keys:
            continue
        for c in docmap.typed_citations(ln):
            where = f"para {ln.index} {c['text']!r} in {ln.shown[max(0, c['a'] - 30):c['b'] + 30]!r}"
            missing = [n for n in c["numbers"] if n not in keys]
            if missing:
                why = f"{', '.join(f'[{n}]' for n in missing)} is not in the reference list"
                if len(missing) == len(c["numbers"]):
                    unsure.append(f"{where}: {why} (not a citation?)")
                else:
                    stuck.append({"where": where, "why": why})
                continue
            swaps.append({"line": ln, "a": c["a"], "b": c["b"], "keys": [keys[n] for n in c["numbers"]],
                          "text": c["text"]})
    swaps.sort(key=lambda s: s["line"].pos[s["a"]])
    return captions, swaps, unsure, stuck


def _entry_keys(proj, entries: list[dict]) -> tuple[dict[int, str], list[dict]]:
    """{entry number: bib key} from sources/report-references.yaml, and the entries without one."""
    saved = load_list(proj.paths["report_references"])["entries"]
    keys, missing = {}, []
    for e in entries:
        k = e["key"] or next((x.get("key") for x in saved if x.get("key")
                              and ((e["doi"] and x.get("doi") == e["doi"]) or _same(x.get("text"), e["text"]))), None)
        if k and k in proj.bib():
            keys[e["n"]] = k
        else:
            missing.append({**e, "bad_key": k})
    return keys, missing


def _prepare_list(proj, doc, lines, outline) -> None:
    """Make the hand-written list one that refs.sync_references() can rebuild: its
    paragraphs in the reference style, right after the title, no table and no gap."""
    st = proj.styles(doc)
    title = outline.references
    block = []
    for ln in lines:
        if ln.start <= title.start:
            continue
        if (ln.level or ln.style == st.unnumbered_title) and ln.shown:
            break
        block.append(ln)
    if not block:
        doc.Paragraphs(title.index).Range.InsertParagraphAfter()
        doc.Paragraphs(title.index + 1).Style = st.reference
        return
    lo, hi = block[0].start, block[-1].end
    for t in reversed([t for t in doc.Tables if lo <= t.Range.Start < hi]):
        t.Delete()
    i = title.index + 1
    if i > doc.Paragraphs.Count or wl.style_name(doc.Paragraphs(i)) == st.unnumbered_title:
        doc.Paragraphs(title.index).Range.InsertParagraphAfter()
    left = sum(1 for ln in block if not ln.table)
    for k in range(left, 0, -1):
        p = doc.Paragraphs(title.index + k)
        text = wl.para_text(p)
        if not text.strip("\x0c ") and k > 1:
            if "\x0c" not in text and p.Range.End < doc.Content.End:
                p.Range.Delete()
            continue
        if "\x0c" not in text:
            p.Range.ListFormat.RemoveNumbers()
            p.Style = st.reference
            p.Reset()


def link(proj, path: Path, visible: bool, dry: bool, unlink: bool, skip: set[str], only: set[str]) -> int:
    """See the module's docstring. `only`: captions, citations, numbers (all by default)."""
    import place_draft
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(path, read_only=dry)
        refuse_open_changes(doc)
        samples = template_texts(proj, ws)
        st = proj.styles(doc)
        with careful(doc, ws.word):
            fields = docmap.read_fields(doc)
            names = Counter(f.manager for f in fields if f.manager)
            n_mend = sum(1 for cc in doc.ContentControls if "MENDELEY_CITATION" in (cc.Tag or ""))
            if n_mend:
                names["Mendeley"] += n_mend
            if names:
                made = ", ".join(f"{n} by {k}" for k, n in names.items())
                if not unlink:
                    print(f"citations made by a reference manager: {made}. They stay as they are: keep using that "
                          "program for them, or run this again with --unlink-manager to hand them to the kit")
                    only = only - {"citations"}
                elif dry:
                    print(f"citations made by a reference manager: {made}; they would become plain text first, "
                          "then the kit's citations (run without --dry-run on a test copy to see them)")
                else:
                    n_c, n_l = unlink_managers(doc)
                    print(f"turned into plain text: {n_c} citation(s) and {n_l} list(s) of a reference manager")
                    fields = docmap.read_fields(doc)
            lines = docmap.read_lines(proj, doc, fields)
            outline = docmap.Outline(proj, lines, st)
            if not outline.chapters:
                raise RuntimeError("no chapter title numbered by Word was found: give the chapter titles the "
                                   f"{st.headings[0]!r} style first")
            entries, cites, _ = survey_references(proj, doc, lines, outline, fields)
            if names and not unlink and cites:
                print(f"{len(cites)} citation(s) typed by hand stay typed as well, because a report has one reference "
                      "list and that program makes it: the students add these sources there too, or hand all "
                      "citations to the kit")
            keys, missing = _entry_keys(proj, entries) if "citations" in only else ({}, [])
            typed = {n for c in cites for n in c["numbers"]}
            needed = [e for e in missing if e["n"] in typed]
            if "citations" in only and needed:
                list_some([f"[{e['n']}] {e['text'][:80]}" + (f"  (key {e['bad_key']!r} is not in the bib)"
                                                            if e["bad_key"] else "") for e in needed],
                          "citations stay typed: these cited entries have no bib key yet")
                print("  run `word.py references`, then `lit.py match`, or write the key in "
                      f"{proj.paths['report_references'].name}")
                keys = {}
            captions, swaps, unsure, stuck = plan_links(proj, doc, lines, outline, None, keys, samples)
            if "captions" not in only:
                captions = []
            if "numbers" not in only:
                swaps = [s for s in swaps if "keys" in s]
            for n, s in enumerate(swaps, 1):
                s["id"] = f"{'c' if 'keys' in s else 'x'}{n}"
            dropped = [e for e in entries if keys and e["n"] not in typed and not e["cited"]]
            list_some([f"para {c['line'].index} ({c['line'].style}): {c['line'].shown[:80]}" for c in captions],
                      "typed captions that Word will number")
            list_some([f"{s['id']}  para {s['line'].index} {s['text']!r} -> "
                       + (", ".join(s["keys"]) if "keys" in s else s["xref"].replace(":", " ")) for s in swaps],
                      "typed citations and numbers that become live")
            list_some(unsure, "left as they are, for the students")
            for n, s in enumerate(stuck, 1):
                s["id"] = f"u{n}"
            list_some([f"{s['id']}  {s['where']}: {s['why']}" for s in stuck],
                      "citations that cannot become live. The list is numbered anew, so these would name another source")
            aside = typed_aside(proj, doc, samples)
            list_some([x["text"] for x in aside], "typed outside the main text, where they stay typed: check each by hand")
            list_some([f"[{e['n']}] {e['text'][:80]}" for e in dropped],
                      "not cited, so they leave the reference list (cite them to keep them)")
            if dry:
                print("dry run: nothing was changed. Leave one out with --skip ID")
                return 0
            stuck = [s for s in stuck if s["id"] not in skip]
            if stuck:
                raise RuntimeError(f"{len(stuck)} citation(s) would keep an old number ({', '.join(s['id'] for s in stuck)}), "
                                   "so nothing was changed. Correct each one in the report first; what is no citation "
                                   f"(an index, an interval) is left out with --skip {stuck[0]['id']}")
            list_some([f"{s['id']}  {s['text']!r} in {s['line'].shown[:60]!r}" for s in swaps
                       if s["id"] in skip and "keys" in s],
                      "left typed by --skip. The list is numbered anew: these must be no citations")
            swaps = [s for s in swaps if s["id"] not in skip]
            if not captions and not swaps and not keys:
                print("nothing to link; nothing was changed")
                return 0
            before = {ln.index: masked(proj, ln.text) for ln in lines if ln.start < outline.limit}
            caption_text = {c["line"].index: masked(proj, c["text"]) for c in captions}
            sources = {i: cited_sources(lines[i - 1]) for i in before}        # and what each paragraph must cite
            for s in swaps:
                if "keys" in s:
                    sources[s["line"].index].update(bibmod.bookmark_name(k).lower() for k in s["keys"])

            parts = place_draft.TemplateParts(proj, ws)
            for c in reversed(captions):
                convert_caption(proj, parts, doc, c["line"], c)
            parts.close()
            made = {c["line"].index for c in captions}
            for ln in lines:            # the numbers of every caption, in order; not the lists, whose
                if captions and (ln.index in made or ln.style in st.captions):   # length would move paragraphs
                    doc.Paragraphs(ln.index).Range.Fields.Update()
            # read again: positions and numbers are new now
            fields = docmap.read_fields(doc)
            lines2 = docmap.read_lines(proj, doc, fields)
            outline2 = docmap.Outline(proj, lines2, st)
            labels = docmap.labels_of(proj)
            numbers: dict = {}
            typed_ids = {c["line"].index: (c["kind"], c["id"]) for c in captions}
            for ln in lines2:
                if ln.style in st.captions and any(re.search(r"\bSEQ\b", f.code) for f in ln.fields):
                    now = docmap.typed_caption(ln.text, labels)
                    if now:
                        numbers[typed_ids.get(ln.index, (now["kind"], now["id"]))] = now["id"]
            for ln in lines2:       # a caption Word numbered already keeps its number, unless a typed one had it
                if ln.style in st.captions and ln.index not in typed_ids:
                    now = docmap.typed_caption(ln.text, labels)
                    if now:
                        numbers.setdefault((now["kind"], now["id"]), now["id"])
            _, swaps2, _, _ = plan_links(proj, doc, lines2, outline2, numbers, keys, samples)
            wanted = Counter((s["line"].index, s["text"], "keys" in s) for s in swaps)
            swaps2 = [s for s in swaps2 if wanted[s["line"].index, s["text"], "keys" in s] > 0]
            if len(swaps2) != len(swaps):
                raise RuntimeError(f"{len(swaps)} citations and numbers were planned, but {len(swaps2)} found again "
                                   "after the captions changed; nothing was saved")
            xrefs: list = []
            if keys:
                _prepare_list(proj, doc, lines2, outline2)
            for s in reversed(swaps2):
                ln = s["line"]
                a, b = ln.pos[s["a"]], ln.pos[s["b"] - 1] + 1
                gap = s["a"] > 0 and "keys" in s and ln.text[s["a"] - 1].isalnum()
                doc.Range(a, b).Delete()
                if gap:
                    doc.Range(a, a).InsertAfter(" ")
                    a += 1
                if "keys" in s:
                    refs.cite_keys(proj, doc, a, s["keys"])
                else:
                    tag = f"{place_draft.OPEN}X{len(xrefs)}{place_draft.CLOSE}"
                    doc.Range(a, a).InsertAfter(tag)
                    xrefs.append((tag, s["xref"]))
            place_draft.resolve_xrefs(proj, doc, xrefs, {}, {})
            for c in captions:            # a table under a real caption is a chapter table now
                after = doc.Paragraphs(c["line"].index).Next() if c["kind"] == "table" else None
                if after is not None and after.Range.Tables.Count:
                    wl.apply_table_settings(after.Range.Tables(1), proj.report)
            if keys:
                order = refs.sync_references(proj, doc)
                print(f"reference list written from the bib: {len(order)} entries")
            errors = wl.update_all(doc)["errors"]
            if keys:
                sorted_ = refs.sort_citations(proj, doc, ws.word)     # updates everything again if it sorts
                for s in sorted_:
                    print(f"  sorted: {s}")
                errors = wl.field_errors(doc) if sorted_ else errors

            # nothing but the numbers may have changed
            lines3 = docmap.read_lines(proj, doc)
            outline3 = docmap.Outline(proj, lines3, st)
            body = [ln for ln in lines3 if ln.start < outline3.limit]
            now = {ln.index: masked(proj, ln.text) for ln in body if ln.style not in st.generated}
            shift = _front_shift(lines, lines3, st)
            bad = []
            for i, was in before.items():
                ln = lines[i - 1]
                if ln.style in st.generated:
                    continue
                have = now.get(i + shift(ln), "")
                if i in caption_text:
                    c = docmap.typed_caption(lines3[i + shift(ln) - 1].text, labels)
                    ok = bool(c) and masked(proj, c["text"]).rstrip(". ") == caption_text[i].rstrip(". ")
                else:
                    ok = have == was
                if not ok:
                    bad.append(f"para {i}: {was[:90]!r} -> {have[:90]!r}")
                elif cited_sources(lines3[i + shift(ln) - 1]) != sources[i]:
                    bad.append(f"para {i}: {ln.shown[:80]!r} would cite other sources than before")
            if bad:
                list_some(bad, "the text itself changed in these paragraphs")
                raise RuntimeError("linking changed more than the numbers; not saving")
            tpl_ok = _template_errors(proj, ws, doc, errors)
            if tpl_ok:
                raise RuntimeError(f"'Error!' fields after linking: {tpl_ok}; not saving")
        ws.close(doc, save=True)
        print(f"linked: {len(captions)} caption(s), {sum('keys' in s for s in swaps2)} citation group(s), "
              f"{len(xrefs)} cross-reference(s); every paragraph reads as before, apart from its numbers")
        if keys:
            by_hand = []
            for x in aside:
                for n in x["numbers"]:
                    if n in keys:
                        by_hand.append(f"[{n}] in {x['where']} " + (f"is now [{order.index(keys[n]) + 1}]" if keys[n] in order
                                       else "left the list: cite it in the main text to keep it") + f" ({x['text'][-60:]})")
            list_some(by_hand, "change these by hand in Word now")
    return 0


def cited_sources(line: docmap.Line) -> Counter:
    """The entries a paragraph cites with live citations, by their bookmarks."""
    return Counter(f.bookmark.lower() for f in line.fields if f.bookmark.lower().startswith(bibmod.BOOKMARK_PREFIX))


def _front_shift(old: list, new: list, st):
    """The table of contents and the lists may gain or lose lines when they are updated:
    how far paragraphs after them moved."""
    a = [ln for ln in old if ln.style not in st.generated]
    b = [ln for ln in new if ln.style not in st.generated]
    move = {x.index: y.index - x.index for x, y in zip(a, b)}
    return lambda ln: move.get(ln.index, 0)


def _template_errors(proj, ws, doc, errors: list[dict]) -> list[str]:
    """The 'Error!' results that are not in the template's own example text."""
    if not errors:
        return []
    tpl = ws.open(wl.make_test_copy(proj, "_linker_errors_template"), read_only=True)
    codes = Counter(" ".join((f.Code.Text or "").split()) for f in tpl.Fields)
    ws.close(tpl)
    return [e["code"] for e in errors if e["story"] != 1 or not codes[" ".join(e["code"].split())]]
