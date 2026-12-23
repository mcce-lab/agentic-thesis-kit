"""Citations and the reference list, the way the template itself does them.

- The list: one paragraph per cited source under the references title, in the
  profile's reference style (which numbers itself "[n]" in the LIU template).
  Each entry holds the bookmark ref_<bibkey>; its text is generated from the
  workspace's .bib in the citation style, never typed.
- A citation: a Word cross-reference to that bookmark's paragraph number
  (References > Cross-reference > Bookmark > "Paragraph number (no context)"),
  the field REF ref_<key> \\n \\h.
- sync_references() puts the entries in order of first citation, adds missing
  ones from the .bib and drops uncited ones; F9 then renumbers every citation.
- citation_groups() finds groups such as "[27], [29], [12]" and
  sort_citations() re-inserts them in ascending order, as IEEE does.

Word's own Source Manager is not used: its list uses a style the template does
not have and lists every source in the document, cited or not.
"""
from __future__ import annotations

import re

import bib as bibmod
import wordlib as wl
from workspace import Project

wdRefTypeBookmark = 2
wdNumberNoContext = -3


def references_block(proj: Project, doc) -> tuple[int, list[int]]:
    """(index of the references title, indices of the reference paragraphs after it)."""
    st = proj.styles(doc)
    title = proj.profile.need("lists.references_title").strip().upper()
    subtitle = None
    for i, p in wl.last_paragraphs_like(doc, title):
        if wl.style_name(p) == st.unnumbered_title:
            subtitle = i
            break
    if subtitle is None:
        for i, p in enumerate(doc.Paragraphs, start=1):
            if wl.style_name(p) == st.unnumbered_title and wl.para_text(p).strip().upper() == title:
                subtitle = i
    if subtitle is None:
        raise RuntimeError(f"the references title {title!r} was not found: above the reference list, put a paragraph "
                           f"{title!r} in the style {st.unnumbered_title!r}, as in the template")
    out = []
    i = subtitle + 1
    while i <= doc.Paragraphs.Count and wl.style_name(doc.Paragraphs(i)) == st.reference:
        out.append(i)
        i += 1
    return subtitle, out


def insert_citation(doc, rng, key: str) -> None:
    """A cross-reference to the paragraph number of ref_<key>, at the end of `rng`.
    The bookmark must exist; ensure_entry() creates a missing entry first."""
    bm = bibmod.bookmark_name(key)
    if not doc.Bookmarks.Exists(bm):
        raise KeyError(f"no reference entry for {key}: run sync_references first")
    r = rng.Duplicate
    r.Collapse(wl.wdCollapseEnd)
    r.InsertCrossReference(ReferenceType=wdRefTypeBookmark, ReferenceKind=wdNumberNoContext,
                           ReferenceItem=bm, InsertAsHyperlink=True, IncludePosition=False)


def cited_keys_in_order(proj: Project, doc) -> list[str]:
    """Bib keys of REF ref_<key> fields before the references title, in order of first appearance."""
    sub, _ = references_block(proj, doc)
    limit = doc.Paragraphs(sub).Range.Start
    by_bm = {bibmod.bookmark_name(k).lower(): k for k in proj.bib()}
    order = []
    for f in doc.Fields:
        if f.Code.Start >= limit:
            break
        parts = f.Code.Text.split()
        if len(parts) >= 2 and parts[0].upper() == "REF" and parts[1].lower() in by_bm:
            k = by_bm[parts[1].lower()]
            if k not in order:
                order.append(k)
    return order


def _write_entry(proj: Project, doc, index: int, key: str) -> None:
    """Fill reference paragraph `index` with `key`'s entry text and bookmark."""
    st = proj.styles(doc)
    p = doc.Paragraphs(index)
    p.Style = st.reference
    r = wl.content_range(p)
    e = proj.bib()[key]
    text = bibmod.format_entry(e, proj.citation_style)
    r.Text = text
    r.Font.Reset()  # back to the style's character formatting
    r.HighlightColorIndex = wl.wdNoHighlight
    ital = bibmod.italic_part(e, proj.citation_style)
    if ital and ital in text:
        s = r.Start + text.index(ital)
        doc.Range(s, s + len(ital)).Font.Italic = True
    doc.Bookmarks.Add(bibmod.bookmark_name(key), wl.content_range(doc.Paragraphs(index)))


def sync_references(proj: Project, doc) -> list[str]:
    """Rebuild the reference list so it holds exactly the cited sources, in order
    of first citation, each from the .bib, each with its bookmark."""
    order = cited_keys_in_order(proj, doc)
    _, paras = references_block(proj, doc)
    if not paras:
        raise RuntimeError("no reference paragraph to rebuild the list from")
    for i in reversed(paras[1:]):  # keep the first entry paragraph as the anchor
        doc.Paragraphs(i).Range.Delete()
    first = doc.Paragraphs(paras[0])
    for bm in list(first.Range.Bookmarks):
        bm.Delete()
    if not order:
        wl.content_range(first).Text = ""
        return order
    for n, key in enumerate(order):
        if n:
            doc.Paragraphs(paras[0] + n - 1).Range.InsertParagraphAfter()
        _write_entry(proj, doc, paras[0] + n, key)
    return order


def ensure_entry(proj: Project, doc, key: str) -> None:
    """Make sure ref_<key> exists, appending an entry at the end of the list if
    needed, so a citation can point to it. sync_references() then orders it."""
    if doc.Bookmarks.Exists(bibmod.bookmark_name(key)):
        return
    _, paras = references_block(proj, doc)
    last = paras[-1]
    doc.Paragraphs(last).Range.InsertParagraphAfter()
    _write_entry(proj, doc, last + 1, key)


def _field_end_after(doc, pos: int) -> int:
    """Position just after the field whose code starts at or after `pos` (the
    field Word has just inserted at `pos`)."""
    for f in doc.Range(pos, doc.Content.End).Fields:
        if f.Code.Start >= pos:
            return f.Result.End + 1  # skip the field-end character
    raise RuntimeError(f"no field found after position {pos}")


def cite(proj: Project, doc, pos: int, key: str) -> int:
    """Cite `key` at document position `pos`: make sure its entry exists, insert
    the cross-reference, and return the position after it. Run
    sync_references() and update the fields afterwards."""
    if key not in proj.bib():
        raise KeyError(f"{key} is not in {proj.paths['bib'].name}; add a checked entry there first")
    ensure_entry(proj, doc, key)
    insert_citation(doc, doc.Range(pos, pos), key)
    return _field_end_after(doc, pos)


def group_sep(proj: Project) -> str:
    return bibmod.style(proj.citation_style)["group_sep"]


def cite_keys(proj: Project, doc, pos: int, keys: list[str]) -> int:
    """Cite several keys at `pos`, joined by the style's separator ("[1], [2]")."""
    sep = group_sep(proj)
    for n, key in enumerate(keys):
        if n:
            doc.Range(pos, pos).InsertAfter(sep)
            pos += len(sep)
        pos = cite(proj, doc, pos, key)
    return pos


def cite_after_text(proj: Project, doc, para_index: int, after: str, keys: list[str]) -> int:
    """Insert citations right after the first occurrence of `after` in paragraph
    `para_index` (1-based). Returns the position after the last citation."""
    r = doc.Paragraphs(para_index).Range.Duplicate
    f = r.Find
    f.ClearFormatting()
    if not f.Execute(FindText=after, MatchCase=True, Forward=True, Wrap=0):
        raise ValueError(f"text {after!r} not found in paragraph {para_index}")
    return cite_keys(proj, doc, r.End, keys)


# --------------------------------------------------------------------------
# Citation groups in ascending order ("[12], [27], [29]")
# --------------------------------------------------------------------------
def citation_groups(proj: Project, doc) -> list[dict]:
    """Every group of two or more citation fields separated only by the style's
    separator, in the text and in table cells, before the references title.
    Read-only. Each group: start/end (positions of the whole group), keys,
    bookmarks, shown (the field results) and numbers (int, or None)."""
    sub, _ = references_block(proj, doc)
    limit = doc.Paragraphs(sub).Range.Start
    by_bm = {bibmod.bookmark_name(k).lower(): k for k in proj.bib()}
    sep = group_sep(proj)
    groups, cur, prev_end = [], None, None
    for f in doc.Fields:
        if f.Code.Start >= limit:
            break
        parts = f.Code.Text.split()
        if len(parts) < 2 or parts[0].upper() != "REF" or not parts[1].lower().startswith(bibmod.BOOKMARK_PREFIX):
            continue
        start, end = f.Code.Start - 1, f.Result.End + 1  # field begin and end characters included
        shown = (f.Result.Text or "").strip()
        m = re.fullmatch(r"\[(\d+)\]", shown)
        item = (start, end, by_bm.get(parts[1].lower()), parts[1], shown, int(m.group(1)) if m else None)
        if cur is not None and prev_end is not None and doc.Range(prev_end, start).Text == sep:
            cur.append(item)
        else:
            if cur is not None and len(cur) > 1:
                groups.append(cur)
            cur = [item]
        prev_end = end
    if cur is not None and len(cur) > 1:
        groups.append(cur)
    return [{"start": g[0][0], "end": g[-1][1], "keys": [x[2] for x in g], "bookmarks": [x[3] for x in g],
             "shown": [x[4] for x in g], "numbers": [x[5] for x in g]} for g in groups]


def is_ascending(group: dict) -> bool:
    """True if the group's numbers rise strictly. A group with a result that is
    not "[n]" is left to the other checks."""
    n = group["numbers"]
    return None in n or all(a < b for a, b in zip(n, n[1:]))


def unsorted_groups(proj: Project, doc) -> list[dict]:
    return [g for g in citation_groups(proj, doc) if not is_ascending(g)]


def sort_citations(proj: Project, doc, app, max_rounds: int = 5) -> list[str]:
    """Put every citation group in ascending order: delete the group's fields and
    re-insert the same keys, sorted by their shown number, with cite_keys()
    (never typed). Then sync the list and update all fields, until no group is
    out of order. Word's Smart Cut and Paste is turned off in `app` (our own
    Word instance) while deleting; otherwise Word also deletes the space before
    the group. Returns one log line per group changed."""
    log: list[str] = []
    opts = app.Options
    smart = opts.SmartCutPaste
    opts.SmartCutPaste = False
    try:
        for rnd in range(1, max_rounds + 1):
            bad = unsorted_groups(proj, doc)
            if not bad:
                return log
            for g in reversed(bad):  # from the end, so earlier positions stay valid
                if None in g["keys"]:
                    raise RuntimeError(f"citation to a bookmark not in the .bib: {g['bookmarks']}")
                new = [k for _, k in sorted(zip(g["numbers"], g["keys"]))]
                s, e = g["start"], g["end"]
                before, after = doc.Range(s - 1, s).Text, doc.Range(e, e + 1).Text
                doc.Range(s, e).Delete()
                if doc.Range(s - 1, s).Text != before or doc.Range(s, s + 1).Text != after:
                    raise RuntimeError("Word changed the text around a deleted citation group; not saving")
                end = cite_keys(proj, doc, s, new)
                if doc.Range(end, end + 1).Text != after or doc.Range(s - 1, s).Text != before:
                    raise RuntimeError("the re-inserted citation group does not sit where the old one was")
                ctx = doc.Range(s, s).Paragraphs(1).Range.Text[:50].replace("\r", " ")
                log.append(f"round {rnd}: {', '.join(g['shown'])} -> keys {', '.join(new)} (in {ctx!r})")
            sync_references(proj, doc)
            wl.update_all(doc)
        left = unsorted_groups(proj, doc)
        if left:
            raise RuntimeError(f"{len(left)} citation group(s) still out of order after {max_rounds} rounds")
        return log
    finally:
        opts.SmartCutPaste = smart
