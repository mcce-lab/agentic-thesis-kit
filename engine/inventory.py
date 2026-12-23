"""Read a report's reference list and every citation in it, through Word (read-only).

    inv = inventory.read(proj, path, visible=True)

The report is opened read-only in a Word instance of our own and never saved
(D59): the kit reads a .docx only through Word. What comes back needs no Word:

  meta        the file, its SHA-256, when it was read, the kit version, the citation style
  references  one per entry of the reference list: n (its place in the list),
              number (as Word numbers it, "[3]"), bookmark, key (the bib key, or
              None), text, urls (in its text) and hyperlinks
  citations   one per citation field before the references title, in order: id
              (c001, ...), key, bookmark, shown ("[3]"), chapter, chapter_title,
              section, kind (text, table or caption), sentence (as Word shows it,
              with the citation numbers), co_cited (the other keys in it)
  groups      every group of adjacent citations ("[5], [2]") with its numbers

A citation in a table cell gets its row as its sentence ("Header: value |
..."), so that the claim keeps its context. The list of figures and the table of
contents are left out (they repeat the captions).

The functions that need no Word (cleaning, sentence spans, which sentence holds a
citation) are unit-tested in tests/test_refcheck.py.
"""
from __future__ import annotations

import bisect
import datetime as dt
import re

from claims import ABBREV, SENTENCE_END

URL = re.compile(r"https?://[^\s<>\"]+")
# Word's special characters: kept one for one (so offsets stay right) or dropped.
SAME_LENGTH = str.maketrans({"\r": " ", "\x07": " ", "\x0b": " ", "\x0c": " ", "\x1e": "-", "\xa0": " ",
                             "‑": "-"})
DROPPED = re.compile("[\x1f‎‏]")


def clean(s: str) -> str:
    """Word's text as a reader sees it: paragraph, cell and line marks become spaces,
    a non-breaking hyphen a hyphen, optional hyphens and direction marks go."""
    return DROPPED.sub("", (s or "").translate(SAME_LENGTH))


def urls_in(text: str) -> list[str]:
    """The URLs printed in an entry, without the punctuation that ends a sentence."""
    out = []
    for m in URL.finditer(text):
        u = m.group(0).rstrip(".,;:)]")
        if u not in out:
            out.append(u)
    return out


def sentence_spans(text: str) -> list[tuple[int, int]]:
    """(start, end) of each sentence of a paragraph, by the same rule as the claims
    check: a sentence ends at . ! or ? followed by a space and a capital, a bracket or
    a quotation mark, but not after an abbreviation (e.g., et al., Fig.)."""
    spans, last = [], 0
    for m in SENTENCE_END.finditer(text):
        head = text[last:m.start()].rstrip("\"”)")
        if ABBREV.search(head):
            continue
        spans.append((last, m.start()))
        last = m.end()
    spans.append((last, len(text)))
    out = []
    for a, b in spans:  # trim the spaces at either end
        while a < b and text[a].isspace():
            a += 1
        while b > a and text[b - 1].isspace():
            b -= 1
        if a < b:
            out.append((a, b))
    return out


def sentence_of(text: str, start: int) -> tuple[int, int]:
    """The span of the sentence that holds position `start` (a citation's first character)."""
    spans = sentence_spans(text)
    for a, b in spans:
        if a <= start < b:
            return a, b
    # a citation after the sentence's last character (rare): the sentence before it
    before = [s for s in spans if s[1] <= start]
    return before[-1] if before else (0, len(text))


def row_text(header: list[str], row: list[str]) -> str:
    """A table row with its column names: 'Method: PCA | F1: 0.91 [3]'."""
    out = []
    for i, v in enumerate(row):
        v = " ".join(v.split())
        if not v:
            continue
        h = " ".join(header[i].split()) if i < len(header) else ""
        out.append(f"{h}: {v}" if h and h != v else v)
    return " | ".join(out)


def citations_in_paragraph(text: str, marks: list[dict]) -> list[dict]:
    """Give each citation of one paragraph its sentence and the other keys cited in
    it. `marks` are {start, end, key, ...} in the paragraph's clean text."""
    spans = [sentence_of(text, m["start"]) for m in marks]
    out = []
    for m, (a, b) in zip(marks, spans):
        others = [x["key"] or x["bookmark"] for x, s in zip(marks, spans) if s == (a, b) and x is not m]
        out.append({**m, "sentence": text[a:b].strip(),
                    "co_cited": [k for i, k in enumerate(others) if k and k != (m["key"] or m["bookmark"])
                                 and k not in others[:i]]})
    return out


# --------------------------------------------------------------------------
# Through Word
# --------------------------------------------------------------------------
def read(proj, path, visible: bool = True) -> dict:
    """The inventory of one report (see the module's docstring). Read-only."""
    import bib as bibmod
    import docmap
    import refs
    import workspace
    import wordlib as wl

    by_bm = {bibmod.bookmark_name(k).lower(): k for k in proj.bib()}
    prefix = bibmod.BOOKMARK_PREFIX.lower()
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(path, read_only=True)
        st = proj.styles(doc)
        sub, ref_idx = refs.references_block(proj, doc)
        limit = doc.Paragraphs(sub).Range.Start
        paras = list(doc.Paragraphs)
        starts = [p.Range.Start for p in paras]
        ends = [p.Range.End for p in paras]

        # headings: chapters (level 1) and the nearest heading of any level
        heads, h1 = [], []
        for p, s0 in zip(paras, starts):
            if s0 >= limit:
                break
            s = wl.style_name(p)
            level = st.heading_level(s)
            if not level:
                continue
            t = " ".join(clean(wl.para_text(p)).split())
            if not t:
                continue
            label = clean(p.Range.ListFormat.ListString or "").strip()
            heads.append((s0, f"{label.rstrip('.')} {t}".strip()))
            if s in (st.headings[:1] + st.appendix_headings[:1]):
                h1.append((s0, label.rstrip(".") or t, t))
        head_starts, h1_starts = [h[0] for h in heads], [h[0] for h in h1]

        def section(pos: int) -> str:
            k = bisect.bisect_right(head_starts, pos) - 1
            return heads[k][1] if k >= 0 else "front matter"

        def chapter(pos: int) -> tuple[str, str]:
            k = bisect.bisect_right(h1_starts, pos) - 1
            return (h1[k][1], h1[k][2]) if k >= 0 else ("front", "Front matter")

        lists = [(t.Range.Start, t.Range.End) for t in doc.TablesOfContents]
        lists += [(t.Range.Start, t.Range.End) for t in doc.TablesOfFigures]

        # every field before the references title, once
        fields = []
        for f in doc.Fields:
            cs = f.Code.Start
            if cs >= limit:
                break
            parts = (f.Code.Text or "").split()
            bm = parts[1] if len(parts) >= 2 and parts[0].upper() == "REF" else ""
            cite = bm.lower().startswith(prefix)
            fields.append({"code_start": cs, "res_end": f.Result.End, "result": f.Result.Text or "",
                           "cite": cite, "bookmark": bm if cite else "",
                           "key": by_bm.get(bm.lower()) if cite else None})

        by_para: dict[int, list[dict]] = {}
        for f in fields:
            i = bisect.bisect_right(starts, f["code_start"]) - 1
            if i >= 0:
                by_para.setdefault(i, []).append(f)

        citations = []
        for i in sorted(by_para):
            fs = by_para[i]
            if not any(f["cite"] for f in fs):
                continue
            pos0 = starts[i]
            if any(a <= pos0 < b for a, b in lists):
                continue
            p = paras[i]
            # the paragraph's text as Word shows it, with each field's result, and where each citation sits
            text, pos, marks = "", pos0, []
            for f in fs:
                if f["code_start"] - 1 < pos:      # a field inside another field: its result is already there
                    continue
                text += clean(doc.Range(pos, f["code_start"] - 1).Text or "")
                a = len(text)
                text += clean(f["result"])
                if f["cite"]:
                    marks.append({"start": a, "end": len(text), "key": f["key"], "bookmark": f["bookmark"],
                                  "shown": clean(f["result"]).strip()})
                pos = f["res_end"] + 1
            text += clean(doc.Range(pos, ends[i]).Text or "")
            kind = "caption" if wl.style_name(p) in st.captions else "text"
            row = None
            if kind == "text" and p.Range.Information(wl.wdWithInTable):
                kind = "table"
                try:
                    t = p.Range.Tables(1)
                    r_i = p.Range.Cells(1).RowIndex
                    header = [clean(c.Range.Text) for c in t.Rows(1).Cells]
                    cells = [clean(c.Range.Text) for c in t.Rows(r_i).Cells]
                    # the cited cell's text with its citations as built above, in place of Word's own
                    c_i = p.Range.Cells(1).ColumnIndex
                    if 0 < c_i <= len(cells):
                        cells[c_i - 1] = text
                    row = row_text(header, cells) if r_i > 1 else None
                except Exception:  # noqa: BLE001 - merged cells: keep the cell's own text
                    row = None
            ch, ch_title = chapter(pos0)
            for c in citations_in_paragraph(text, marks):
                citations.append({"key": c["key"], "bookmark": c["bookmark"], "shown": c["shown"],
                                  "chapter": ch, "chapter_title": ch_title, "section": section(pos0),
                                  "kind": kind, "sentence": row or c["sentence"], "co_cited": c["co_cited"]})
        for n, c in enumerate(citations, 1):
            c["id"] = f"c{n:03d}"

        references = []
        for n, i in enumerate(ref_idx, 1):
            p = doc.Paragraphs(i)
            bms = [b.Name for b in p.Range.Bookmarks if b.Name.lower().startswith(prefix)]
            text = " ".join(clean(wl.para_text(p)).split())
            references.append({
                "n": n, "number": clean(p.Range.ListFormat.ListString or "").strip() or f"[{n}]",
                "bookmark": bms[0] if bms else "", "key": by_bm.get(bms[0].lower()) if bms else None,
                "text": text, "urls": urls_in(text),
                "hyperlinks": [h.Address for h in p.Range.Hyperlinks if h.Address]})

        lines = docmap.read_lines(proj, doc)
        typed = docmap.typed_left(lines, docmap.Outline(proj, lines, st), st, docmap.labels_of(proj),
                                  docmap.mention_labels(proj))["citation"]
        managers = sum(1 for ln in lines for f in ln.fields if f.manager)

        groups = []
        for g in refs.citation_groups(proj, doc):
            groups.append({"section": section(g["start"]), "keys": g["keys"], "shown": g["shown"],
                           "numbers": g["numbers"]})
    return {"meta": {"file": str(path), "sha256": workspace.sha256(path),
                     "read": dt.datetime.now().isoformat(timespec="seconds"),
                     "kit": workspace.kit_version(), "citation_style": proj.citation_style},
            "references": references, "citations": citations, "groups": groups,
            "typed": [t for _, t in typed], "managers": managers}
