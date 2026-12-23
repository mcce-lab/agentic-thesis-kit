"""Place a Markdown chapter draft into the report, replacing that chapter's
template content, through Word only.

    py engine/place_draft.py DOC DRAFT --chapter N [--replace-placed] [--hidden] [--dry-run]

Run it on a test copy first (`word.py test-copy`). What it does, in Word:
 1. Finds the chapter's title (the first heading style, numbered "Chapter N.")
    and the next one. Refuses to go on unless the content between them is still
    exactly the template's sample content for that chapter (once a chapter is
    placed, Word is its master); --replace-placed overrides this, for a
    deliberate re-placement on a test copy. Deletes everything between the two
    titles except the page break before the next chapter. The chapter title
    itself, with any bookmarks pointing to it, is kept as it is.
 2. Inserts the draft's blocks after the title, each with its style set from
    the pack's profile, and any inherited direct formatting and highlighting
    removed:
      ## / ### / ####        -> section headings, levels 2 / 3 / 4 (the "1.1"
                                numbers in the draft are dropped; Word numbers them)
      a plain line           -> a body paragraph
      "- item"               -> a bullet paragraph ("**" dropped: no direct bold)
      [FIGURE N-M: file=PATH | caption=TEXT | width=0.8]
                             -> the picture inline in the figure style (width:
                                share of the text width, optional), then a
                                caption copied from the template's sample figure
                                caption (its STYLEREF and SEQ fields)
      [TABLE N-M: caption=TEXT | widths=20,30,50]
      | head | head |        -> a caption copied from the template's sample table
      |---|---|                 caption, then a copy of the template's chapter
      | cell | cell |           sample table resized to the draft's rows and
      [/TABLE]                  columns (widths: column shares in percent,
                                optional). The first row uses the header style,
                                the rest the cell style; cells may hold
                                citations. The table is as wide as the text, its
                                rows grow with their text, and the workspace's
                                table settings apply (kept whole, optional design)
 3. Inline markers:
      [@key]                 -> citation: cross-reference to ref_<key>
      [XREF: 1.2]            -> cross-reference to that heading's number
      Chapter [XREF: 4]      -> cross-reference to Chapter 4's title, which Word
                                shows as "Chapter 4" (the word is the profile's
                                chapter label)
      0.94 [RUN: E1/pca f1]  -> 0.94: the marker that traces a result to its run is dropped
                                (experiments.py check compares the number with the run)
      [AUTHORS: ...]         -> refused: a place only the students can fill is still open
      [XREF: Figure 1-1]     -> cross-reference "Only label and number"
      [XREF: Table 2-1]      -> cross-reference "Only label and number"
    Targets may be in any chapter; each must exist exactly once.
 4. Merges the draft's "## Abbreviations used" entries into the list of
    symbols and abbreviations: one body paragraph per entry, sorted.
 5. Syncs the reference list (order of first citation), sorts citation groups,
    updates every field, the table of contents and the lists, and saves only if
    all of it worked.

The draft's text starts after the line "-->" that closes the marker comment
(or after the "# Chapter" line) and ends at "## Abbreviations used",
"## Changes", "## Notes", "## Carried forward", "## Promises this chapter
makes" or "## References" (Word builds the reference list), or at the end of
the file. Straight quotes become typographic ones.
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import refs  # noqa: E402
import wordlib as wl  # noqa: E402
import workspace  # noqa: E402
from workspace import Project  # noqa: E402

wdRefTypeHeading = 1
wdNumberFullContext = -4
wdOnlyLabelAndNumber = 3
WD_ROW_HEIGHT_AT_LEAST, WD_ROW_HEIGHT_EXACTLY = 1, 2
OPEN, CLOSE = "QXREFQ", "QZ"  # ASCII placeholders: symbols outside the body font make Word substitute a font

# ---------------------------------------------------------------------------
# Parsing the draft
# ---------------------------------------------------------------------------
HEADING = re.compile(r"^(#{2,4})\s+([\d.]+)\s+(.+)$")
FIGURE = re.compile(r"^\[FIGURE (\d+-\d+): file=(.+?) \| caption=(.+?)(?: \| width=([\d.]+))?\]$")
TABLE = re.compile(r"^\[TABLE (\d+-\d+): caption=(.+?)(?: \| widths=([\d., ]+))?\]$")
END = re.compile(r"^## (Abbreviations used|Changes|Notes|Carried forward|Promises this chapter makes|References)\b")


RUN_MARK = re.compile(r"\s*\[RUN:[^\]]*\]")
AUTHORS = re.compile(r"\[AUTHORS:")


def token_re(chapter_label: str = "Chapter", fig: str = "Figure", tab: str = "Table") -> re.Pattern:
    return re.compile(
        rf"{re.escape(chapter_label)} \[XREF: (\d+)\]|\[XREF: {re.escape(fig)} (\d+-\d+)\]|\[XREF: ([\d.]+)\]"
        rf"|\[@([^\]\s,;]+)\]|\[XREF: {re.escape(tab)} (\d+-\d+)\]")


def typographic(s: str) -> str:
    s = s.replace("**", "")
    out = []
    for i, ch in enumerate(s):
        if ch == '"':
            prev = s[i - 1] if i else " "
            out.append("“" if prev in " ([—-" else "”")
        elif ch == "'":
            out.append("’")
        else:
            out.append(ch)
    return "".join(out)


def segments(text: str, tok: re.Pattern) -> list[tuple[str, str]]:
    """Split a paragraph into ('text', s), ('cite', key), ('xref', target)."""
    out, pos = [], 0
    for m in tok.finditer(text):
        if m.start() > pos:
            out.append(("text", typographic(text[pos:m.start()])))
        if m.group(1):
            out.append(("xref", "chapter:" + m.group(1)))
        elif m.group(2):
            out.append(("xref", "figure:" + m.group(2)))
        elif m.group(3):
            out.append(("xref", "section:" + m.group(3).rstrip(".")))
        elif m.group(5):
            out.append(("xref", "table:" + m.group(5)))
        else:
            out.append(("cite", m.group(4)))
        pos = m.end()
    if pos < len(text):
        out.append(("text", typographic(text[pos:])))
    return out


def draft_body(lines: list[str]) -> tuple[int, int]:
    """(first, end) line indices of the chapter text in the draft."""
    marks = [i for i, ln in enumerate(lines) if ln.strip() == "-->"]
    if marks:
        start = marks[0] + 1
    else:
        titles = [i for i, ln in enumerate(lines) if ln.startswith("# ")]
        if not titles:
            raise ValueError("the draft has no '-->' line and no '# Chapter' title line")
        start = titles[0] + 1
    end = next((i for i in range(start, len(lines)) if END.match(lines[i])), len(lines))
    return start, end


def parse_draft(path: Path, tok: re.Pattern | None = None) -> list[dict]:
    lines = path.read_text(encoding="utf-8").splitlines()
    start, end = draft_body(lines)
    return parse_lines(lines[start:end], tok, start + 1)


def parse_lines(lines: list[str], tok: re.Pattern | None = None, first: int = 1) -> list[dict]:
    """The blocks of some Markdown lines in the draft format. `first` is the number of
    the first line, for messages."""
    tok = tok or token_re()
    blocks = []
    table = None
    in_comment = False
    for n, ln in enumerate(lines, first):
        s = ln.strip()
        if in_comment or s.startswith("<!--"):
            in_comment = "-->" not in s
            continue
        if AUTHORS.search(s):
            raise ValueError(f"line {n}: an [AUTHORS: ...] place is still open; the students fill it before "
                             f"the draft is placed")
        s = RUN_MARK.sub("", s)
        if table is not None:
            if s == "[/TABLE]":
                if len(table["rows"]) < 2 or len({len(r) for r in table["rows"]}) != 1:
                    raise ValueError(f"table {table['id']}: needs a header and body rows of equal length")
                if table["widths"] and len(table["widths"]) != len(table["rows"][0]):
                    raise ValueError(f"table {table['id']}: {len(table['widths'])} widths for "
                                     f"{len(table['rows'][0])} columns")
                blocks.append(table)
                table = None
            elif s.startswith("|"):
                cells = [c.strip() for c in s.strip("|").split("|")]
                if all(re.fullmatch(r":?-{3,}:?", c) for c in cells):
                    continue
                table["rows"].append([segments(c, tok) for c in cells])
            elif s:
                raise ValueError(f"unexpected line inside table {table['id']}: {s[:80]}")
            continue
        if not s:
            continue
        if m := TABLE.match(s):
            widths = [float(x) for x in m.group(3).replace(" ", "").split(",")] if m.group(3) else None
            table = {"kind": "table", "id": m.group(1), "caption": typographic(m.group(2).strip()),
                     "widths": widths, "rows": []}
        elif m := HEADING.match(s):
            blocks.append({"kind": f"h{len(m.group(1))}", "number": m.group(2).rstrip("."),
                           "text": typographic(m.group(3).strip())})
        elif m := FIGURE.match(s):
            blocks.append({"kind": "figure", "id": m.group(1), "file": m.group(2).strip(),
                           "caption": typographic(m.group(3).strip()),
                           "width": float(m.group(4)) if m.group(4) else None})
        elif s.startswith("- "):
            blocks.append({"kind": "bullet", "segs": segments(s[2:], tok)})
        elif s.startswith("#") or s.startswith("[FIGURE") or s.startswith("[TABLE") or s.startswith("|"):
            raise ValueError(f"unrecognised marker line: {s[:80]}")
        else:
            blocks.append({"kind": "body", "segs": segments(s, tok)})
    if table is not None:
        raise ValueError(f"table {table['id']} has no [/TABLE] line")
    return blocks


def parse_abbreviations(path: Path) -> dict[str, str]:
    """The draft's '## Abbreviations used' list: '- ABBR: Meaning (note)' -> {ABBR: Meaning}.
    A note in parentheses at the end is for the authors and is dropped."""
    lines = path.read_text(encoding="utf-8").splitlines()
    starts = [i for i, ln in enumerate(lines) if ln.startswith("## Abbreviations used")]
    if not starts:
        return {}
    out = {}
    for ln in lines[starts[0] + 1:]:
        if ln.startswith("## "):
            break
        m = re.match(r"^- ([^:]+): (.+?)(?: \(.*\))?$", ln.strip())
        if m:
            out[m.group(1).strip()] = m.group(2).strip()
    return out


# ---------------------------------------------------------------------------
# Working in Word
# ---------------------------------------------------------------------------
def chapter_titles(proj: Project, doc) -> list[int]:
    """Indices of the paragraphs in the first heading style (chapter titles and,
    in some templates, appendix titles)."""
    st = proj.styles(doc)
    return [i for i, p in enumerate(doc.Paragraphs, start=1)
            if p.OutlineLevel == 1 and wl.style_name(p) == st.headings[0]]


def chapter_bounds(proj: Project, doc, chapter: int) -> tuple[int, int]:
    """(title index, next title index) for chapter N, checked by Word's own number."""
    h1 = chapter_titles(proj, doc)
    label = proj.profile.get("numbering.chapter_label", "Chapter")
    for k, i in enumerate(h1):
        shown = doc.Paragraphs(i).Range.ListFormat.ListString.strip().rstrip(".")
        if shown == f"{label} {chapter}":
            if k + 1 >= len(h1):
                raise RuntimeError(f"{label} {chapter} is the last title; no next title to stop at")
            return i, h1[k + 1]
    raise RuntimeError(f"no title numbered '{label} {chapter}' in the document")


def chapter_content(doc, h: int, nxt: int) -> str:
    """The text between two titles, with field codes (stable under F9)."""
    r = doc.Range(doc.Paragraphs(h).Range.End, doc.Paragraphs(nxt).Range.Start)
    r.TextRetrievalMode.IncludeFieldCodes = True
    return r.Text


def check_still_template(proj: Project, ws, doc, chapter: int) -> None:
    """Refuse to clear a chapter whose content is no longer the template's sample."""
    tpl = ws.open(wl.make_test_copy(proj, "_place_reference_template"), read_only=True)
    want = chapter_content(tpl, *chapter_bounds(proj, tpl, chapter))
    ws.close(tpl)
    have = chapter_content(doc, *chapter_bounds(proj, doc, chapter))
    if have != want:
        raise RuntimeError(
            f"Chapter {chapter} no longer holds the template's sample content, so it was placed "
            "before and Word is its master. Change it in Word, or pass --replace-placed for a "
            "deliberate re-placement (on a test copy first).")
    print(f"[place] Chapter {chapter} still holds the template's sample content "
          f"({len(have)} characters): ok to replace")


def clear_chapter(doc, h: int, nxt: int, normal_style) -> None:
    """Delete everything between the titles h and nxt, keeping the page break
    that starts the next chapter, wherever the template puts it:
    - the first character of the next title: nothing to keep;
    - the end of the chapter's last paragraph, or a paragraph of its own, possibly
      followed by empty paragraphs: the break is kept, as a Normal paragraph holding
      only the break, and the empty paragraphs after it stay as the template has them;
    - nowhere (the template runs the chapter into the next one): everything goes,
      and the next chapter follows on the same page, as in the template."""
    start = doc.Paragraphs(h + 1).Range.Start
    next_title = wl.para_text(doc.Paragraphs(nxt))
    j = nxt - 1
    while j > h and doc.Paragraphs(j).Range.Text == "\r":    # empty paragraphs before the next title
        j -= 1
    last = doc.Paragraphs(j)
    if doc.Paragraphs(nxt).Range.Text.startswith("\x0c") or j == h or not last.Range.Text.rstrip("\r").endswith("\x0c"):
        if not doc.Paragraphs(nxt).Range.Text.startswith("\x0c"):
            print("[place] the template has no page break before the next chapter; it keeps following on "
                  "the same page, as in the template")
        doc.Range(start, doc.Paragraphs(nxt).Range.Start).Delete()
        if wl.para_text(doc.Paragraphs(h + 1)) != next_title:
            raise RuntimeError("the chapter was not cleared as expected")
        return
    doc.Range(start, last.Range.End - 2).Delete()  # up to just before the page-break character
    brk = doc.Paragraphs(h + 1)
    if brk.Range.Text != "\x0c\r":
        raise RuntimeError(f"unexpected text left after clearing: {brk.Range.Text[:60]!r}")
    brk.Style = normal_style
    brk.Reset()
    brk.Range.Font.Reset()


def set_style(p, style) -> None:
    p.Style = style
    p.Reset()
    p.Range.Font.Reset()
    p.Range.HighlightColorIndex = 0


def new_paragraph_after(doc, i: int, style) -> int:
    doc.Paragraphs(i).Range.InsertParagraphAfter()
    set_style(doc.Paragraphs(i + 1), style)
    return i + 1


def fill_at(proj: Project, doc, pos: int, segs: list, xrefs: list) -> int:
    """Insert text, citations and cross-reference placeholders at `pos`; return the end."""
    for kind, val in segs:
        if kind == "text":
            doc.Range(pos, pos).InsertAfter(val)
            pos += len(val)
        elif kind == "cite":
            pos = refs.cite(proj, doc, pos, val)
        else:
            tag = f"{OPEN}X{len(xrefs)}{CLOSE}"
            doc.Range(pos, pos).InsertAfter(tag)
            pos += len(tag)
            xrefs.append((tag, val))
    return pos


def fill(proj: Project, doc, i: int, segs: list, xrefs: list) -> None:
    fill_at(proj, doc, doc.Paragraphs(i).Range.Start, segs, xrefs)
    doc.Paragraphs(i).Range.HighlightColorIndex = 0


class TemplateParts:
    """The template's sample caption paragraphs and chapter sample table, copied
    into the document with their fields (never typed)."""

    def __init__(self, proj: Project, ws):
        self.proj, self.ws = proj, ws
        self.doc = ws.open(wl.make_test_copy(proj, "_place_parts_template"), read_only=True)
        self.st = proj.styles(self.doc)

    def _caption(self, style: str, sample: str):
        for p in self.doc.Paragraphs:
            if wl.style_name(p) == style and p.Range.Fields.Count >= 2 and sample in wl.para_text(p):
                return p
        raise RuntimeError(f"no caption {sample!r} in style {style!r} in the template")

    def copy_caption(self, doc, i: int, kind: str) -> None:
        prof = self.proj.profile
        style = self.st.figure_caption if kind == "figure" else self.st.table_caption
        src = self._caption(style, prof.need(f"captions.{kind}.sample"))
        tgt = doc.Range(doc.Paragraphs(i).Range.Start, doc.Paragraphs(i).Range.Start)
        tgt.FormattedText = wl.content_range(src).FormattedText

    def sample_table(self):
        first = self.proj.profile.need("captions.sample_table_first_cell")
        for t in self.doc.Tables:
            cell = t.Cell(1, 1).Range.Paragraphs(1)
            before = self.doc.Range(t.Range.Start - 1, t.Range.Start - 1).Paragraphs(1)
            if (wl.style_name(cell) == self.st.table_header and wl.para_text(cell).strip() == first
                    and wl.style_name(before) == self.st.table_caption):
                return t
        raise RuntimeError("no chapter sample table found in the template")

    def close(self) -> None:
        self.ws.close(self.doc)


def set_caption_text(doc, i: int, caption: str) -> None:
    """Replace the copied caption's text after 'Figure N-M. ' with ours."""
    p = doc.Paragraphs(i)
    last_field = p.Range.Fields(p.Range.Fields.Count)
    after = last_field.Result.End + 1          # just past the SEQ field
    old = doc.Range(after, p.Range.End - 1).Text
    if not old.startswith(". "):
        raise RuntimeError(f"unexpected caption text after the number: {old!r}")
    doc.Range(after + 2, p.Range.End - 1).Text = caption
    p.Range.HighlightColorIndex = 0


def para_index(doc, start: int) -> int:
    """1-based index in doc.Paragraphs of the paragraph that starts at `start`."""
    i = doc.Range(0, start).Paragraphs.Count + 1 if start > 0 else 1
    for j in (i - 1, i, i + 1):  # Range.Paragraphs may or may not count a paragraph ending at `start`
        if 1 <= j <= doc.Paragraphs.Count and doc.Paragraphs(j).Range.Start == start:
            return j
    raise RuntimeError(f"no paragraph starts at position {start}")


def text_width(doc, pos: int) -> float:
    ps = doc.Range(pos, pos).Sections(1).PageSetup
    return ps.PageWidth - ps.LeftMargin - ps.RightMargin - ps.Gutter


def insert_table(proj: Project, parts: TemplateParts, doc, i: int, block: dict, xrefs: list) -> int:
    """Put a copy of the template's chapter sample table at (empty) paragraph i,
    resize it to the block's rows and columns, fill it, and return the index of
    the empty paragraph that follows the table."""
    st = proj.styles(doc)
    start = doc.Paragraphs(i).Range.Start
    doc.Range(start, start).FormattedText = parts.sample_table().Range.FormattedText
    t = next((tt for tt in doc.Tables if tt.Range.Start == start), None)
    if t is None:
        raise RuntimeError("the copied table was not found where it was inserted")
    rows, cols = len(block["rows"]), len(block["rows"][0])
    while t.Columns.Count > cols:
        t.Columns(t.Columns.Count).Delete()
    while t.Columns.Count < cols:
        t.Columns.Add()
    while t.Rows.Count > rows:
        t.Rows(t.Rows.Count).Delete()
    while t.Rows.Count < rows:
        t.Rows.Add()
    shares = block["widths"] or [1.0] * cols
    total = sum(shares)
    width = text_width(doc, start)
    for c in range(1, cols + 1):
        t.Columns(c).Width = round(width * shares[c - 1] / total, 2)
    # The sample's rows may have an exact height, which cuts off longer cells.
    # Keep that height as a minimum and let rows grow with their text.
    for r in range(1, rows + 1):
        row = t.Rows(r)
        if row.HeightRule == WD_ROW_HEIGHT_EXACTLY:
            row.HeightRule = WD_ROW_HEIGHT_AT_LEAST
    # Fill from the last cell backwards, so that positions of earlier cells do not move.
    for r in range(rows, 0, -1):
        for c in range(cols, 0, -1):
            cell = t.Cell(r, c)
            cell.Range.Text = ""
            set_style(cell.Range.Paragraphs(1), st.table_header if r == 1 else st.table_cell)
            fill_at(proj, doc, cell.Range.Start, block["rows"][r - 1][c - 1], xrefs)
            cell.Range.HighlightColorIndex = 0
    t = next(tt for tt in doc.Tables if tt.Range.Start == start)
    wl.apply_table_settings(t, proj.report)
    j = para_index(doc, t.Range.End)
    if wl.para_text(doc.Paragraphs(j)) != "":
        raise RuntimeError(f"expected an empty paragraph after the table, found {wl.para_text(doc.Paragraphs(j))[:60]!r}")
    return j


def update_abbreviations(proj: Project, doc, new: dict[str, str]) -> list[str]:
    """Merge `new` into the list of symbols and abbreviations: one body paragraph
    per entry, in the profile's format, sorted. The template's instruction line is
    replaced in place by the first entry."""
    prof = proj.profile
    st = proj.styles(doc)
    title = prof.need("lists.abbreviations_title").strip().upper()
    placeholder = prof.get("lists.abbreviations_placeholder", "")
    fmt = prof.get("lists.abbreviations_format", "{abbr}: {meaning}")
    sep = fmt.replace("{abbr}", "\0").replace("{meaning}", "\0").split("\0")[1]
    sub = next((i for i, p in enumerate(doc.Paragraphs, start=1)
                if wl.style_name(p) == st.unnumbered_title and wl.para_text(p).strip().upper() == title), None)
    if sub is None:
        raise RuntimeError(f"the title {title!r} was not found")
    idx, i = [], sub + 1
    while wl.para_text(doc.Paragraphs(i)).strip("\x0c ") != "":
        idx.append(i)
        i += 1
    if not idx:
        raise RuntimeError("no paragraph under the abbreviations title to start from")
    entries = {}
    for i in idx:
        t = wl.para_text(doc.Paragraphs(i)).strip()
        if placeholder and t.startswith(placeholder):
            continue
        k, s, v = t.partition(sep)
        if not s:
            raise RuntimeError(f"unexpected line in the abbreviations list: {t!r}")
        entries[k] = v
    entries.update(new)
    keys = sorted(entries, key=lambda k: (k.casefold(), k))
    for i in reversed(idx[1:]):
        doc.Paragraphs(i).Range.Delete()
    first = idx[0]
    p = doc.Paragraphs(first)
    p.Style = st.body
    p.Reset()
    wl.content_range(p).Text = fmt.format(abbr=keys[0], meaning=entries[keys[0]])
    p.Range.Font.Reset()
    p.Range.HighlightColorIndex = 0
    cur = first
    for k in keys[1:]:
        cur = new_paragraph_after(doc, cur, st.body)
        doc.Range(doc.Paragraphs(cur).Range.Start, doc.Paragraphs(cur).Range.Start).InsertAfter(
            fmt.format(abbr=k, meaning=entries[k]))
    return keys


def caption_number(item: str, label: str) -> str | None:
    """'Figure 1\\x1e1. Text' or 'Table 2.1. Text' -> '1-1' / '2-1' (None if not that label)."""
    t = item.replace("‎", "").replace("\x1e", "-").replace("‑", "-").strip()
    m = re.match(rf"{re.escape(label)}\s*([0-9A-Z]+)[-.]([0-9]+)\.", t)
    return f"{m.group(1)}-{m.group(2)}" if m else None


def resolve_xrefs(proj: Project, doc, xrefs: list, headings: dict, figures: dict) -> None:
    """Turn the placeholders into Word cross-references. Targets may be in any chapter."""
    fig = proj.profile.get("captions.figure.label", "Figure")
    tab = proj.profile.get("captions.table.label", "Table")
    chapter_label = proj.profile.get("numbering.chapter_label", "Chapter")
    items_h = [t.strip() for t in doc.GetCrossReferenceItems(wdRefTypeHeading)]
    items_f = [t.strip() for t in doc.GetCrossReferenceItems(fig)]
    items_t = [t.strip() for t in doc.GetCrossReferenceItems(tab)]
    for tag, target in xrefs:
        kind, val = target.split(":", 1)
        if kind == "figure":
            if val in figures:
                idx = [n for n, t in enumerate(items_f, 1) if t.endswith(figures[val])]
            else:  # a figure in another chapter: match its number
                idx = [n for n, t in enumerate(items_f, 1) if caption_number(t, fig) == val]
            rtype, rkind = fig, wdOnlyLabelAndNumber
        elif kind == "table":
            idx = [n for n, t in enumerate(items_t, 1) if caption_number(t, tab) == val]
            rtype, rkind = tab, wdOnlyLabelAndNumber
        elif kind == "chapter":
            idx = [n for n, t in enumerate(items_h, 1) if t.startswith(f"{chapter_label} {val}. ")]
            rtype, rkind = wdRefTypeHeading, wdNumberFullContext
        elif val in headings:
            want = f"{val}. {headings[val]}"
            idx = [n for n, t in enumerate(items_h, 1) if t == want]
            rtype, rkind = wdRefTypeHeading, wdNumberFullContext
        else:  # a heading in another chapter: match its number
            idx = [n for n, t in enumerate(items_h, 1) if t.startswith(f"{val}. ")]
            rtype, rkind = wdRefTypeHeading, wdNumberFullContext
        if len(idx) != 1:
            raise RuntimeError(f"cross-reference target {target} matched {len(idx)} items")
        r = doc.Content
        f = r.Find
        f.ClearFormatting()
        if not f.Execute(FindText=tag, MatchCase=True, Forward=True, Wrap=0):
            raise RuntimeError(f"placeholder {tag} not found")
        r.Text = ""
        r.InsertCrossReference(ReferenceType=rtype, ReferenceKind=rkind, ReferenceItem=idx[0],
                               InsertAsHyperlink=True, IncludePosition=False)


def figure_path(proj: Project, folder: Path, file: str) -> Path:
    for base in ([proj.root] if proj.root else []) + [folder]:
        p = (base / file).resolve()
        if p.exists():
            return p
    raise FileNotFoundError(f"figure file {file!r} not found (relative to the workspace or the draft)")


def insert_blocks(proj: Project, parts: TemplateParts, doc, after: int, blocks: list[dict], xrefs: list,
                  base: Path) -> int:
    """Insert the blocks after paragraph `after` (1-based), each in its style, and
    return the index of the last paragraph written. Cross-references are left as
    placeholders in `xrefs`; resolve_xrefs() turns them into fields."""
    prof = proj.profile
    st = proj.styles(doc)
    cur = after
    reuse = None  # the empty paragraph Word leaves after a table; the next block uses it

    def next_para(style) -> int:
        nonlocal reuse
        if reuse is None:
            return new_paragraph_after(doc, cur, style)
        i, reuse = reuse, None
        set_style(doc.Paragraphs(i), style)
        return i

    for b in blocks:
        k = b["kind"]
        if k in ("h2", "h3", "h4"):
            cur = next_para(prof.style_ref(f"headings.{k[1]}"))
            doc.Range(doc.Paragraphs(cur).Range.Start, doc.Paragraphs(cur).Range.Start).InsertAfter(b["text"])
        elif k == "body":
            cur = next_para(st.body)
            fill(proj, doc, cur, b["segs"], xrefs)
        elif k == "bullet":
            cur = next_para(st.bullet)
            fill(proj, doc, cur, b["segs"], xrefs)
        elif k == "table":
            cur = next_para(st.table_caption)
            parts.copy_caption(doc, cur, "table")
            doc.Paragraphs(cur).Style = st.table_caption
            set_caption_text(doc, cur, b["caption"])
            if proj.report.get("keep_tables_whole", True):
                doc.Paragraphs(cur).KeepWithNext = True  # the caption stays with its table
            doc.Paragraphs(cur).Range.Fields.Update()
            holder = new_paragraph_after(doc, cur, st.body)
            cur = reuse = insert_table(proj, parts, doc, holder, b, xrefs)
        elif k == "figure":
            cur = next_para(st.figure)
            at = doc.Range(doc.Paragraphs(cur).Range.Start, doc.Paragraphs(cur).Range.Start)
            fpath = figure_path(proj, base, b["file"])
            pic = doc.InlineShapes.AddPicture(FileName=str(fpath),
                                              LinkToFile=False, SaveWithDocument=True, Range=at)
            pic.LockAspectRatio = -1
            pic.Width = round(text_width(doc, at.Start) * (b["width"] or proj.report.get("figure_width", 0.95)), 1)
            from figures import alt_text   # the sidecar's description (D54), else the caption
            pic.AlternativeText = alt_text(fpath) or b["caption"]
            cur = new_paragraph_after(doc, cur, st.figure_caption)
            parts.copy_caption(doc, cur, "figure")
            doc.Paragraphs(cur).Style = st.figure_caption
            set_caption_text(doc, cur, b["caption"])
            doc.Paragraphs(cur).Range.Fields.Update()
    return cur


def place(proj: Project, doc_path: Path, draft: Path, chapter: int, visible: bool,
          replace_placed: bool = False) -> None:
    prof = proj.profile
    tok = token_re(prof.get("numbering.chapter_label", "Chapter"), prof.get("captions.figure.label", "Figure"),
                   prof.get("captions.table.label", "Table"))
    blocks = parse_draft(draft, tok)
    headings = {b["number"]: b["text"] for b in blocks if b["kind"].startswith("h")}
    figures = {b["id"]: b["caption"] for b in blocks if b["kind"] == "figure"}
    with wl.edit(proj, doc_path, visible=visible) as (ws, doc):
        if not replace_placed:
            check_still_template(proj, ws, doc, chapter)
        parts = TemplateParts(proj, ws)
        h, nxt = chapter_bounds(proj, doc, chapter)
        clear_chapter(doc, h, nxt, prof.style_ref("normal"))
        xrefs = []
        insert_blocks(proj, parts, doc, h, blocks, xrefs, draft.parent)
        parts.close()
        resolve_xrefs(proj, doc, xrefs, headings, figures)
        order = refs.sync_references(proj, doc)
        abbr = parse_abbreviations(draft)
        listed = update_abbreviations(proj, doc, abbr) if abbr else []
        wl.update_all(doc)
        for ln in refs.sort_citations(proj, doc, ws.word):
            print(f"[place] sorted citation group: {ln}")
        if refs.unsorted_groups(proj, doc):
            raise RuntimeError("a citation group is still out of order; not saving")
        res = wl.update_all(doc)
        print(f"[place] {len(blocks)} blocks, {len(xrefs)} cross-references, {len(order)} references, "
              f"abbreviations list: {', '.join(listed) or '-'}")
        h, nxt = chapter_bounds(proj, doc, chapter)
        lo, hi = doc.Paragraphs(h).Range.Start, doc.Paragraphs(nxt).Range.Start
        mine = [e for e in res["errors"] if e["story"] != 1 or lo <= e["start"] < hi]
        others = [e for e in res["errors"] if e not in mine]
        for e in others:
            print(f"  note: 'Error!' outside Chapter {chapter} (not from this placement): {{{e['code']}}}")
        if mine:
            for e in mine:
                print(f"  Error! field: {{{e['code']}}}")
            raise RuntimeError(f"'Error!' fields in Chapter {chapter} after placing; not saving")


def dry_run(proj: Project, draft: Path) -> int:
    """Parse the draft without Word: list its blocks and abbreviations, and the
    cited keys that are not in the workspace's .bib (exit code 1 if any)."""
    prof = proj.profile
    tok = token_re(prof.get("numbering.chapter_label", "Chapter"), prof.get("captions.figure.label", "Figure"),
                   prof.get("captions.table.label", "Table"))
    missing = set()
    for b in parse_draft(draft, tok):
        segs = b.get("segs") or [s for row in b.get("rows", []) for c in row for s in c]
        missing |= {v for k, v in segs if k == "cite" and v not in proj.bib()}
        if b["kind"] == "table":
            print(f"table   {b['id']}: {len(b['rows'])} rows x {len(b['rows'][0])} columns, "
                  f"widths {b['widths'] or 'equal'}, caption {b['caption']!r}")
            for row in b["rows"]:
                print("        | " + " | ".join(
                    "".join(v if k == "text" else f"<{k}:{v}>" for k, v in c)[:38] for c in row))
        elif "segs" in b:
            s = "".join(v if k == "text" else f"<{k}:{v}>" for k, v in b["segs"])
            print(f"{b['kind']:7} {s[:110]}")
        else:
            print(f"{b['kind']:7} {b}")
    abbr = parse_abbreviations(draft)
    print(f"abbreviations: {', '.join(abbr) or '-'}")
    if missing:
        print(f"NOT IN THE BIB: {', '.join(sorted(missing))}")
        return 1
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("doc")
    ap.add_argument("draft")
    ap.add_argument("--chapter", type=int, required=True)
    ap.add_argument("--workspace", type=Path)
    ap.add_argument("--hidden", action="store_true")
    ap.add_argument("--replace-placed", action="store_true",
                    help="replace a chapter that was already placed (Word is its master: test copy first)")
    ap.add_argument("--dry-run", action="store_true", help="only parse the draft and list the blocks")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    proj = workspace.load(a.workspace)
    if a.dry_run:
        return dry_run(proj, Path(a.draft))
    place(proj, Path(a.doc).resolve(), Path(a.draft).resolve(), a.chapter, not a.hidden, a.replace_placed)
    return 0


if __name__ == "__main__":
    sys.exit(main())
