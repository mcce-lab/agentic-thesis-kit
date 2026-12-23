"""Change a written report in place: the answer to a supervisor's notes (`word.py revise`).

Once a chapter is in Word, Word is its master, so notes on it are answered by small edits
in the report itself, never by placing the chapter again. The edits are written in one
YAML file, read by the students first, then applied together:

  - id: C1                          # the comment or rule it answers (word.py comments; rules/)
    why: grammar
    find: The method are fast enough                # text of one paragraph, found exactly once
    with: The method is fast enough
  - id: C3
    find: Attacks grow each year.
    in: "1.1"                       # only in this chapter or section, when the text repeats
    with: Attacks on smart homes grew by 124% in 2023 [@neto2023ciciot2023].
  - insert after: The autoencoder learns normal traffic only.     # a paragraph that holds this text
    text: |
      A new paragraph, in the draft format, as [XREF: Figure 3-1] shows.

      - a bullet
      ### 3.1.2 A New Section
  - find: This sentence is not needed.               # only these words go; the paragraph stays
    with:
  - delete: Older datasets are smaller.             # the whole paragraph, by its whole text
  - delete: A long paragraph starts                  # or by some of its words, if the file says so
    whole paragraph: yes
  - delete: The first of several starts so
    to: The last one to go starts so                 # every paragraph from the first to this one
  - style: Machine Learning         # the paragraph that holds this text
    as: heading 2                   # body, bullet, heading 2..4, figure
  - picture: Figure 3-1             # the figure with this number gets a new picture, same width
    file: drafts/figures/network.png
  - done: C4                        # a comment answered without an edit, or by another one
    why: we keep the title; the template fixes it

`find` may name a citation by its key too, since its number moves when others are added.
`with` and `text` take the draft format's markers: [@key] cites a source from the
bib, [XREF: Figure 3-1], [XREF: Table 3-1], [XREF: 3.2] and Chapter [XREF: 4] refer to
other parts (by the numbers they have after the edits). A citation or number that is the
same in `find` and `with` stays as it is in Word.

Write the text as it is: a value needs no quotes, whatever marks it holds. Several paragraphs
go after `text: |`, indented by four spaces. A comment (#) needs two spaces before it.

Every edit is checked before anything changes: each text must be found exactly once. Only
the words that differ are changed, so italics, comments and citations around them stay.
Then the reference list, the numbers, the contents and the lists are brought up to date,
and the report is saved only if every edited paragraph reads as asked and no other
paragraph changed. The comments named by `id` or `done` are marked as resolved.

The parts that need no Word (reading the file, the word-by-word difference) are tested in
tests/test_edits.py.
"""
from __future__ import annotations

import datetime as dt
import difflib
import json
import re
from contextlib import contextmanager
from pathlib import Path

import yaml

import bib as bibmod
import docmap
import refs
import wordlib as wl

KINDS = {"find": {"with"}, "insert after": {"text"}, "insert before": {"text"}, "delete": set(),
         "style": {"as"}, "picture": {"file"}, "done": set()}
COMMON = {"id", "why", "in"}
OPTIONAL = {"delete": {"to", "whole paragraph"}, "find": {"with"}}
STYLES = ("body", "bullet", "heading 2", "heading 3", "heading 4", "figure")
COMMENT_ID = re.compile(r"\bC(\d+)\b")


class EditError(ValueError):
    """The edits file, or an edit in it, cannot be used; nothing was changed."""


# --------------------------------------------------------------------------
# Reading the file (no Word)
# --------------------------------------------------------------------------
NAMES = sorted({*KINDS, *COMMON, *(x for v in (*KINDS.values(), *OPTIONAL.values()) for x in v)}, key=len, reverse=True)
NAMED = re.compile(rf"^(\s*(?:-\s+)?)({'|'.join(n.replace(' ', '[ _]') for n in NAMES)})\s*:(?:[ \t]+(.*?))?[ \t]*$")
QUOTED = re.compile(r"""^("(?:[^"\\]|\\.)*"|'(?:[^']|'')*')(?:\s+#.*)?$""")


def plain(text: str) -> str:
    """The file with every value quoted, so that a thesis's own words can be written as they
    are: YAML would stop at the colon of `[XREF: Table 3-1]`, read `[1] shows` as a list and
    3.10 as a number. Values already in quotes, and blocks after `|`, stay. A comment after a
    value needs two spaces before its `#`."""
    out: list[str] = []
    lines = text.replace("\t", "    ").splitlines()
    i = 0
    while i < len(lines):
        ln = lines[i]
        i += 1
        m = NAMED.match(ln)
        if not m:
            out.append(ln)
            continue
        head, name, value = m.group(1), m.group(2), (m.group(3) or "")
        deep = len(head)                                   # the column the names stand in
        if re.match(r"^[|>][+-]?\d*\s*(#.*)?$", value):    # a block: its lines are text already
            out.append(ln)
            while i < len(lines) and (not lines[i].strip() or len(lines[i]) - len(lines[i].lstrip()) > deep):
                out.append(lines[i])
                i += 1
            continue
        if QUOTED.match(value) or value.startswith("#"):
            out.append(ln)
            continue
        value = re.sub(r"\s{2,}#.*$", "", value).strip()
        while i < len(lines) and lines[i].strip() and not NAMED.match(lines[i]) \
                and len(lines[i]) - len(lines[i].lstrip()) > deep:            # the text goes on
            value += " " + re.sub(r"\s{2,}#.*$", "", lines[i]).strip()
            i += 1
        out.append(f"{head}{name}: {json.dumps(value, ensure_ascii=False)}" if value else f"{head}{name}:")
    return "\n".join(out) + "\n"


def load(path: Path) -> list[dict]:
    """The edits of a file, each with its kind; EditError lists every problem at once."""
    try:
        data = yaml.safe_load(plain(path.read_text(encoding="utf-8-sig")))
    except yaml.YAMLError as e:
        mark = getattr(e, "problem_mark", None)
        raise EditError(f"{path.name} cannot be read" + (f", near line {mark.line + 1}" if mark else "")
                        + f": {getattr(e, 'problem', None) or e}. Each edit starts with '- ', and its other lines are "
                          "indented by two spaces") from None
    if isinstance(data, dict):
        data = data.get("edits")
    if not isinstance(data, list) or not data:
        raise EditError(f"{path.name} holds no list of edits")
    out, bad = [], []
    for n, e in enumerate(data, 1):
        if not isinstance(e, dict):
            bad.append(f"edit {n}: not a list of `name: value` lines")
            continue
        e = {str(k).strip().replace("_", " "): v for k, v in e.items()}
        kinds = [k for k in KINDS if k in e]
        if len(kinds) != 1:
            bad.append(f"edit {n}: needs exactly one of {', '.join(KINDS)}" + (f" (has {', '.join(kinds)})"
                                                                              if kinds else ""))
            continue
        kind = kinds[0]
        extra = set(e) - {kind} - KINDS[kind] - OPTIONAL.get(kind, set()) - COMMON
        lack = KINDS[kind] - set(e)
        if extra:
            bad.append(f"edit {n} ({kind}): unknown {', '.join(sorted(extra))}")
        if lack:
            bad.append(f"edit {n} ({kind}): needs {', '.join(sorted(lack))}")
        if kind != "done" and not str(e[kind] or "").strip():
            bad.append(f"edit {n} ({kind}): the text to look for is empty")
        if kind == "style" and str(e.get("as")).strip().lower() not in STYLES:
            bad.append(f"edit {n}: as: {e.get('as')!r} is not one of {', '.join(STYLES)}")
        if "\n" in str(e.get("with") or "").strip():
            bad.append(f"edit {n}: `with` is one paragraph; use `insert after` for more")
        out.append({**{k: (str(v).strip() if k != "text" else str(v)) for k, v in e.items() if v is not None},
                    "n": n, "kind": kind})
    if bad:
        raise EditError("; ".join(bad))
    return out


def label(e: dict) -> str:
    return f"edit {e['n']}" + (f" [{e['id']}]" if e.get("id") else "")


def comment_ids(e: dict) -> list[int]:
    """The comments an edit answers: 'C1, C3' -> 1, 3."""
    return [int(x) for x in COMMENT_ID.findall(f"{e.get('id', '')} {e.get('done', '')}")]


TOKEN = re.compile(r"\w+|\s+|[^\w\s]")


def tokens(text: str, whole: list[str]) -> list[str]:
    """Text in words, spaces and marks; each string of `whole` (what a field shows, a
    marker) stays in one piece."""
    if not whole:
        return TOKEN.findall(text)
    def piece(w: str) -> str:              # a unit made of letters or digits is no part of a longer word
        return (r"(?<!\w)" if re.match(r"\w", w) else "") + re.escape(w) + (r"(?!\w)" if re.search(r"\w$", w) else "")
    alt = "|".join(piece(w) for w in sorted(set(whole), key=len, reverse=True))
    return re.findall(rf"{alt}|{TOKEN.pattern}", text)


def line_tokens(line: docmap.Line, a: int, b: int) -> list[tuple[str, int, int]]:
    """(text, first offset, last offset + 1) of each word, mark or field between two
    offsets of a line. A field is one piece."""
    out, i = [], a
    while i < b:
        w = line.owner[i]
        j = i + 1
        if w >= 0:
            while j < b and line.owner[j] == w:
                j += 1
            out.append((docmap.flat(line.text[i:j]), i, j))
        else:
            while j < b and line.owner[j] < 0:
                j += 1
            k = i
            for t in TOKEN.findall(line.text[i:j]):
                out.append((docmap.flat(t), k, k + len(t)))
                k += len(t)
        i = j
    return out


MARKER = r"\[@[^\]]+\]|\bChapter \[XREF: \d+\]|\[XREF: [^\]]+\]"


def use_label(chapter_label: str) -> None:
    """Take the word for a chapter from the template ('Chapter [XREF: 4]' is one marker)."""
    global MARKER
    MARKER = rf"\[@[^\]]+\]|\b{re.escape(chapter_label)} \[XREF: \d+\]|\[XREF: [^\]]+\]"


def changes(line: docmap.Line, a: int, b: int, new: str, keys: dict[str, str]) -> list[tuple[int, int, str]]:
    """What to replace between two offsets of a line so that it reads `new`: (first offset,
    last offset + 1, new text), in order. `keys` maps the bookmark of a citation field to
    its bib key, so that `[@key]` in `new` matches the citation that is already there."""
    old = line_tokens(line, a, b)
    shown = {}
    for t, i, _ in old:
        if line.owner[i] >= 0:
            f = line.fields[line.owner[i]]
            shown[t] = t
            if f.bookmark.lower() in keys:
                shown[f"[@{keys[f.bookmark.lower()]}]"] = t
    # the new text in pieces: (as compared, as written). What a field shows matches that
    # field; a marker that is new stays in one piece
    whole = [m.group(0) for m in re.finditer(MARKER, new)] + [k for k in shown if k]
    pieces = [(shown.get(docmap.flat(t), docmap.flat(t)), t) for t in tokens(new, whole)]
    sm = difflib.SequenceMatcher(None, [t for t, _, _ in old], [c for c, _ in pieces], autojunk=False)
    out = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        first = old[i1][1] if i1 < len(old) else b
        last = old[i2 - 1][2] if i2 > i1 else first
        put = "".join(t for _, t in pieces[j1:j2])
        if out and first - out[-1][1] <= 1 and not any(line.owner[k] >= 0 for k in range(out[-1][1], first)):
            p = out[-1]                       # changes one character apart become one
            out[-1] = (p[0], last, p[2] + line.text[p[1]:first] + put)
        else:
            out.append((first, last, put))
    return out


# --------------------------------------------------------------------------
# Finding each edit's place
# --------------------------------------------------------------------------
def in_section(outline: docmap.Outline, line: docmap.Line, where: str) -> bool:
    """Is a line in chapter '3', section '3.1' (its subsections too) or a front-matter
    part named by its title ('ABSTRACT')?"""
    h = outline.head(line.start)
    want = re.sub(r"^(chapter|section)\s+", "", str(where).strip(), flags=re.I).rstrip(".")
    if h is None:
        return want.lower() == "title page"
    if re.fullmatch(r"\d+", want):
        return outline.chapter(line.start) == int(want)
    num = h.number.rstrip(".")
    return num == want or num.startswith(want + ".") or h.shown.lower() == want.lower()


def without(line: docmap.Line, a: int, b: int) -> tuple[int, int]:
    """The words between two offsets with one space beside them, so that taking them out
    leaves no double space and none at the paragraph's end."""
    if a and line.text[a - 1] == " " and line.owner[a - 1] < 0:
        return a - 1, b
    if b < len(line.text) and line.text[b] == " " and line.owner[b] < 0:
        return a, b + 1
    return a, b


def is_whole(line: docmap.Line, a: int, b: int) -> bool:
    """Do two offsets hold the whole paragraph, apart from marks and spaces at its ends?"""
    return not re.search(r"\w", line.text[:a] + line.text[b:])


def locate(lines: list[docmap.Line], outline: docmap.Outline, text: str, where: str | None,
           generated: set[str], paragraph: bool = False) -> tuple[docmap.Line, int, int]:
    """The one place a text occurs. The contents and the lists are never looked at. With
    `paragraph` (the edit is about a paragraph, not about words), a paragraph whose whole
    text it is, such as a heading, comes before the ones that only hold it, in capitals or
    not. The reference list counts only when the text is nowhere else."""
    pool = [ln for ln in lines if ln.style not in generated and (where is None or in_section(outline, ln, where))]
    if where is not None and not pool:
        raise EditError(f"no chapter or section {where!r}")
    refs_at = outline.references.start if outline.references is not None else None
    if paragraph:
        whole = [(ln, a, b) for ln in pool for a, b in ln.find(text, True) if is_whole(ln, a, b)]
        if len(whole) == 1:
            return whole[0]
    for ignore in (False, True):
        hits = [(ln, a, b) for ln in pool for a, b in ln.find(text, ignore)]
        if len(hits) > 1 and refs_at is not None:
            hits = [h for h in hits if h[0].start < refs_at] or hits
        if len(hits) == 1:
            return hits[0]
        if hits:
            places = "; ".join(f"para {ln.index} in {outline.where(ln.start)}" for ln, _, _ in hits[:5])
            raise EditError(f"{text[:60]!r} occurs {len(hits)} times ({places}): use a longer text, or `in:`")
    words = set(re.findall(r"\w+", docmap.tidy(text).lower()))
    best, score = None, 0.0
    for ln in pool:                       # the paragraph that shares the most words with it
        mine = set(re.findall(r"\w+", ln.shown.lower()))
        share = len(words & mine) / len(words) if words else 0
        if share > score:
            best, score = ln, share
    raise EditError(f"{text[:60]!r} was not found" + (f"; the nearest is para {best.index}: {best.shown[:160]!r}"
                                                      if best and score >= 0.5 else ""))


# --------------------------------------------------------------------------
# Applying
# --------------------------------------------------------------------------
def _shown_plain(line: docmap.Line) -> str:
    """A line's text with everything that Word makes (a number, a citation) as '#'."""
    return docmap.tidy(_piece(line, 0, len(line.text)).replace("\0", "#"))


def _apply_change(proj, doc, line: docmap.Line, a: int, b: int, put: str, tok, xrefs: list) -> None:
    """Replace the characters a..b of a line with `put`, keeping comment marks."""
    import place_draft
    segs = place_draft.segments(put, tok) if put else []
    if b > a:
        spans, i = [], a                           # runs of neighbouring positions; a comment's mark parts them
        while i < b:
            j = i
            if line.owner[i] >= 0:
                f = line.fields[line.owner[i]]
                while j < b and line.owner[j] == line.owner[i]:
                    j += 1
                spans.append((f.start, f.end))
            else:
                j = i + 1
                while j < b and line.owner[j] < 0 and line.pos[j] == line.pos[j - 1] + 1:
                    j += 1
                spans.append((line.pos[i], line.pos[j - 1] + 1))
            i = j
        # The new text goes in right after the first character (or field) it replaces, and the
        # old text goes after that: so it takes the look of the words it replaces, and a
        # comment on exactly these words keeps its place.
        s0, e0 = spans[0]
        text_first = line.owner[a] < 0
        at = s0 + 1 if text_first else e0
        end = place_draft.fill_at(proj, doc, at, segs, xrefs) if segs else at
        if end > at:
            doc.Range(at, end).HighlightColorIndex = wl.wdNoHighlight
        for s, e in reversed(spans[1:]):
            doc.Range(s + end - at, e + end - at).Delete()
        if text_first and e0 > s0 + 1:
            doc.Range(end, e0 + end - at).Delete()
        doc.Range(s0, s0 + 1 if text_first else e0).Delete()
        return
    else:
        at = line.pos[a] if a < len(line.pos) else (line.pos[-1] + 1 if line.pos else line.start)
        if a and a < len(line.pos) and line.owner[a - 1] < 0:
            at = line.pos[a - 1] + 1               # right after the word before it, with its look
        if a and line.owner[a - 1] >= 0:
            at = line.fields[line.owner[a - 1]].end
    end = place_draft.fill_at(proj, doc, at, segs, xrefs)
    if end > at:
        doc.Range(at, end).HighlightColorIndex = wl.wdNoHighlight


@contextmanager
def bookmarks_kept(doc, start: int):
    """Keep the bookmarks that begin at this position on their own words while paragraphs are
    put in before them. A cross-reference finds its caption or heading by such a bookmark, and
    Word would stretch it over the new text, so that the reference would show that text."""
    if start >= doc.Content.End:
        yield
        return
    p = doc.Range(start, start).Paragraphs(1).Range
    marks = p.Bookmarks
    marks.ShowHidden = True
    kept = [(b.Name, b.End - start) for b in marks if b.Start == start]
    rest = doc.Content.End - start                 # what follows does not change, so it is the same distance
    yield                                          # from the document's end afterwards
    now = doc.Content.End - rest
    for name, length in kept:
        doc.Bookmarks.Add(name, doc.Range(now, now + length))


def _insert(proj, parts, doc, at: int, blocks: list[dict], xrefs: list, folder: Path) -> None:
    """Put blocks after paragraph `at`. Word leaves an empty paragraph after a new table; when
    the table comes last and text follows, it goes."""
    import place_draft
    last = place_draft.insert_blocks(proj, parts, doc, at, blocks, xrefs, folder)
    if blocks[-1]["kind"] == "table" and last < doc.Paragraphs.Count:
        p = doc.Paragraphs(last)
        if not wl.para_text(p).strip() and not doc.Paragraphs(last + 1).Range.Information(wl.wdWithInTable):
            p.Range.Delete()


def _ends_with_break(doc, r) -> bool:
    """Does a paragraph's range end with a page break (just before its mark)?"""
    return r.End - r.Start >= 2 and doc.Range(r.End - 2, r.End - 1).Text == "\x0c"


def _break_before(doc, line: docmap.Line, style_normal) -> None:
    """A paragraph that ends with a page break: put the break in a paragraph of its own,
    so that what is inserted after the text stays before the break."""
    r = doc.Paragraphs(line.index).Range
    if _ends_with_break(doc, r) and (r.Text or "").strip("\x0c\r "):
        doc.Range(r.End - 2, r.End - 2).InsertBefore("\r")
        p = doc.Paragraphs(line.index + 1)
        p.Style = style_normal
        p.Reset()


def _picture(proj, doc, line: docmap.Line, lines: list[docmap.Line], file: Path) -> None:
    """Put a new picture in place of the one above (or below) a figure's caption."""
    for i in (line.index - 1, line.index + 1, line.index):
        if not 1 <= i <= len(lines):
            continue
        shapes = doc.Paragraphs(i).Range.InlineShapes
        if shapes.Count:
            old = shapes(1)
            width, alt = old.Width, old.AlternativeText
            at = old.Range.Start
            old.Delete()
            pic = doc.InlineShapes.AddPicture(FileName=str(file), LinkToFile=False, SaveWithDocument=True,
                                              Range=doc.Range(at, at))
            pic.LockAspectRatio = -1
            pic.Width = width
            from figures import alt_text
            pic.AlternativeText = alt_text(file) or alt
            return
    raise EditError(f"no picture next to the caption {line.shown[:60]!r} (a floating picture? set it to "
                    "'In line with text' in Word)")


def prepare(proj, doc, edits: list[dict], base: Path) -> tuple[list[docmap.Line], docmap.Outline, list[dict], bool]:
    """Find every edit's place, and refuse everything if one is missing or overlaps another.
    The last value says whether the reference list is the kit's own, to be kept in step."""
    import place_draft
    st = proj.styles(doc)
    use_label(proj.profile.get("numbering.chapter_label", "Chapter"))
    fields = docmap.read_fields(doc)
    lines = docmap.read_lines(proj, doc, fields)
    outline = docmap.Outline(proj, lines, st)
    by_bm = {bibmod.bookmark_name(k).lower(): k for k in proj.bib()}
    prof = proj.profile
    tok = place_draft.token_re(prof.get("numbering.chapter_label", "Chapter"),
                               prof.get("captions.figure.label", "Figure"), prof.get("captions.table.label", "Table"))
    labels = docmap.labels_of(proj)
    n_comments = doc.Comments.Count
    live = any(f.bookmark.lower().startswith(bibmod.BOOKMARK_PREFIX) for f in fields)
    typed = [f"{c['text']} in para {ln.index}" for ln in lines
             if ln.start < outline.limit and not ln.level and ln.style not in st.generated
             for c in docmap.typed_citations(ln)]
    numbers = {by_bm[f.bookmark.lower()]: f.shown.strip() for f in fields if f.bookmark.lower() in by_bm}

    def now_shown(text: str) -> str:
        """A text to look for may name a citation by its key: [@key] -> the number it has now."""
        return re.sub(r"\[@([^\]]+)\]", lambda m: numbers.get(m.group(1), m.group(0)), text)

    bad, todo = [], []
    for e in edits:
        try:
            x = dict(e)
            for c in comment_ids(e):
                if c > n_comments:
                    raise EditError(f"there is no comment C{c} (the report has {n_comments})")
            for t in (e.get("with", ""), e.get("text", "")):
                if re.search(r"\[\[|\]\(http", t):
                    raise EditError("write plain text and the draft format's markers, not Markdown links")
                for k in re.findall(r"\[@([^\]]+)\]", t):
                    if k not in proj.bib():
                        raise EditError(f"[@{k}] is not in {proj.paths['bib'].name}; add the source first")
                    if typed:
                        raise EditError(f"{len(typed)} citation(s) are typed numbers ({'; '.join(typed[:3])}), and a "
                                        "new one would renumber the list: make them Word's own first (word.py link)")
                if live and any(m["numbers"] for m in docmap.typed_citations(
                        docmap.build_line([(0, re.sub(MARKER, "#", t), -1)], index=0, start=0, end=0))):
                    if e["kind"] != "find":
                        raise EditError("a citation number is typed; write [@key]")
                if re.search(r"\[AUTHORS:", t):
                    raise EditError("an [AUTHORS: ...] place is still open; the students fill it first")
            if e["kind"] == "done":
                if not comment_ids(e):
                    raise EditError(f"done: {e['done']!r} names no comment (C1, C2, ...)")
                todo.append(x)
                continue
            if e["kind"] == "picture":
                want = docmap.typed_caption(e["picture"] + " x", labels)
                hits = [ln for ln in lines if ln.style in st.captions and want
                        and (c := docmap.typed_caption(ln.text, labels)) and (c["kind"], c["id"]) ==
                        (want["kind"], want["id"])]
                if len(hits) != 1:
                    raise EditError(f"{e['picture']!r} matches {len(hits)} captions")
                x["line"] = hits[0]
                x["path"] = place_draft.figure_path(proj, base, e["file"])
                todo.append(x)
                continue
            ln, a, b = locate(lines, outline, now_shown(e[e["kind"]]), e.get("in"), st.generated,
                              paragraph=e["kind"] != "find")
            x.update(line=ln, a=a, b=b)
            if outline.references is not None and ln.start > outline.references.start and ln.style == st.reference:
                raise EditError("the reference list is written from the bib: correct the entry there, then "
                                "word.py sync-refs")
            if e["kind"] == "find":
                if not ln.exact:
                    raise EditError(f"para {ln.index} holds something Word counts differently (an equation?); "
                                    "change it in Word by hand")
                if not e.get("with"):
                    a, b = without(ln, a, b)
                    x.update(a=a, b=b)
                x["changes"] = changes(ln, a, b, place_draft.typographic(e.get("with", "")), by_bm)
                for p, q, put in x["changes"]:
                    new_typed = [c for c in docmap.typed_citations(docmap.build_line(
                        [(0, re.sub(MARKER, "#", put), -1)], index=0, start=0, end=0))]
                    if live and new_typed:
                        raise EditError(f"{new_typed[0]['text']} is a typed citation; write [@key]")
                    for k in {ln.owner[i] for i in range(p, q) if ln.owner[i] >= 0}:
                        f = ln.fields[k]
                        if [i for i in range(len(ln.owner)) if ln.owner[i] == k and not p <= i < q]:
                            raise EditError(f"the edit cuts through {docmap.tidy(f.shown)!r}, which Word makes")
                        if f.code == docmap.MATH:
                            raise EditError(f"the edit would delete the equation {docmap.plain_letters(f.shown)!r}: "
                                            "leave it in `with` as it is, or change it in Word")
                        if re.search(r"\bSEQ\b|\bSTYLEREF\b", f.code):
                            raise EditError("the edit would delete a caption's number, which Word makes; change "
                                            "only the caption's words")
                whole = ln.text[:a] + e.get("with", "") + ln.text[b:]
                if not docmap.tidy(whole):
                    raise EditError("the paragraph would be empty; use `delete`")
            elif e["kind"].startswith("insert"):
                if ln.table:
                    raise EditError("the text is in a table; anchor on the paragraph after it")
                if e["kind"] == "insert before" and ln.style == st.headings[0]:
                    raise EditError("nothing goes before a chapter title; anchor on the last paragraph of the "
                                    "chapter before it")
                x["blocks"] = place_draft.parse_lines(e["text"].splitlines(), tok)
                if not x["blocks"]:
                    raise EditError("nothing to insert")
                for blk in x["blocks"]:
                    if blk["kind"] == "figure":
                        place_draft.figure_path(proj, base, blk["file"])
            elif e["kind"] == "delete":
                x["last"] = ln
                if not e.get("to") and not is_whole(ln, a, b) and str(e.get("whole paragraph")).lower() not in (
                        "yes", "true"):
                    raise EditError(f"these words are only a part of para {ln.index} ({ln.shown[:60]!r}...). To take out "
                                    "only them, use `find:` with an empty `with:`. To delete the whole paragraph, add "
                                    "`whole paragraph: yes`")
                if e.get("to"):
                    x["last"], _, _ = locate(lines, outline, now_shown(e["to"]), e.get("in"), st.generated,
                                             paragraph=True)
                    if x["last"].index < ln.index:
                        raise EditError("`to` comes before the first paragraph to delete")
                if ln.table or x["last"].table:
                    raise EditError("the text is in a table; change the table in Word")
                if any(lines[i - 1].style == st.headings[0] for i in range(ln.index, x["last"].index + 1)):
                    raise EditError("a chapter title is fixed by the template; it cannot be deleted")
            elif e["kind"] == "style" and ln.table:
                raise EditError("the text is in a table; `word.py tidy` sets the cells' styles")
            todo.append(x)
        except (EditError, ValueError, FileNotFoundError) as err:
            bad.append(f"{label(e)}: {err}")
    # two edits must not touch the same words
    spans = sorted((x["line"].index, p, q, x) for x in todo if x["kind"] == "find" for p, q, _ in x["changes"])
    for (i1, _, q1, x1), (i2, p2, _, x2) in zip(spans, spans[1:]):
        if i1 == i2 and p2 < q1 and x1 is not x2:
            bad.append(f"{label(x1)} and {label(x2)} change the same words")
    gone = {i for x in todo if x["kind"] == "delete" for i in range(x["line"].index, x["last"].index + 1)}
    for x in todo:
        if x["kind"] not in ("delete", "done") and x["line"].index in gone:
            bad.append(f"{label(x)} works on a paragraph that another edit deletes")
    if bad:
        raise EditError("nothing was changed:\n  " + "\n  ".join(bad))
    return lines, outline, todo, live and not typed


def describe(x: dict, outline: docmap.Outline) -> str:
    if x["kind"] == "done":
        return f"{label(x)}: marks {x['done']} as resolved" + (f" ({x['why']})" if x.get("why") else "")
    ln = x["line"]
    head = f"{label(x)}: {outline.where(ln.start)}, para {ln.index}, "
    if x["kind"] == "find":
        parts = [f"{ln.text[p:q]!r} -> {put!r}" for p, q, put in x["changes"]]
        return head + ("; ".join(parts) if parts else "already reads so")
    if x["kind"] == "delete":
        n = x["last"].index - ln.index + 1
        return head + f"delete {n} paragraph(s), from {ln.shown[:60]!r}" + (f" to {x['last'].shown[:60]!r}"
                                                                           if n > 1 else "")
    if x["kind"] == "style":
        return head + f"{ln.shown[:60]!r}: {ln.style} -> {x['as']}"
    if x["kind"] == "picture":
        return head + f"new picture {x['file']}"
    return head + f"{x['kind']} {ln.shown[:50]!r}: {len(x['blocks'])} block(s)"


def revise(proj, path: Path, file: Path, visible: bool, dry: bool, out: Path | None = None) -> int:
    """Apply an edits file to a report. See the module's docstring."""
    import linker
    import place_draft
    edits = load(file)
    prof = proj.profile
    tok = place_draft.token_re(prof.get("numbering.chapter_label", "Chapter"),
                               prof.get("captions.figure.label", "Figure"), prof.get("captions.table.label", "Table"))
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(path, read_only=dry)
        linker.refuse_open_changes(doc)
        st = proj.styles(doc)
        with linker.careful(doc, ws.word):
            lines, outline, todo, own_list = prepare(proj, doc, edits, file.parent)
            for x in todo:
                print("  " + describe(x, outline))
            if dry:
                print(f"dry run: every one of the {len(todo)} edit(s) can be applied; nothing was changed")
                return 0
            notes = {i: doc.Comments(i) for x in todo for i in comment_ids(x)}
            xrefs: list = []
            touched: set[int] = set()          # paragraphs (by their old index) whose words change
            parts = place_draft.TemplateParts(proj, ws) if any(
                b["kind"] in ("figure", "table") for x in todo for b in x.get("blocks", [])) else None
            normal = prof.style_ref("normal")

            order = {"insert after": 3, "delete": 2, "picture": 2, "style": 1, "insert before": 0}
            moves = [(x["line"].index, p, q, put, x) for x in todo if x["kind"] == "find"
                     for p, q, put in x["changes"]]
            others = sorted((x for x in todo if x["kind"] in order),
                            key=lambda x: (x["line"].index, order[x["kind"]], x["n"]), reverse=True)
            # 1. changes inside paragraphs move no paragraph, so they go first (last first)
            for i, p, q, put, x in sorted(moves, key=lambda m: (m[0], m[1], m[2]), reverse=True):
                _apply_change(proj, doc, lines[i - 1], p, q, put, tok, xrefs)
                touched.add(i)
            expect = {}
            for i in touched:
                ln = lines[i - 1]
                want, at = [], 0
                for p, q, put in sorted((p, q, put) for j, p, q, put, _ in moves if j == i):
                    want.append(_piece(ln, at, p))
                    want.append(re.sub(MARKER, "\0", place_draft.typographic(put)))
                    at = q
                want.append(_piece(ln, at, len(ln.text)))
                expect[i] = docmap.tidy("".join(want).replace("\0", "#"))
            # 2. whole paragraphs, last first, so the numbers of earlier ones stay
            before_: dict[int, int] = {}           # new paragraphs before and after an old one
            after_: dict[int, int] = {}
            removed: set[int] = set()
            styled: set[int] = set()
            for x in others:
                ln = x["line"]
                if x["kind"] == "style":
                    want = str(x["as"]).lower()
                    style = {"body": st.body, "bullet": st.bullet, "figure": st.figure}.get(want) \
                        or st.headings[int(want[-1]) - 1]
                    linker.reset_formatting(doc, ln.index, style, whole=not want.startswith("heading"))
                    styled.add(ln.index)
                elif x["kind"] == "picture":
                    _picture(proj, doc, ln, lines, x["path"])
                elif x["kind"] == "delete":
                    a = doc.Paragraphs(ln.index).Range.Start
                    last = doc.Paragraphs(x["last"].index).Range
                    if _ends_with_break(doc, last):           # keep the page break that ends the chapter
                        doc.Range(a, last.End - 2).Delete()
                        removed |= set(range(ln.index, x["last"].index))
                        styled.add(x["last"].index)
                        expect[x["last"].index] = ""
                    else:
                        doc.Range(a, last.End).Delete()
                        removed |= set(range(ln.index, x["last"].index + 1))
                else:
                    count = doc.Paragraphs.Count
                    at = ln.index
                    if x["kind"] == "insert before":
                        with bookmarks_kept(doc, doc.Paragraphs(at).Range.Start):
                            doc.Paragraphs(at).Range.InsertParagraphBefore()
                            place_draft.set_style(doc.Paragraphs(at), st.body)
                            _insert(proj, parts, doc, at, x["blocks"], xrefs, file.parent)
                            doc.Paragraphs(at).Range.Delete()
                        x["count"] = doc.Paragraphs.Count - count
                        before_[at] = before_.get(at, 0) + x["count"]
                    else:
                        _break_before(doc, ln, normal)
                        with bookmarks_kept(doc, doc.Paragraphs(at).Range.End):
                            _insert(proj, parts, doc, at, x["blocks"], xrefs, file.parent)
                        x["count"] = doc.Paragraphs.Count - count
                        after_[at] = after_.get(at, 0) + x["count"]
            if parts is not None:
                parts.close()
            # 3. numbers, references, contents
            if others:
                doc.Fields.Update()                 # new captions and headings get their numbers
            place_draft.resolve_xrefs(proj, doc, xrefs, {}, {})
            cites = own_list or any("[@" in f"{x.get('with', '')}{x.get('text', '')}" for x in todo)
            if cites:
                refs.sync_references(proj, doc)
            errors = wl.update_all(doc)["errors"]
            if cites and refs.sort_citations(proj, doc, ws.word):
                errors = wl.field_errors(doc)
            # 4. check: every edited paragraph reads as asked, every other one as before
            new = [ln for ln in docmap.read_lines(proj, doc) if ln.style not in st.generated]
            k, wrong, now = 0, [], {}
            for ln in (ln for ln in lines if ln.style not in st.generated):
                if outline.references is not None and ln.start > outline.references.start:
                    break                                    # the reference list may be written anew
                _inserted(todo, "insert before", ln.index, new, k)
                k += before_.get(ln.index, 0)
                _inserted(todo, "insert after", ln.index, new, k + (ln.index not in removed))
                if ln.index in removed:
                    k += after_.get(ln.index, 0)
                    continue
                have = new[k] if k < len(new) else None
                want = expect.get(ln.index, _shown_plain(ln))
                reads = _shown_plain(have) if have else None
                caps = have is not None and (have.level or ln.level)      # Word reads a style's capitals back
                if reads != want and not (caps and reads.casefold() == want.casefold()):
                    wrong.append(f"para {ln.index}: expected {want[:110]!r}, reads {(reads or '')[:110]!r}")
                    if len(wrong) > 5:
                        break
                elif have.style != ln.style and ln.index not in styled:
                    wrong.append(f"para {ln.index}: style {ln.style!r} became {have.style!r}")
                now[ln.index] = have
                k += 1 + after_.get(ln.index, 0)
            if wrong:
                raise RuntimeError("the result is not what the edits ask for, so nothing was saved:\n  "
                                   + "\n  ".join(wrong))
            errs = linker._template_errors(proj, ws, doc, errors)
            if errs:
                raise RuntimeError(f"a cross-reference would break ({errs}): something it points to was deleted; "
                                   "nothing was saved")
            n_done = 0
            for i, c in notes.items():
                try:
                    c.Done = True
                    n_done += 1
                except Exception:  # noqa: BLE001 - deleted with its text, or an old file format
                    print(f"  comment C{i} could not be marked as resolved (deleted with its text?)")
            table = reply_table(todo, lines, now, outline, path.name)
        ws.close(doc, save=True)
    dest = out or proj.paths["checks"] / f"{dt.date.today().isoformat()}-edits-{file.stem}.md"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(table, encoding="utf-8", newline="\n")
    print(f"{len(todo)} edit(s) applied, {n_done} comment(s) marked as resolved; what changed: {dest}")
    return 0


def _piece(line: docmap.Line, a: int, b: int) -> str:
    """Part of a line with each of its fields as one NUL mark."""
    out, last = [], -1
    for i in range(a, b):
        w = line.owner[i]
        if w < 0:
            out.append(line.text[i])
        elif w != last:
            out.append("\0")
        last = w
    return "".join(out)


def _inserted(todo: list[dict], kind: str, index: int, new: list[docmap.Line], k: int) -> None:
    """Keep, for the table, what the new paragraphs of the edits at one place read as."""
    for x in todo:                                       # in the file's order, as they stand in the report
        if x["kind"] == kind and x["line"].index == index:
            x["shown"] = [ln.shown for ln in new[k:k + x["count"]] if ln.shown]
            k += x["count"]


def reply_table(todo: list[dict], lines, now: dict, outline, name: str) -> str:
    """What changed, for the students' answer to the supervisor."""
    def cell(s: str, n: int = 400) -> str:
        s = docmap.tidy(s)
        return (s[:n] + "..." if len(s) > n else s).replace("|", "\\|")
    head = [f"# Changes made in {name}", "",
            f"{dt.datetime.now():%Y-%m-%d %H:%M}, {len(todo)} edit(s). Before and after, as Word shows them.", "",
            "| # | Note | Where | Before | Now | Why |", "|---|---|---|---|---|---|"]
    for x in todo:
        if x["kind"] == "done":
            head.append(f"| {x['n']} | {cell(x['done'])} | | | (resolved without an edit) | {cell(x.get('why', ''))} |")
            continue
        ln = x["line"]
        have = now.get(ln.index)
        if x["kind"] in ("find", "style"):
            was, is_ = ln.text, have.text if have else ""
            if x["kind"] == "style":
                is_ += f" (now: {x['as']})"
            elif docmap.tidy(was) == docmap.tidy(is_):
                is_ += " (only capitals changed; the template's style shows capitals anyway)"
        elif x["kind"] == "delete":
            was, is_ = " / ".join(lines[i - 1].shown for i in range(ln.index, x["last"].index + 1)), "(deleted)"
        elif x["kind"] == "picture":
            was, is_ = ln.text, f"new picture: {x['file']}"
        else:
            was, is_ = f"({x['kind']} {ln.shown[:60]!r})", " / ".join(x.get("shown") or x["text"].split("\n"))
        head.append(f"| {x['n']} | {cell(x.get('id', ''))} | {cell(outline.where(ln.start), 80)} | {cell(was)} | "
                    f"{cell(is_)} | {cell(x.get('why', ''))} |")
    return "\n".join(head) + "\n"


# --------------------------------------------------------------------------
# Tracked changes and comments
# --------------------------------------------------------------------------
def pick(spec: str | None, letter: str, count: int) -> list[int]:
    """'all', or 'T1,T3-T5' -> the numbers, checked against how many there are."""
    if not spec:
        return []
    if spec.strip().lower() == "all":
        return list(range(1, count + 1))
    out = set()
    for part in re.split(r"[,\s]+", spec.strip()):
        m = re.fullmatch(rf"{letter}?(\d+)(?:-{letter}?(\d+))?", part, re.I)
        if not m:
            raise EditError(f"{part!r} is not {letter}1 or {letter}1-{letter}4")
        a, b = int(m.group(1)), int(m.group(2) or m.group(1))
        out |= set(range(a, b + 1))
    over = [n for n in out if not 1 <= n <= count]
    if over:
        raise EditError(f"there is no {letter}{over[0]} (there are {count})")
    return sorted(out)


def settle(proj, path: Path, visible: bool, accept: str | None, reject: str | None, done: str | None,
           delete: str | None) -> int:
    """Accept or reject tracked changes, mark comments as resolved or delete them, by the
    numbers `word.py comments` gives them."""
    with wl.WordSession(proj, visible=visible) as ws:
        doc = ws.open(path)
        n_t, n_c = doc.Revisions.Count, doc.Comments.Count
        yes, no = pick(accept, "T", n_t), pick(reject, "T", n_t)
        both = set(yes) & set(no)
        if both:
            raise EditError(f"T{min(both)} is both accepted and rejected")
        for g in wl.reworded_in(doc) if yes and no else []:
            if set(g) & set(yes) and set(g) & set(no):
                raise EditError(f"{' and '.join(f'T{n}' for n in g)} are one change of wording: accept both to get the "
                                "new words, or reject both to keep the old ones. One of each would leave both wordings "
                                "in the text, or neither")
        close = pick(done, "C", n_c)
        if delete and delete.strip().lower() == "resolved":
            gone = [i for i in range(1, n_c + 1) if doc.Comments(i).Done]
        else:
            gone = pick(delete, "C", n_c)
        track, doc.TrackRevisions = doc.TrackRevisions, False
        for i in close:
            doc.Comments(i).Done = True
        for i in sorted(set(yes) | set(no), reverse=True):      # last first: the others keep their number
            if i in yes:
                doc.Revisions(i).Accept()
            else:
                doc.Revisions(i).Reject()
        for i in sorted(gone, reverse=True):
            doc.Comments(i).DeleteRecursively()
        left_t, left_c = doc.Revisions.Count, doc.Comments.Count
        doc.TrackRevisions = track and left_t > 0
        ws.close(doc, save=True)
    print(f"tracked changes: {len(yes)} accepted, {len(no)} rejected, {left_t} left; comments: {len(close)} marked as "
          f"resolved, {len(gone)} deleted, {left_c} left" + ("; change tracking is off now" if track and not left_t else ""))
    return 0
