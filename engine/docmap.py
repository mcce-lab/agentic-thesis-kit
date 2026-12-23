"""Where a report's visible text sits in Word: the shared base of the commands that
work on a report the students already have (intake, link, revise, export, compare).

Word counts a field (a citation, a cross-reference, a caption number) as many
characters more than it shows, and a comment's anchor as one character that shows
nothing. A `Line` holds one paragraph as a reader sees it, with the document
position of every character, so a phrase found in the text can be changed at the
right place without touching the fields, the comments or the formatting around it.

Reading only: nothing here changes a document. The functions that need no Word
(flat, phrase_re, Line.find, typed_citations, typed_mentions, typed_caption,
entry_parts) are unit-tested in tests/test_docmap.py.
"""
from __future__ import annotations

import bisect
import re
import unicodedata
from dataclasses import dataclass, field

import wordlib as wl

# Word's characters as a reader sees them, one for one, so that offsets stay right.
_FLAT = str.maketrans({"\x07": " ", "\x0b": " ", "\x0c": " ", "\r": " ", "\t": " ", "\x1e": "-", "\xa0": " ",
                       "\u2011": "-", "\u2009": " ", "\u202f": " ", "\u2019": "'", "\u2018": "'",
                       "\u201c": '"', "\u201d": '"', "\u2013": "-", "\u2212": "-"})
# The letters of an equation (a slanted x is a character of its own) as plain letters.
_LETTERS = {cp: plain for cp in [*range(0x1D400, 0x1D800), 0x210E]
            if len(plain := unicodedata.normalize("NFKC", chr(cp))) == 1}
_FLAT.update(_LETTERS)
HIDDEN = {"\x05", "\x02", "\x1f", "\u200e", "\u200f", "\u200b", "\xad"}   # take a position, show nothing

# Fields a reference manager or Word's own Source Manager makes.
MANAGERS = (("Zotero", re.compile(r"ADDIN ZOTERO_ITEM", re.I)),
            ("Mendeley", re.compile(r"ADDIN CSL_CITATION", re.I)),
            ("EndNote", re.compile(r"ADDIN EN\.CITE", re.I)),
            ("Word's Source Manager", re.compile(r"^\s*CITATION\b", re.I)))
MANAGER_LISTS = re.compile(r"ADDIN ZOTERO_BIBL|ADDIN Mendeley Bibliography|ADDIN EN\.REFLIST|^\s*BIBLIOGRAPHY\b", re.I)


def flat(s: str) -> str:
    """Text for comparing: Word's spaces, hyphens and quotation marks as plain ones,
    character for character."""
    return (s or "").translate(_FLAT)


def plain_letters(s: str) -> str:
    """A text with the letters of its equations as plain ones."""
    return (s or "").translate(_LETTERS)


def tidy(s: str) -> str:
    """Text for showing and comparing whole paragraphs: `flat`, without the characters
    that show nothing and with single spaces."""
    return " ".join("".join(c for c in flat(s) if c not in HIDDEN).split())


def phrase_re(phrase: str, ignore_case: bool = False) -> re.Pattern:
    """A pattern that finds a phrase in `flat` text whatever its spaces are."""
    words = flat(phrase).split()
    if not words:
        raise ValueError("an empty text to look for")
    return re.compile(r"\s+".join(re.escape(w) for w in words), re.I if ignore_case else 0)


LONGEST_WALK = 4000      # positions looked at one by one in a paragraph whose text and positions differ
MATH = "=EQUATION"      # the `code` of an equation, which is kept as one unit like a field


def units(s: str) -> int:
    """How many positions Word counts for a text: two for a letter outside the basic plane
    (the slanted letters of an equation, an emoji)."""
    return len(s) + sum(1 for ch in s if ord(ch) > 0xFFFF)


@dataclass
class Field:
    """One field: a citation, a cross-reference, a number, a link; or an equation."""
    start: int          # the field's first and last positions, its own marks included
    end: int
    code: str
    shown: str
    type: int = 0

    @property
    def bookmark(self) -> str:
        """The bookmark a REF field points to ('' for another field)."""
        parts = self.code.split()
        return parts[1] if len(parts) > 1 and parts[0].upper() == "REF" else ""

    @property
    def manager(self) -> str:
        """Which reference manager made it ('' for another field)."""
        return next((name for name, r in MANAGERS if r.search(self.code)), "")


@dataclass
class Line:
    """One paragraph as a reader sees it."""
    index: int                 # 1-based index in doc.Paragraphs
    start: int
    end: int
    style: str = ""
    text: str = ""             # shown text, without the paragraph mark
    pos: list[int] = field(default_factory=list)      # document position of each character of `text`
    owner: list[int] = field(default_factory=list)    # which field shows it (index into `fields`), or -1
    fields: list[Field] = field(default_factory=list)
    table: bool = False
    number: str = ""           # the number Word gives it (headings, lists)
    level: int | None = None   # heading level
    exact: bool = True         # False: Word's text and positions do not agree; do not edit by position

    @property
    def shown(self) -> str:
        return tidy(self.text)

    def find(self, phrase: str, ignore_case: bool = False) -> list[tuple[int, int]]:
        """(start, end) offsets in `text` of each occurrence of a phrase."""
        return [(m.start(), m.end()) for m in phrase_re(phrase, ignore_case).finditer(flat(self.text))]


def build_line(parts: list[tuple], **kw) -> Line:
    """A Line from (document position, text, field number or -1) pieces, in order. A
    piece may bring the position of each of its characters as a fourth item. Characters
    of a field's result all point at the field's first position."""
    text, pos, owner = [], [], []
    for at, s, who, *known in parts:
        k = 0
        for n, ch in enumerate(s):
            here, k = known[0][n] if known else at + k, k + units(ch)
            if ch in HIDDEN:
                continue
            text.append(ch)
            pos.append(at if who >= 0 else here)
            owner.append(who)
    return Line(text="".join(text), pos=pos, owner=owner, **kw)


def read_fields(doc, limit: int | None = None) -> list[Field]:
    """The document's fields in order, the outermost of nested ones only."""
    out: list[Field] = []
    for f in doc.Fields:
        code = f.Code
        start = code.Start - 1
        if limit is not None and start >= limit:
            break
        if out and start < out[-1].end:
            continue                       # inside the field before it
        try:
            result = f.Result
            end, shown = result.End + 1, result.Text or ""
        except Exception:  # noqa: BLE001 - a field that shows nothing (an index mark)
            end, shown = code.End + 1, ""
        out.append(Field(start, end, (code.Text or "").strip(), shown, f.Type))
    return out


def with_equations(doc, fields: list[Field]) -> list[Field]:
    """The fields and the document's equations, in order; an equation inside a field is the field's."""
    maths = []
    for m in doc.OMaths:
        r = m.Range
        if not any(f.start <= r.Start < f.end for f in fields):
            maths.append(Field(r.Start, r.End, MATH, (r.Text or "").rstrip("\r\x07")))
    return sorted([*fields, *maths], key=lambda f: f.start) if maths else fields


def side_lines(doc) -> list[tuple[str, Line]]:
    """The text outside the main text that a reader sees: footnotes, endnotes, text boxes."""
    names = {2: "a footnote", 3: "an endnote", 5: "a text box"}      # wdFootnotesStory, wdEndnotesStory, wdTextFrameStory
    out = []
    for r in wl.story_ranges(doc):
        if r.StoryType in names:
            for s in re.split(r"[\r\x07\x0b]", r.Text or ""):
                if tidy(s):
                    out.append((names[r.StoryType], build_line([(0, s, -1)], index=0, start=0, end=len(s))))
    return out


def text_piece(doc, a: int, b: int, walk: bool = True) -> tuple[tuple, bool]:
    """((position, text, -1[, positions]), exact) for the text between two positions. Where
    Word counts something its text does not show (the anchor of a text box, a cell's end
    mark), each character is asked for its own position, unless `walk` is off."""
    s = doc.Range(a, b).Text or ""
    if units(s) == b - a:
        return (a, s, -1), True
    if s.endswith("\r\x07") and units(s) - 1 == b - a:      # a cell's end: two characters, one position
        return (a, s, -1), True
    if not walk or b - a > LONGEST_WALK:
        return (a, s, -1), False
    chars, at = [], []
    for i in range(a, b):
        c = doc.Range(i, i + 1).Text or ""
        if len(c) != 1 and c != "\r\x07":
            continue
        if "\udc00" <= c <= "\udfff" and chars and "\ud800" <= chars[-1] <= "\udbff":
            chars[-1] = (chars[-1] + c).encode("utf-16", "surrogatepass").decode("utf-16")
            continue
        chars += list(c)
        at += [i] * len(c)
    return ((a, s, -1, at), True) if "".join(chars) == s else ((a, s, -1), False)


def read_line(doc, index: int, start: int, end: int, fields: list[Field], walk: bool = True, **kw) -> Line:
    """One paragraph's text with positions, from Word. `walk`: see `text_piece`."""
    mine = [f for f in fields if start <= f.start < end]
    if not mine:
        piece, exact = text_piece(doc, start, end, walk)
        line = build_line([piece], index=index, start=start, end=end, **kw)
        line.exact = exact
    else:
        parts, at, exact = [], start, True
        for k, f in enumerate(mine):
            if f.start > at:
                piece, good = text_piece(doc, at, f.start, walk)
                exact = exact and good
                parts.append(piece)
            parts.append((f.start, f.shown, k))
            at = f.end
        if at < end:
            piece, good = text_piece(doc, at, end, walk)
            exact = exact and good
            parts.append(piece)
        line = build_line(parts, index=index, start=start, end=end, fields=mine, **kw)
        line.exact = exact
    while line.text and line.text[-1] in "\r\x07":     # the paragraph or cell mark
        line.text = line.text[:-1]
        line.pos.pop()
        line.owner.pop()
    return line


def read_lines(proj, doc, fields: list[Field] | None = None, first: int = 1, last: int | None = None) -> list[Line]:
    """Every paragraph (or those with index first..last) as a Line."""
    fields = with_equations(doc, read_fields(doc) if fields is None else fields)
    fstarts = [f.start for f in fields]
    tables = [(t.Range.Start, t.Range.End) for t in doc.Tables]
    tstarts = [a for a, _ in tables]
    st = proj.styles(doc)
    out = []
    for i, p in enumerate(doc.Paragraphs, start=1):
        if i < first:
            continue
        if last is not None and i > last:
            break
        r = p.Range
        a, b = r.Start, r.End
        style = wl.style_name(p)
        k = bisect.bisect_right(tstarts, a) - 1
        mine = fields[bisect.bisect_left(fstarts, a):bisect.bisect_left(fstarts, b)]
        in_table = k >= 0 and tables[k][0] <= a < tables[k][1]
        level = 0 if in_table else st.heading_level(style)      # a cell is no heading, whatever style it got
        line = read_line(doc, i, a, b, mine, walk=style not in st.generated, style=style, level=level,
                         table=in_table)
        if level or style == st.reference:
            line.number = (r.ListFormat.ListString or "").strip()
        out.append(line)
    return out


REFERENCE_TITLES = {"REFERENCES", "REFERENCE LIST", "LIST OF REFERENCES", "BIBLIOGRAPHY", "WORKS CITED"}


def clean_title(text: str) -> str:
    """A title in capitals, without a typed number before it or a colon after it."""
    return re.sub(r"^(?:CHAPTER\s+)?\d+(?:\.\d+)*[.:)]?\s+", "", text.upper()).strip(" .:")


class Outline:
    """Which chapter and section a position is in, by the numbers Word shows."""

    def __init__(self, proj, lines: list[Line], st):
        title = proj.profile.need("lists.references_title").strip().upper()
        self.label = proj.profile.get("numbering.chapter_label", "Chapter")
        self.heads = [ln for ln in lines if (ln.level or ln.style == st.unnumbered_title) and ln.shown and not ln.table]
        self._starts = [h.start for h in self.heads]
        self.references = next((h for h in reversed(self.heads) if h.style == st.unnumbered_title
                                and h.shown.upper() == title), None)
        # whether the title of the reference list is the template's, or one the students typed
        self.own_references = self.references is not None
        if self.references is None:
            self.references = next((ln for ln in reversed(lines) if not ln.table and ln.style not in st.generated
                                    and clean_title(ln.shown) in {title, *REFERENCE_TITLES}), None)
        self.limit = self.references.start if self.references else (lines[-1].end if lines else 0)
        self.chapters = [h for h in self.heads if h.style == st.headings[0] and h.start < self.limit
                         and re.match(rf"{re.escape(self.label)}\s+\d+", h.number)]
        self.first = self.chapters[0].start if self.chapters else 0

    def head(self, pos: int) -> Line | None:
        k = bisect.bisect_right(self._starts, pos) - 1
        return self.heads[k] if k >= 0 else None

    def where(self, pos: int) -> str:
        """'3.1 Internet of Things', 'Chapter 3 Background' or 'title page'."""
        h = self.head(pos)
        return f"{h.number.rstrip('.')} {h.shown}".strip() if h else "title page"

    def chapter(self, pos: int) -> int | None:
        """The chapter's number, or None before the first and after the last."""
        if pos >= self.limit:
            return None
        k = bisect.bisect_right([c.start for c in self.chapters], pos) - 1
        if k < 0:
            return None
        h = self.head(pos)
        if h is not None and h.start > self.chapters[k].start and h.number and not h.number[0].isdigit():
            return None                    # an appendix
        return int(re.search(r"\d+", self.chapters[k].number).group())


# --------------------------------------------------------------------------
# What students type where Word should make a field (no Word needed)
# --------------------------------------------------------------------------
_ONE = r"\d{1,3}"
_SEP = r"\s*[,;]\s*|\s*-\s*"
CITE = re.compile(rf"\[\s*{_ONE}(?:(?:{_SEP}){_ONE})*\s*\]")
CLUSTER = re.compile(rf"{CITE.pattern}(?:(?:\s*[,;]\s*|\s*-\s*|\s*(?:and|&)\s*|\s*){CITE.pattern})*")
AUTHOR_YEAR = re.compile(r"\((?:[A-Z][\w'-]+(?: et al\.?| and [A-Z][\w'-]+| & [A-Z][\w'-]+)?,? (?:19|20)\d\d[a-z]?"
                         r"(?:; )?)+\)")


def citation_numbers(text: str) -> list[int]:
    """The entry numbers a typed citation names: '[1]-[3], [7, 9-10]' -> 1 2 3 7 9 10."""
    s = re.sub(r"\band\b|&", ",", flat(text))
    s = re.sub(r"\]\s*-\s*\[", "-", s)
    s = re.sub(r"[\[\]]", " ", s)
    out: list[int] = []
    for m in re.finditer(r"(\d+)(?:\s*-\s*(\d+))?", s):
        a, b = int(m.group(1)), int(m.group(2) or m.group(1))
        for n in range(a, b + 1) if a <= b <= a + 60 else (a, b):
            if n not in out:
                out.append(n)
    return out


def typed_citations(line: Line) -> list[dict]:
    """Citations typed as text in a line: {a, b, text, numbers}. One item is a whole
    group such as '[1], [2]' or '[1]-[3]'; a group that holds a field is left out."""
    out = []
    for m in CLUSTER.finditer(flat(line.text)):
        if any(w >= 0 for w in line.owner[m.start():m.end()]):
            continue
        out.append({"a": m.start(), "b": m.end(), "text": line.text[m.start():m.end()],
                    "numbers": citation_numbers(m.group(0))})
    return out


def typed_caption(text: str, labels: dict[str, str]) -> dict | None:
    """A caption typed by hand: {kind, id, text}. `labels` maps 'figure'/'table' to the
    template's words. 'Fig. 3.1: A home network' -> figure, 3-1, 'A home network'."""
    t = tidy(text)
    for kind, label in labels.items():
        short = rf"|{re.escape(label[:3])}\.?" if len(label) > 4 else ""
        m = re.match(rf"(?:{re.escape(label)}{short})\s*([0-9]+|[A-Z](?=[.-]\d))(?:\s*[.-]\s*([0-9]+))?"
                     rf"\s*(?:[.:-]\s*|\s)(\S.*)$", t, re.I)
        if m:
            return {"kind": kind, "id": m.group(1) + (f"-{m.group(2)}" if m.group(2) else ""),
                    "text": m.group(3).strip()}
    return None


def is_caption_text(text: str, labels: dict[str, str]) -> dict | None:
    """`typed_caption`, but only for a paragraph that reads as a caption: short, with
    its text after a mark or a capital ('Figure 3.1 shows ...' is a sentence)."""
    c = typed_caption(text, labels)
    if c is None or len(tidy(text).split()) > 45:
        return None
    t = tidy(text)
    head = t[:len(t) - len(c["text"])].rstrip()
    if head.endswith((":", ".", "-")) or c["text"][:1].isupper():
        return c
    return None


def typed_mentions(line: Line, labels: dict[str, str]) -> list[dict]:
    """Figures, tables, sections and chapters named by a typed number: {kind, id, a, b,
    num_a, num_b, text, other}. a..b covers the word and the number, num_a..num_b the
    number. `other` is True when the words after it say it belongs to another work
    ('Section 5 of [12]')."""
    words = []
    for kind, label in labels.items():
        w = re.escape(label)
        if kind == "figure":
            w += r"s?|Figs?\."
        elif kind == "section":
            w += r"s?|Secs?\."
        else:
            w += "s?"
        words.append(f"(?P<{kind}>{w})")
    num = r"(?P<num>\d+(?:\s?[.-]\s?\d+)*|[A-Z][.-]\d+(?:[.-]\d+)*)"
    pat = re.compile(rf"\b(?:{'|'.join(words)})\s*{num}", re.I)
    f = flat(line.text)
    out = []
    for m in pat.finditer(f):
        if any(w >= 0 for w in line.owner[m.start():m.end()]):
            continue
        kind = next(k for k in labels if m.group(k))
        after = f[m.end():m.end() + 40]
        other = bool(re.match(r"\s*(?:of|in|from)\s+(?:\[|their|his|her|that|the (?:paper|book|standard|original))",
                              after, re.I)) or bool(re.match(r"\s*\[\d", after)) or bool(re.search(
                                  r"\[\d+(?:\s*,\s*\d+)*\s*,\s*$", f[:m.start()]))
        out.append({"kind": kind, "id": re.sub(r"\s", "", m.group("num")).replace(".", "-"), "a": m.start(),
                    "b": m.end(), "num_a": m.start("num"), "num_b": m.end("num"),
                    "text": line.text[m.start():m.end()], "other": other,
                    "plural": bool(re.match(r"\s*(?:and|,|to|-)\s*\d", after))})
    return out


def typed_left(lines: list[Line], outline: Outline, st, labels: dict, words: dict, template: set[str] = frozenset()
               ) -> dict[str, list[tuple[Line, str]]]:
    """What the chapters still hold that was typed by hand where Word should make it:
    {'caption' | 'citation' | 'number': [(line, text)]}. `template`: texts to leave out
    (the template's own instruction and example text)."""
    out: dict[str, list] = {"caption": [], "citation": [], "number": []}
    for ln in lines:
        if not outline.first <= ln.start < outline.limit or not ln.shown or ln.shown in template \
                or ln.style in st.generated:
            continue
        cap = None
        if not ln.level:
            cap = None if ln.table else is_caption_text(ln.text, labels) or (
                typed_caption(ln.text, labels) if ln.style in st.captions else None)
            if cap and not any(re.search(r"\bSEQ\b", f.code) for f in ln.fields):
                out["caption"].append((ln, f"{labels[cap['kind']]} {cap['id']}"))
        out["citation"] += [(ln, c["text"]) for c in typed_citations(ln)]
        out["number"] += [(ln, ln.text[m["a"]:m["b"]]) for m in typed_mentions(ln, words)
                          if not m["other"] and not (cap and m["a"] < 3)]      # not the caption's own number
    return out


def labels_of(proj) -> dict[str, str]:
    g = proj.profile.get
    return {"figure": g("captions.figure.label", "Figure"), "table": g("captions.table.label", "Table")}


def mention_labels(proj) -> dict[str, str]:
    g = proj.profile.get
    return {**labels_of(proj), "section": g("numbering.section_label", "Section"),
            "chapter": g("numbering.chapter_label", "Chapter")}


# --------------------------------------------------------------------------
# A typed reference list
# --------------------------------------------------------------------------
_DOI = re.compile(r"\b10\.\d{4,9}/[^\s\"<>]+", re.I)
_ARXIV = re.compile(r"arxiv[:.\s/]*(?:abs/|pdf/)?(\d{4}\.\d{4,5})", re.I)
_URL = re.compile(r"https?://[^\s<>\"]+")
_YEAR = re.compile(r"\b(19[5-9]\d|20[0-4]\d)\b")


def entry_parts(text: str) -> dict:
    """What a typed reference says: {number, text, title, author, year, doi, arxiv, url}.
    The title is the part in quotation marks, else the longest part between full stops."""
    t = " ".join((text or "").replace("\x1e", "-").replace("\xa0", " ").split())
    m = re.match(r"^\[?(\d{1,3})\]?[.)]?\s+(?=\S)", t)
    number = int(m.group(1)) if m and (t.startswith("[") or t[m.end() - 2:m.end() - 1] in ".)") else None
    body = t[m.end():] if number is not None else t
    doi = next((x.group(0).rstrip(".,;)]") for x in _DOI.finditer(body)), "")
    ax = _ARXIV.search(body)
    url = next((x.group(0).rstrip(".,;)]") for x in _URL.finditer(body)), "")
    q = re.search(r"[\u201c\"](.+?)[,.]?[\u201d\"]", body)
    before = body[:q.start()] if q else body
    if q:
        title = q.group(1).strip(" ,.")
    else:
        plain = _URL.sub(" ", _DOI.sub(" ", body))
        pieces = [x.strip(" ,.") for x in re.split(r"(?<=[a-z)\d])[.?!]\s+|\(\d{4}[a-z]?\)[.,]?\s*", plain)]
        pieces = [x for x in pieces if len(x.split()) >= 3 and "et al" not in x]
        title = max(pieces, key=len) if pieces else ""
    names = re.findall(r"[^\W\d_][\w'\u2019-]+", re.sub(r"\bet al\b.*", "", before.split(" and ")[0].split(",")[0]))
    years = _YEAR.findall(_URL.sub(" ", _DOI.sub(" ", body)))
    return {"number": number, "text": body, "title": title, "author": names[-1] if names else "",
            "year": int(years[-1]) if years else None, "doi": doi, "arxiv": ax.group(1) if ax else "", "url": url}


def read_references(proj, doc, lines: list[Line], outline: Outline) -> list[dict]:
    """The report's reference entries, whatever made them: {n, index, text, number,
    bookmark, ...entry_parts}. Entries are the non-empty paragraphs after the references
    title, up to the next title; a table's rows (Word's own IEEE list) count as entries."""
    if outline.references is None:
        return []
    out = []
    for ln in lines:
        if ln.start <= outline.references.start or not ln.shown:
            continue
        if ln.level or (outline.own_references and ln.style == outline.references.style):
            break
        if ln.table and re.fullmatch(r"\[?\d+\]?\.?", ln.shown):      # the number's own cell
            continue
        parts = entry_parts(ln.shown)
        n = parts.pop("number")
        shown = re.search(r"\d+", ln.number)
        out.append({"n": int(shown.group()) if shown else (n or len(out) + 1), "index": ln.index, **parts})
    return out
