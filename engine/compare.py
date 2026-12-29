"""What changed between two versions of the report (`word.py compare OLD NEW`).

Reads both files through Word, read-only, and lists every paragraph that was changed,
added or removed, by section, with the words that differ. Numbers that Word makes (a
citation's, a figure's) count as the same when only their value moved, so adding one
source does not mark every citation after it; a citation that now names another source
does count. Paragraphs where typed numbers became Word's (`word.py link`) are only counted.

With --marked FILE.docx it also lets Word itself compare the two and saves the result as
a new document with the differences as tracked changes: the copy a supervisor can read.
Neither version is changed.
"""
from __future__ import annotations

import datetime as dt
import difflib
import re
from pathlib import Path
from typing import NamedTuple

import docmap
import wordlib as wl

WD_COMPARE_NEW = 2          # the result goes in a new document
WD_WORD_LEVEL = 1
WD_FORMAT_DOCX = 16


class Row(NamedTuple):
    """One paragraph: where it is, its text, and its text for comparing."""
    where: str
    text: str
    key: str            # Word's numbers as '#', a citation's with the source it names
    loose: str = ""     # typed numbers as '#' too
    live: int = 0       # how many numbers Word makes in it


def same_numbers(line: docmap.Line) -> str:
    """A line's text with each field as '#': equal when only Word's numbers moved. A
    citation keeps the bookmark of its entry, so another source is another text."""
    out, last = [], -1
    for ch, w in zip(line.text, line.owner):
        if w < 0 or line.fields[w].code == docmap.MATH:         # an equation is text here
            out.append(ch)
        elif w != last:
            mark = line.fields[w].bookmark
            out.append(f"#{mark}" if mark.lower().startswith("ref_") else "#")
        last = w
    return docmap.tidy("".join(out))


def any_numbers(line: docmap.Line, words: dict[str, str]) -> str:
    """A line's text with every citation, figure, table, section and chapter number as
    '#', typed or made by Word: equal when typed numbers only became live ones."""
    made = [w if w >= 0 and line.fields[w].code != docmap.MATH else -1 for w in line.owner]
    text = [ch if w < 0 else "" for ch, w in zip(line.text, made)]
    for k, w in enumerate(made):
        if w >= 0 and (k == 0 or made[k - 1] != w):
            text[k] = "#"
    typed = [(c["a"], c["b"], ", ".join("#" * len(c["numbers"]))) for c in docmap.typed_citations(line)]
    typed += [(m["num_a"], m["num_b"], "#") for m in docmap.typed_mentions(line, words)]
    for a, b, new in typed:
        text[a:b] = [new] + [""] * (b - a - 1)
    s = docmap.flat(docmap.tidy("".join(text)))
    m = re.match(r"(\w+ #)(?:\s*[-.]\s*#)?\s*[.:]\s*(.*?)\.?$", s)            # a caption, whatever its marks
    return f"{m.group(1)} {m.group(2)}" if m else s


def mark_words(a: str, b: str) -> tuple[str, str]:
    """Two texts with the words that differ in ** **."""
    x, y = re.findall(r"\S+|\s+", a), re.findall(r"\S+|\s+", b)
    left, right = [], []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, x, y, autojunk=False).get_opcodes():
        p, q = "".join(x[i1:i2]), "".join(y[j1:j2])
        if op == "equal":
            left.append(p)
            right.append(q)
        else:
            for out, s in ((left, p), (right, q)):
                before = " " if s[:1].isspace() else ""
                out.append(f"{before}**{s.strip()}** " if s.strip() else s)
    def joined(parts: list[str]) -> str:
        return " ".join("".join(parts).split()).replace("** **", " ")     # neighbours in one bold run
    return joined(left), joined(right)


def live_numbers(line: docmap.Line) -> int:
    return len({w for w in line.owner if w >= 0 and line.fields[w].code != docmap.MATH})


def became_live(a: Row, b: Row) -> bool:
    """The same words, with typed numbers on one side that Word makes on the other."""
    return bool(a.loose) and a.loose == b.loose and a.live != b.live


def diff(old: list[tuple], new: list[tuple]) -> list[dict]:
    """The paragraphs that differ, each side given as a list of `Row`s: changed, added,
    removed, or 'numbers' when only typed numbers became live."""
    old, new = [Row(*x) for x in old], [Row(*x) for x in new]
    sm = difflib.SequenceMatcher(None, [x.key for x in old], [x.key for x in new], autojunk=False)
    out = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        a, b = list(old[i1:i2]), list(new[j1:j2])
        # pair each removed paragraph with the added one most like it, in order
        j = 0
        for x in a:
            best, score = None, 0.5
            for k in range(j, len(b)):
                s = 1.0 if became_live(x, b[k]) else difflib.SequenceMatcher(None, x.key, b[k].key).ratio()
                if s > score:
                    best, score = k, s
                if s == 1.0:
                    break
            if best is None:
                out.append({"kind": "removed", "where": x.where, "old": x.text, "new": ""})
                continue
            for k in range(j, best):
                out.append({"kind": "added", "where": b[k].where, "old": "", "new": b[k].text})
            out.append({"kind": "numbers" if became_live(x, b[best]) else "changed", "where": b[best].where,
                        "old": x.text, "new": b[best].text})
            j = best + 1
        for k in range(j, len(b)):
            out.append({"kind": "added", "where": b[k].where, "old": "", "new": b[k].text})
    return out


def rows_of(proj, doc, lines: list[docmap.Line]) -> list[Row]:
    """An open document's paragraphs, without Word's own contents and lists."""
    st = proj.styles(doc)
    outline = docmap.Outline(proj, lines, st)
    words = docmap.mention_labels(proj)
    return [Row(outline.where(ln.start), ln.shown, same_numbers(ln), any_numbers(ln, words),
                live_numbers(ln)) for ln in lines if ln.style not in st.generated and ln.shown]


def read(proj, ws, path: Path) -> list[Row]:
    doc = ws.open(path, read_only=True)
    out = rows_of(proj, doc, docmap.read_lines(proj, doc))
    ws.close(doc)
    return out


def table(items: list[dict], old: str, new: str) -> str:
    def cell(s: str) -> str:
        return (s if len(s) <= 900 else s[:900] + "...").replace("|", "\\|")
    n = {k: sum(1 for x in items if x["kind"] == k) for k in ("changed", "added", "removed")}
    out = [f"# What changed from {old} to {new}", "",
           f"{dt.datetime.now():%Y-%m-%d %H:%M}. {n['changed']} paragraph(s) changed, {n['added']} added, "
           f"{n['removed']} removed. Words that differ are in bold. Numbers that Word makes are not counted.", ""]
    live = sum(1 for x in items if x["kind"] == "numbers")
    if live:
        out += [f"In {live} more paragraph(s) only the numbers differ: typed by hand in one version, made by Word "
                "in the other.", ""]
    items = [x for x in items if x["kind"] != "numbers"]
    where = None
    for x in items:
        if x["where"] != where:
            where = x["where"]
            out += ["", f"## {where}", "", "| | Before | Now |", "|---|---|---|"]
        a, b = mark_words(x["old"], x["new"]) if x["kind"] == "changed" else (x["old"], x["new"])
        if x["kind"] == "changed" and a == b:
            b += " (the same words: a number in it now points to something else)"
        out.append(f"| {x['kind']} | {cell(a)} | {cell(b)} |")
    if not items:
        out.append("No paragraph's words differ." if live else "No paragraph differs.")
    return "\n".join(out) + "\n"


def compare(proj, old: Path, new: Path, visible: bool, out: Path | None, marked: Path | None) -> int:
    if marked is not None:
        if proj.is_protected(marked):
            raise PermissionError(f"{marked} is in a read-only folder; save the marked copy elsewhere")
        if marked.suffix.lower() != ".docx":
            raise ValueError("--marked takes a .docx name")
        if marked.exists():
            raise FileExistsError(f"{marked.name} exists already; choose another name")
    with wl.WordSession(proj, visible=visible) as ws:
        ws.word.ScreenUpdating = False
        items = diff(read(proj, ws, old), read(proj, ws, new))
        if marked is not None:
            a = ws.open(wl.make_test_copy(proj, "_compare_old", old), read_only=True)
            b = ws.open(wl.make_test_copy(proj, "_compare_new", new), read_only=True)
            res = ws.word.CompareDocuments(OriginalDocument=a, RevisedDocument=b, Destination=WD_COMPARE_NEW,
                                           Granularity=WD_WORD_LEVEL, CompareFormatting=False,
                                           CompareCaseChanges=True, CompareWhitespace=False, CompareTables=True,
                                           CompareHeaders=False, CompareFootnotes=True, CompareTextboxes=True,
                                           CompareFields=False, CompareComments=False,
                                           IgnoreAllComparisonWarnings=True)
            ws.adopt(res)
            marked.parent.mkdir(parents=True, exist_ok=True)
            res.SaveAs2(FileName=str(marked), FileFormat=WD_FORMAT_DOCX, AddToRecentFiles=False)
            n = res.Revisions.Count
            ws.close(res)
            print(f"marked copy with {n} tracked change(s): {marked}")
    text = table(items, old.name, new.name)
    print(text)
    dest = out or proj.paths["checks"] / f"{dt.date.today().isoformat()}-compare-{old.stem}-{new.stem}.md"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(text, encoding="utf-8", newline="\n")
    print(f"written to {dest}")
    return 0
