"""The report in Word for the web, and back (D70).

  word.py web-out [--again | --cancel]      make a copy of the report to edit in Word for the web, and
                                            remember exactly which version it was made from
  word.py web-back FILE [--base OLD]        what the edited copy changed, what it lost, what was typed
                                            that Word should make, and what to do next. Read-only
  word.py web-back FILE --take [--replace]  make it the workspace's report: a snapshot first, then
                                            desktop Word refreshes every number, reference and list

Word for the web (free) edits text, comments and tracked changes, and keeps the fields, bookmarks,
styles and sections of a report. It cannot make or update a caption number, a citation or a
cross-reference, so it is a place to write between two runs of the kit, not a second engine.
Nothing here uploads or downloads: the students move the file themselves (D43).

While a copy is out, `wordlib` refuses to change the report here, so that the two never part ways.
The functions that need no Word (lost, blockers, steps, as_text) are tested in tests/test_webcopy.py.
"""
from __future__ import annotations

import datetime as dt
from collections import Counter
from dataclasses import dataclass, field
from pathlib import Path

import yaml

import bib as bibmod
import compare
import docmap
import intake
import workspace
import wordlib as wl

SQUARE = "\u25a1"           # what Word for the web leaves in place of a symbol from a symbol font


# --------------------------------------------------------------------------
# Going out
# --------------------------------------------------------------------------
def copy_path(proj) -> Path:
    return workspace.web_folder(proj) / f"{proj.paths['report'].stem}-web.docx"


def out(proj, again: bool, cancel: bool, snapshot) -> int:
    """`snapshot(source, label, note)` makes the read-only copy and returns its path."""
    report, state = proj.paths["report"], workspace.web_copy(proj)
    if cancel:
        if not state:
            print("no copy is out")
            return 0
        clear(proj, state)
        print("the web copy is no longer expected back; the report can be changed here again. "
              "Changes made on the web are not in it")
        return 0
    if state and not again:
        raise RuntimeError(f"a copy is out since {state['date']}. Bring it back first (`word.py web-back FILE`); "
                           "if it was never edited, make a new one with --again")
    if not report.exists():
        raise FileNotFoundError(f"{report} was not found")
    if wl.own_lock_files(report):
        raise RuntimeError(f"{report.name} seems to be open in Word: save and close it first")
    data, dest = report.read_bytes(), copy_path(proj)
    base = snapshot(report, "to-web", "the report as it went to Word for the web")
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_bytes(data)
    record = {"date": dt.date.today().isoformat(), "base": base.name, "sha256": wl.sha256(base), "copy": dest.name}
    workspace.web_record(proj).write_text(yaml.safe_dump(record, sort_keys=False), encoding="utf-8", newline="\n")
    print(f"copy for Word for the web: {dest}")
    print("next: upload it to OneDrive, open it in Word for the web and edit. Then download it from the OneDrive "
          "file list, and `word.py web-back FILE`. The report here waits until then")
    return 0


def clear(proj, state: dict) -> None:
    """Forget the copy. The file itself goes only while it is still the kit's own copy:
    the same version is kept as a snapshot."""
    f = copy_path(proj)
    if f.exists() and wl.sha256(f) == state.get("sha256"):
        f.unlink()
    workspace.web_record(proj).unlink(missing_ok=True)
    folder = workspace.web_folder(proj)
    if folder.exists() and not any(folder.iterdir()):
        folder.rmdir()


# --------------------------------------------------------------------------
# Coming back
# --------------------------------------------------------------------------
@dataclass
class State:
    """What a report holds that Word for the web cannot make again."""
    rows: list = field(default_factory=list)
    made: list[tuple[str, str]] = field(default_factory=list)      # (field code, what it shows)
    bookmarks: set[str] = field(default_factory=set)               # in lower case
    sections: int = 1
    pictures: int = 0
    tables: int = 0
    equations: int = 0
    squares: int = 0
    comments: int = 0
    changes: int = 0
    typed_citations: int = 0
    typed_numbers: int = 0
    typed_captions: int = 0


def read(proj, ws, path: Path) -> State:
    doc = ws.open(path, read_only=True)
    st = proj.styles(doc)
    fields = docmap.read_fields(doc)
    lines = docmap.read_lines(proj, doc, fields)
    labels, words = docmap.labels_of(proj), docmap.mention_labels(proj)
    doc.Bookmarks.ShowHidden = True             # cross-references point to hidden ones
    s = State(rows=compare.rows_of(proj, doc, lines),
              made=[(" ".join(f.code.split()), docmap.tidy(f.shown)) for f in fields],
              bookmarks={b.Name.lower() for b in doc.Bookmarks},
              sections=doc.Sections.Count, pictures=doc.InlineShapes.Count + doc.Shapes.Count,
              tables=doc.Tables.Count, equations=doc.OMaths.Count, comments=doc.Comments.Count,
              changes=doc.Revisions.Count)
    for ln in lines:
        s.squares += ln.text.count(SQUARE)
        if ln.style in st.generated:
            continue
        s.typed_citations += len(docmap.typed_citations(ln))
        if not ln.table and not ln.level and not ln.fields and docmap.is_caption_text(ln.text, labels):
            s.typed_captions += 1
        elif not ln.level:
            s.typed_numbers += sum(1 for m in docmap.typed_mentions(ln, words) if not m["other"])
    ws.close(doc)
    return s


def target(code: str) -> str:
    """The bookmark a cross-reference or citation points to, in lower case ('' for another field)."""
    parts = code.split()
    return parts[1].lower() if len(parts) > 1 and parts[0].upper() == "REF" else ""


def lost(old: State, new: State) -> dict:
    """What the old version holds and the new one does not, and what points nowhere now."""
    count = Counter(code for code, _ in old.made)
    count.subtract(code for code, _ in new.made)
    shown = dict(reversed(old.made))
    res = {"citations": [], "references": [], "numbers": [], "lists": []}
    for code, n in count.items():
        if n <= 0:
            continue
        kind = code.split()[0].upper() if code.split() else ""
        where = target(code)
        if where.startswith(bibmod.BOOKMARK_PREFIX):
            res["citations"].append((where[len(bibmod.BOOKMARK_PREFIX):], n))
        elif where:
            res["references"].append((shown[code], n))
        elif kind == "SEQ":
            res["numbers"].append((code.split()[1] if len(code.split()) > 1 else "SEQ", n))
        elif kind == "TOC":
            res["lists"].append((shown[code][:40], n))
    was_dead = {target(c) for c, _ in old.made} - old.bookmarks
    res["dead"] = sorted({target(c) for c, _ in new.made} - new.bookmarks - was_dead - {""})
    res["squares"] = max(0, new.squares - old.squares)
    for name in ("pictures", "tables", "equations"):
        res[name] = max(0, getattr(old, name) - getattr(new, name))
    res["sections"] = (old.sections, new.sections)
    # what was typed on the web, not what was typed before (or is the template's own example text)
    res["typed"] = [(max(0, getattr(new, name) - getattr(old, name)), what) for name, what in (
        ("typed_citations", "citation(s)"), ("typed_captions", "caption(s)"),
        ("typed_numbers", "figure, table, section or chapter number(s)"))]
    return res


def blockers(gone: dict) -> list[str]:
    """What must be put right in the copy before it can be the report: updating it would
    print errors, or the page setup of a part is gone."""
    b = []
    if gone["dead"]:
        b.append(f"{len(gone['dead'])} reference(s) point to something that was deleted: {', '.join(gone['dead'][:6])}. "
                 "The caption, heading or reference entry they name went away while the text still refers to it: "
                 "put it back on the web (Version History), or delete the references to it too")
    if gone["sections"][0] != gone["sections"][1]:
        b.append(f"the report had {gone['sections'][0]} sections and the copy has {gone['sections'][1]}: a section "
                 "break was added or deleted, which moves margins, headers and page numbers. Undo it on the web")
    if gone["lists"]:
        b.append(f"{len(gone['lists'])} of the contents and the lists of figures and tables were deleted. Put them "
                 "back on the web (Version History)")
    return b


def plural(pairs: list[tuple[str, int]]) -> str:
    return ", ".join(name + (f" ({n} times)" if n > 1 else "") for name, n in pairs)


def look_at(gone: dict) -> list[str]:
    """What the students confirm: it may be what they meant."""
    a = []
    if gone["citations"]:
        a.append(f"Citations deleted: {plural(gone['citations'])}. Is the sentence gone too, or does it now stand "
                 "without its source?")
    if gone["references"]:
        a.append(f"Cross-references deleted: {plural(gone['references'])}.")
    if gone["numbers"]:
        a.append(f"Caption numbers deleted: {plural(gone['numbers'])}.")
    for name in ("pictures", "tables", "equations"):
        if gone[name]:
            a.append(f"Fewer {name} than before: {gone[name]}.")
    if gone["squares"]:
        a.append(f"{gone['squares']} character(s) are now {SQUARE}: Word for the web cannot keep a symbol from a "
                 "symbol font. Put each back in desktop Word (Insert > Symbol).")
    return a


def steps(new: State, gone: dict, here_changed: bool, taken: bool) -> list[str]:
    """What to do next, in the order that works."""
    if blockers(gone):
        return ["Put right what is listed under \"Must be put right first\", in Word for the web.",
                "Download the copy again and run `word.py web-back FILE`."]
    s = []
    if not taken:
        if here_changed:
            s.append("The report here changed too since the copy went out, so one side's changes would be lost. "
                     "`word.py compare` the snapshot the copy came from with the report shows this side's; apply them "
                     "again afterwards with `word.py revise`. Then take the web version with `--take --replace`.")
        else:
            s.append("If the students agree with the changes: `word.py web-back FILE --take`.")
    if new.changes or new.comments:
        s.append(f"The copy holds {new.comments} comment(s) and {new.changes} tracked change(s): `word.py comments`, "
                 "then `word.py settle`" + (", then `word.py update`: numbers and lists are refreshed only when no "
                                            "tracked change is open." if new.changes else "."))
    typed = [f"{n} {what}" for n, what in gone["typed"] if n]
    if typed:
        s.append(f"Typed by hand, so they never move: {', '.join(typed)}. Make them Word's own: `word.py link "
                 "--dry-run`, then `word.py link`. A source that is not in the reference list yet is cited with "
                 "`word.py cite` or in a `word.py revise` file.")
    s.append("`word.py check`, then `word.py snapshot`.")
    return s


def as_text(name: str, base: str, items: list[dict], new: State, gone: dict, here_changed: bool, taken: bool) -> str:
    stop = blockers(gone)
    L = [f"# Back from Word for the web: {name}", "",
         f"{dt.datetime.now():%Y-%m-%d %H:%M}, against {base}, the version that went out."
         + (" It is now the workspace's report." if taken else " Nothing was changed."), ""]
    if stop:
        L += ["## Must be put right first", ""] + [f"- {x[0].upper()}{x[1:]}." for x in stop] + [""]
    look = look_at(gone)
    L += ["## Lost on the way", ""] + ([f"- {x}" for x in look] or [
        "Nothing: every citation, cross-reference, caption number, picture, table and equation is still there."]) + [""]
    L += ["## What to do, in this order", ""]
    L += [f"{n}. {x}" for n, x in enumerate(steps(new, gone, here_changed, taken), 1)] + [""]
    table = compare.table(items, base, name).splitlines()
    return "\n".join(L + ["## What the text says now", "", *table[2:]]) + "\n"


def back(proj, source: Path, base: Path | None, take: bool, replace: bool, visible: bool, out_file: Path | None,
         snapshot) -> int:
    """Returns 0, or 1 when the copy cannot be taken as it is."""
    intake.check_file(source)
    report, state = proj.paths["report"], workspace.web_copy(proj)
    if source.resolve() == report.resolve():
        raise ValueError("this file is the workspace's report itself; name the copy downloaded from the web")
    if base is None:
        if not state:
            raise RuntimeError("no copy went out with `word.py web-out`. Name the version it was made from: "
                               "`--base report/versions/FILE.docx`")
        base = proj.paths["snapshots"] / state["base"]
        if not base.exists() or wl.sha256(base) != state["sha256"]:
            raise RuntimeError(f"{base.name}, the version that went out, is missing or changed; name another with --base")
    for f in (source, report):
        if wl.own_lock_files(f):
            raise RuntimeError(f"{f.name} seems to be open in Word: save and close it first")
    if wl.sha256(source) == wl.sha256(base):
        raise ValueError(f"{source.name} is exactly the version that went out: nothing in it was edited. Is it an "
                         "older download, or the file that was uploaded? (`word.py web-out --cancel` if nothing is "
                         "to come back)")
    here_changed = not report.exists() or wl.sha256(report) != wl.sha256(base)
    with wl.WordSession(proj, visible=visible) as ws:
        ws.word.ScreenUpdating = False
        old, new = read(proj, ws, base), read(proj, ws, source)
    items, gone = compare.diff(old.rows, new.rows), lost(old, new)
    stop = blockers(gone)
    if take and not stop:
        if here_changed and not replace:
            raise RuntimeError(f"{report.name} changed here since {base.name} went out: taking the web version would "
                               "undo that. Look at both first (`word.py compare`); then --replace takes the web "
                               "version, with a snapshot of this one")
        fresh = refreshed(proj, source, new, visible)
        if here_changed and report.exists():
            snapshot(report, "before-web-back", "the report before the web version took its place")
        snapshot(source, "from-web", f"as it came back from Word for the web: {source.name}")
        report.parent.mkdir(parents=True, exist_ok=True)
        report.write_bytes(fresh.read_bytes())
        if state:
            clear(proj, state)
    taken = take and not stop
    text = as_text(source.name, base.name, items, new, gone, here_changed, taken)
    print(text)
    dest = out_file or proj.paths["checks"] / f"{dt.date.today().isoformat()}-web-back-{source.stem}.md"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(text, encoding="utf-8", newline="\n")
    print(f"written to {dest}")
    if take and stop:
        print("not taken: see \"Must be put right first\"")
    elif taken:
        print(f"{source.name} is now the workspace's report: {report}")
    return 1 if stop else 0


def refreshed(proj, source: Path, new: State, visible: bool) -> Path:
    """A test copy of the file, opened and saved by desktop Word, with every number and list
    updated unless a tracked change is open (an update would add changes of its own)."""
    copy = wl.make_test_copy(proj, "_web_back", source)
    with wl.edit(proj, copy, visible=visible) as (_, doc):
        if new.changes:
            return copy
        before = {(e["code"], e["story"]) for e in wl.field_errors(doc)}
        tracking = bool(doc.TrackRevisions)
        doc.TrackRevisions = False
        errors = [e for e in wl.update_all(doc)["errors"] if (e["code"], e["story"]) not in before]
        doc.TrackRevisions = tracking
        if errors:
            raise RuntimeError(f"updating the copy gives {len(errors)} new error(s), the first in {{{errors[0]['code']}}}; "
                               "nothing was taken")
    return copy
