"""Core helpers for driving desktop Microsoft Word through COM (pywin32).

Rules these helpers enforce (docs/decisions.md, D10):
- A document changes only through Word itself. Nothing here reads or writes a
  .docx file's internals; every change is made by Word's own object model.
- The template is read-only. Its SHA-256 (from the pack's profile) is checked
  before and after every run, and the helpers refuse to open the template, or
  a snapshot, for editing.
- Each run starts its own Word instance and quits only that instance, so the
  user's own Word windows are never touched. Documents are closed without
  saving unless a save was asked for.

Every helper takes the Project (workspace.load()) so that paths and names come
from the workspace and the pack, never from this file.
"""
from __future__ import annotations

import gc
import os
import re
import time
import zipfile
from contextlib import contextmanager
from pathlib import Path

import psutil
import pythoncom
import win32com.client
import win32process

from workspace import Project, sha256, web_copy  # noqa: F401  (sha256 re-exported for callers)

# --------------------------------------------------------------------------
# Word constants (no type library needed)
# --------------------------------------------------------------------------
wdDoNotSaveChanges = 0
wdAlertsNone = 0
wdCharacter = 1
wdCollapseEnd = 0
wdExportFormatPDF = 17
wdExportOptimizeForPrint = 0
wdExportAllDocument = 0
wdExportFromTo = 3
wdExportDocumentContent = 0
wdExportCreateHeadingBookmarks = 1
wdAlignParagraphJustify = 3
wdAlignRowCenter = 1
wdNoHighlight = 0
wdUndefined = 9999999
wdWithInTable = 12
wdFieldRef = 3
wdFieldSequence = 12


def heading_style_constant(level: int) -> int:
    """WdBuiltinStyle constant for Heading 1..9."""
    if not 1 <= level <= 9:
        raise ValueError("heading level must be 1..9")
    return -(level + 1)


# --------------------------------------------------------------------------
# The template check and test copies
# --------------------------------------------------------------------------
class TemplateChanged(RuntimeError):
    """The read-only template no longer has the hash its profile records."""


def check_template(proj: Project, quiet: bool = False) -> str:
    """Raise TemplateChanged unless the pack's template, and the workspace's
    read-only copy of it, both still have the profile's SHA-256."""
    want = proj.profile.sha256
    for path in {proj.profile.template_file.resolve(), proj.paths["template"].resolve()}:
        if not path.exists():
            if path == proj.profile.template_file.resolve():
                raise TemplateChanged(f"the pack's template is missing: {path}")
            continue
        digest = sha256(path)
        if digest != want:
            raise TemplateChanged(
                f"TEMPLATE CHANGED: {path} has SHA-256 {digest}, but the profile says {want}. "
                "Stop: the template must never change. Restore it (from the pack, or from git) "
                "before doing anything else.")
    if not quiet:
        print(f"[template] unchanged (sha256 {want[:12]}...)")
    return want


def make_test_copy(proj: Project, name: str, source: Path | None = None) -> Path:
    """Byte copy of the template (default) or another .docx into the test folder.
    The source is only read, never opened for writing; a copy of the template is
    checked against the profile's hash."""
    source = Path(source) if source else proj.paths["template"]
    proj.test_dir.mkdir(parents=True, exist_ok=True)
    dest = proj.test_dir / (name if name.lower().endswith(".docx") else name + ".docx")
    if proj.is_protected(dest):
        raise PermissionError(f"refusing to write {dest}")
    data = source.read_bytes()
    if source.resolve() in {proj.paths["template"].resolve(), proj.profile.template_file.resolve()}:
        import hashlib
        if hashlib.sha256(data).hexdigest() != proj.profile.sha256:
            raise TemplateChanged("the template does not match its profile's hash; not copying it")
    try:
        dest.write_bytes(data)
    except PermissionError:
        # still open in a Word that an interrupted run left behind: the engine's own
        # reference copies (their names start with "_") just take another name
        if not name.startswith("_"):
            raise
        dest = dest.with_name(f"{dest.stem}_{os.getpid()}.docx")
        dest.write_bytes(data)
    return dest


def lock_files(folder: Path) -> list[Path]:
    """Word's owner/lock files (~$name.docx) in a folder."""
    return sorted(Path(folder).glob("~$*"))


BAD_PASSWORD = {5408, 5273}          # Word's error numbers for a wrong password
_GENERAL_OPTIONS = "In Word: File > Save As > Browse > Tools > General Options, "
ASKS = {"password": f"it has a password for changing it. {_GENERAL_OPTIONS}empty 'Password to modify', and save",
        "recommended": f"it recommends opening it read-only. {_GENERAL_OPTIONS}untick 'Read-only recommended', and save"}


def asks_first(path: Path) -> str:
    """What Word asks before it opens this file: for the 'password' to change it (also when it
    is opened to be read), or whether to follow the 'recommended' read-only (not when it is).
    '' for nothing. Read from the file's settings; nothing is written. Word would ask in a
    window that nobody sees, and wait."""
    try:
        with zipfile.ZipFile(path) as z:
            found = re.search(rb"<w:writeProtection\b[^>]*>", z.read("word/settings.xml"))
    except (OSError, KeyError, zipfile.BadZipFile):
        return ""
    if not found:
        return ""
    return "password" if re.search(rb"w:hash(Value)?=", found.group()) else "recommended"


def protection(doc) -> str:
    """What stops a document from being changed, and how the students take it off ('' for nothing)."""
    asks = asks_first(Path(doc.FullName))
    if asks:
        return ASKS[asks]
    if doc.ProtectionType != -1:                 # wdNoProtection
        return "its editing is restricted. In Word: Review > Restrict Editing > Stop Protection, and save"
    try:
        final = bool(doc.Final)
    except Exception:  # noqa: BLE001 - an old file format has no such mark
        final = False
    return "it is marked as final. In Word: File > Info > Protect Document > Mark as Final (again), and save" \
        if final else ""


def refuse_while_out(proj: Project) -> None:
    """The report is not changed here while a copy of it is being edited on the web (D70):
    nothing could put the two together again."""
    state = web_copy(proj)
    if state:
        raise RuntimeError(f"a copy of the report is out in Word for the web since {state.get('date')}. Bring it back "
                           "first (`word.py web-back FILE`), or give it up with `word.py web-out --cancel`")


def own_lock_files(path: Path) -> list[Path]:
    """The lock file of one document. Word names it "~$" plus the file name,
    without its first one or two characters when the name is long."""
    path = Path(path)
    names = {f"~${path.name}", f"~${path.name[1:]}", f"~${path.name[2:]}"}
    return [p for p in lock_files(path.parent) if p.name in names]


# --------------------------------------------------------------------------
# A Word instance of our own
# --------------------------------------------------------------------------
def _detach(obj) -> None:
    """Release a COM object now, so that a caller who still holds it gets a
    Python error instead of a call into a Word that has quit. A document
    object kept alive past its session made the next Word session crash."""
    try:
        if obj is not None and "_oleobj_" in obj.__dict__:
            obj.__dict__["_oleobj_"] = None
    except Exception:
        pass


def _detach_all(keep) -> None:
    """Release every Word object that Python still holds (a paragraph in a list, a style
    in a dict), except `keep`. One of them is enough to keep Word from quitting."""
    for obj in gc.get_objects():
        try:
            if type(obj).__module__.startswith("win32com.") and obj is not keep:
                _detach(obj)
        except Exception:  # noqa: BLE001 - an object that cannot be looked at is not ours
            pass


def _word_pids() -> set[int]:
    return {p.pid for p in psutil.process_iter(["name"]) if (p.info["name"] or "").upper() == "WINWORD.EXE"}


class WordSession:
    """A Word instance started by us. Use as a context manager:

        with WordSession(proj) as ws:
            doc = ws.open(path)            # editable
            ...
            ws.save(doc)
        # every document closed without saving, instance quit, template re-checked

    Any Word process that was running before is left alone.
    """

    def __init__(self, proj: Project, visible: bool = True, check: bool = True):
        self.proj = proj
        self.visible = visible
        self.check = check
        self.word = None
        self.pid: int | None = None
        self._others: set[int] = set()
        self._docs: list = []      # open documents
        self._opened: list = []    # every document object handed out (detached on exit)

    def __enter__(self) -> "WordSession":
        if self.check:
            check_template(self.proj)
        pythoncom.CoInitialize()
        self._others = _word_pids()
        self.word = win32com.client.DispatchEx("Word.Application")  # always a new process
        new = _word_pids() - self._others
        self.pid = next(iter(new)) if len(new) == 1 else None
        self.word.Visible = self.visible
        self.word.DisplayAlerts = wdAlertsNone
        if self._others:
            print(f"[word] other Word processes left alone: {sorted(self._others)}")
        print(f"[word] started own Word instance, PID {self.pid}")
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        try:
            for doc in list(self._docs):
                try:
                    doc.Close(SaveChanges=wdDoNotSaveChanges)
                except Exception:
                    pass
            self._docs.clear()
            for doc in self._opened:
                _detach(doc)
            self._opened.clear()
            gc.collect()  # release unreachable COM objects while this Word still runs
            _detach_all(keep=self.word)
            try:
                self.word.Quit(SaveChanges=wdDoNotSaveChanges)
            except Exception:
                pass
            _detach(self.word)
            self.word = None
            self._wait_for_exit()
        finally:
            pythoncom.CoUninitialize()
            if self.check:
                check_template(self.proj)

    def _wait_for_exit(self, timeout: float = 12) -> None:
        """Every document is closed by now, so a Word that lingers holds nothing to lose."""
        if self.pid is None:
            return
        end = time.time() + timeout
        while time.time() < end:
            if not psutil.pid_exists(self.pid):
                print(f"[word] own instance {self.pid} has quit")
                return
            time.sleep(0.5)
        print(f"[word] WARNING: own instance {self.pid} still running after {timeout}s; ending it")
        try:
            psutil.Process(self.pid).kill()
        except psutil.Error:
            pass

    def _note_pid(self, doc) -> None:
        # Confirm the PID from the document window when the process diff was ambiguous.
        if self.pid is None:
            try:
                _, pid = win32process.GetWindowThreadProcessId(doc.ActiveWindow.Hwnd)
                if pid not in self._others:
                    self.pid = pid
            except Exception:
                pass

    def open(self, path: Path | str, read_only: bool = False):
        path = Path(path).resolve()
        if not path.exists():
            raise FileNotFoundError(path)
        if self.proj.is_protected(path) and not read_only:
            raise PermissionError(f"{path.name} is read-only (the template or a snapshot); open it with read_only=True")
        if not read_only and path == self.proj.paths["report"].resolve():
            refuse_while_out(self.proj)
        if not read_only and own_lock_files(path):
            locks = [p.name for p in own_lock_files(path)]
            raise RuntimeError(f"lock file {locks} next to {path.name}: is the document open in Word? Save and close it "
                               "first. If Word is not running at all, it stopped without cleaning up: delete that lock file.")
        asks = asks_first(path)
        if asks == "password" or (asks and not read_only):
            raise RuntimeError(f"{path.name} cannot be {'read' if read_only else 'changed'}: {ASKS[asks]}")
        try:
            # a password that is certainly wrong: Word then refuses a locked file at once, instead
            # of asking for its password in a window nobody sees; it is ignored for other files
            doc = self.word.Documents.Open(
                FileName=str(path), ConfirmConversions=False, ReadOnly=read_only,
                AddToRecentFiles=False, Visible=True, PasswordDocument="\u2013",
            )
        except Exception as e:  # noqa: BLE001 - com_error, whose text depends on Word's language
            info = getattr(e, "excepinfo", None)
            if info and (info[5] or 0) & 0xFFFF in BAD_PASSWORD:
                raise RuntimeError(f"{path.name} is locked with a password. In Word: File > Info > Protect Document > "
                                   "Encrypt with Password, empty the box, and save") from None
            raise
        locked = "" if read_only else protection(doc)
        if locked:
            doc.Close(SaveChanges=wdDoNotSaveChanges)
            raise RuntimeError(f"{path.name} cannot be changed: {locked}")
        if not read_only and doc.ReadOnly:
            doc.Close(SaveChanges=wdDoNotSaveChanges)
            raise RuntimeError(f"Word opened {path.name} read-only (is it open in another window?)")
        self._docs.append(doc)
        self._opened.append(doc)
        self._note_pid(doc)
        print(f"[word] opened {path.name} ({'read-only' if read_only else 'editable'})")
        return doc

    def adopt(self, doc) -> None:
        """Take charge of a document that Word itself made (a comparison's result): it is
        closed with the others."""
        self._docs.append(doc)
        self._opened.append(doc)

    def save(self, doc) -> None:
        path = Path(doc.FullName)
        if self.proj.is_protected(path) or doc.ReadOnly:
            raise PermissionError(f"refusing to save {path.name}")
        doc.Save()
        print(f"[word] saved {path.name}")

    def close(self, doc, save: bool = False) -> None:
        if save:
            self.save(doc)
        path = Path(doc.FullName)
        doc.Close(SaveChanges=wdDoNotSaveChanges)
        self._docs.remove(doc)
        time.sleep(0.5)
        left = own_lock_files(path)
        if left:
            print(f"[word] WARNING: lock file still present: {[p.name for p in left]}")


@contextmanager
def edit(proj: Project, path: Path | str, visible: bool = True):
    """Open one document for editing; save and close it if the block succeeds.
    If the block raises, the document is closed WITHOUT saving."""
    with WordSession(proj, visible=visible) as ws:
        doc = ws.open(path)
        yield ws, doc
        ws.close(doc, save=True)


# --------------------------------------------------------------------------
# Reading and changing text, through Word
# --------------------------------------------------------------------------
def style_name(p) -> str:
    """A paragraph's style display name without aliases."""
    return p.Style.NameLocal.split(",")[0].strip()


def para_text(p) -> str:
    """A paragraph's visible text without the paragraph and end-of-cell marks."""
    return p.Range.Text.rstrip("\r\x07")


def last_paragraphs_like(doc, text: str):
    """(index, paragraph) of the paragraphs whose text is `text`, ignoring case, from the end
    of the document backwards. One call reads the whole text, which is far faster than one
    call per paragraph; a section break also ends a paragraph, so the count from the end is
    only a guess, and each hit is checked against the paragraph itself."""
    texts = [t.lstrip("\x07") for t in doc.Content.Text.split("\r")]
    if texts and not texts[-1]:
        texts.pop()
    n, want = doc.Paragraphs.Count, text.strip().upper()
    for back, t in enumerate(reversed(texts)):
        if t.strip().upper() == want and n - back >= 1:
            p = doc.Paragraphs(n - back)
            if para_text(p).strip().upper() == want:
                yield n - back, p


def content_range(p):
    """The paragraph's range minus its paragraph mark / end-of-cell mark."""
    r = p.Range.Duplicate
    while r.End > r.Start and r.Text and r.Text[-1] in "\r\x07":
        r.MoveEnd(wdCharacter, -1)
    return r


def find_paragraphs(doc, text: str, how: str = "exact") -> list[int]:
    """1-based indices of paragraphs whose text matches (exact|startswith|contains)."""
    hits = []
    for i, p in enumerate(doc.Paragraphs, start=1):
        t = para_text(p).strip()
        if (how == "exact" and t == text) or (how == "startswith" and t.startswith(text)) or (
            how == "contains" and text in t
        ):
            hits.append(i)
    return hits


def replace_paragraph_text(doc, index: int, new_text: str, expect_old: str | None = None,
                           clear_highlight: bool = True) -> dict:
    """Replace the text of paragraph `index` (1-based) in place, keeping its style.

    - The paragraph mark (and so the paragraph style and its formatting) stays.
    - `expect_old` guards against editing the wrong paragraph.
    - Templates mark placeholders with highlighting; it is removed from the new
      text by default (no new text may be highlighted).
    - Refuses paragraphs that contain fields (they would be destroyed).
    """
    p = doc.Paragraphs(index)
    old = para_text(p)
    if expect_old is not None and old.strip() != expect_old.strip():
        raise ValueError(f"paragraph {index} is {old!r}, expected {expect_old!r}")
    r = content_range(p)
    if r.Fields.Count:
        raise ValueError(f"paragraph {index} contains {r.Fields.Count} field(s); not replacing")
    style_before = p.Style.NameLocal
    r.Text = new_text
    if clear_highlight:
        r.HighlightColorIndex = wdNoHighlight
    style_after = doc.Paragraphs(index).Style.NameLocal
    if style_after != style_before:
        raise RuntimeError(f"style changed {style_before!r} -> {style_after!r} in paragraph {index}")
    return {"index": index, "style": style_after, "old": old, "new": para_text(doc.Paragraphs(index))}


# --------------------------------------------------------------------------
# Comments and tracked changes in a returned report (read-only, D41)
# --------------------------------------------------------------------------
REVISION_KINDS = {1: "insertion", 2: "deletion", 3: "formatting", 4: "numbering", 5: "field display",
                  6: "reconcile", 7: "conflict", 8: "style", 9: "replacement", 10: "paragraph formatting",
                  11: "table formatting", 12: "section formatting", 13: "style definition", 14: "moved from",
                  15: "moved to", 16: "cell inserted", 17: "cell deleted", 18: "cells merged"}
wdOutlineLevelBodyText = 10
wdPageOfRange = 3                      # wdActiveEndPageNumber


def heading_above(rng) -> str:
    """The nearest heading at or above a range: its number and text ('2.3 Problem Statement')."""
    p = rng.Paragraphs(1)
    while p is not None:
        if p.OutlineLevel < wdOutlineLevelBodyText:
            num = p.Range.ListFormat.ListString or ""
            return f"{num} {para_text(p).strip()}".strip()
        p = p.Previous()
    return "(before the first heading)"


def clean(text: str) -> str:
    return " ".join((text or "").replace("\r", " ").replace("\x07", " ").replace("\x0b", " ").split())


def is_resolved(comment) -> bool:
    try:
        return bool(comment.Done)
    except Exception:  # noqa: BLE001 - an older file format has no such mark
        return False


def reworded(spans: list[tuple[int, int, int]]) -> list[list[int]]:
    """Which tracked changes are one change of wording. `spans`: (start, end, type) of each, in
    Word's order. New words that touch deleted words replace them: the new wording needs both
    accepted, the old one both rejected. Returns their numbers (T1 is 1), group by group."""
    groups: list[list[int]] = []
    last = None                                # the end of the change before, if it was of words
    for n, (a, b, kind) in enumerate(spans, 1):
        if kind not in (1, 2):                 # wdRevisionInsert, wdRevisionDelete
            continue
        if last is not None and a == last:
            groups[-1].append(n)
        else:
            groups.append([n])
        last = b
    return [g for g in groups if len({spans[n - 1][2] for n in g}) == 2]


def reworded_in(doc) -> list[list[int]]:
    changes = [doc.Revisions(i) for i in range(1, doc.Revisions.Count + 1)]
    return reworded([(r.Range.Start, r.Range.End, r.Type) for r in changes])


def comments_and_changes(doc) -> list[dict]:
    """Every comment (C1, C2, ...) and tracked change (T1, T2, ...), in document order,
    with its heading and page. The numbers are Word's own order of each. `with`: the other
    tracked changes that are one change of wording with this one.
    Reads only: nothing is accepted, rejected or saved."""
    out = []
    for i in range(1, doc.Comments.Count + 1):
        c = doc.Comments(i)
        scope = c.Scope
        out.append({"id": f"C{i}", "kind": "comment", "resolved": is_resolved(c), "start": scope.Start, "author": c.Author, "text": clean(c.Range.Text),
                    "on": clean(scope.Text), "heading": heading_above(scope),
                    "page": scope.Information(wdPageOfRange)})
    partners = {n: [m for m in g if m != n] for g in reworded_in(doc) for n in g}
    for i in range(1, doc.Revisions.Count + 1):
        r = doc.Revisions(i)
        rng = r.Range
        out.append({"id": f"T{i}", "kind": REVISION_KINDS.get(r.Type, f"change type {r.Type}"), "start": rng.Start,
                    "author": r.Author, "text": clean(rng.Text), "on": "", "heading": heading_above(rng),
                    "with": [f"T{m}" for m in partners.get(i, [])],
                    "page": rng.Information(wdPageOfRange)})
    return sorted(out, key=lambda x: x["start"])


# --------------------------------------------------------------------------
# Tables: kept whole, and the optional table design (workspace settings)
# --------------------------------------------------------------------------
def apply_table_settings(t, report: dict) -> None:
    """Apply the workspace's table settings to a chapter table:
    - the first row is the table's header row (Word's "Repeat as header row"), which
      screen readers announce with each cell and Word repeats on a new page;
    - table_design: a Word built-in table style and its options, as Word's Table
      Design gallery applies it (a supervisor or project choice, never the pack's);
    - keep_tables_whole: rows never break across pages, and every row but the
      last keeps with the next (invisible; only affects page breaks).
    Applying a design resets the row break setting and the table's centring, so
    both are put back."""
    design = report.get("table_design")
    if design:
        left = t.Rows.LeftIndent
        t.Style = design["style"]
        for k, v in (design.get("options") or {}).items():
            setattr(t, k, bool(v))
        t.Rows.Alignment = wdAlignRowCenter
        t.Rows.LeftIndent = left
    if report.get("keep_tables_whole", True):
        t.Rows.AllowBreakAcrossPages = False
        for r in range(1, t.Rows.Count):
            t.Rows(r).Range.ParagraphFormat.KeepWithNext = True
    if t.Rows.Count > 1:
        t.Rows(1).HeadingFormat = True


def table_problems(t, report: dict) -> list[str]:
    """How a chapter table differs from the workspace's table settings."""
    out = []
    if t.Rows.Count > 1 and not t.Rows(1).HeadingFormat:
        out.append("its first row is not marked as a header row (Repeat as header row), which screen readers "
                   "need; `word.py tables` sets it")
    design = report.get("table_design")
    if design:
        name = t.Style.NameLocal if t.Style else None
        if name != design["style"]:
            out.append(f"table style {name!r}, but the workspace's table design is {design['style']!r}")
        for k, v in (design.get("options") or {}).items():
            if bool(getattr(t, k)) != bool(v):
                out.append(f"{k} = {bool(getattr(t, k))}, the table design says {bool(v)}")
        if t.Rows.Alignment != wdAlignRowCenter:
            out.append(f"rows aligned {t.Rows.Alignment}, not centred")
    if report.get("keep_tables_whole", True) and t.Rows.AllowBreakAcrossPages:
        out.append("rows may break across pages (keep_tables_whole is on)")
    return out


# --------------------------------------------------------------------------
# Update everything (select all + F9, then the table of contents and the lists)
# --------------------------------------------------------------------------
def story_ranges(doc):
    for story in doc.StoryRanges:
        r = story
        while r is not None:
            yield r
            try:
                r = r.NextStoryRange
            except Exception:
                r = None


def update_all(doc) -> dict:
    """Update every field in every story, then the table of contents and the
    lists of figures and tables ("Update entire table"), then page numbers."""
    doc.Repaginate()
    n_fields = 0
    for r in story_ranges(doc):
        n_fields += r.Fields.Count
        r.Fields.Update()
    for toc in doc.TablesOfContents:
        toc.Update()
    for tof in doc.TablesOfFigures:
        tof.Update()
    doc.Repaginate()
    for toc in doc.TablesOfContents:
        toc.UpdatePageNumbers()
    for tof in doc.TablesOfFigures:
        tof.UpdatePageNumbers()
    errors = field_errors(doc)
    print(f"[update] {n_fields} fields, {doc.TablesOfContents.Count} table(s) of contents, "
          f"{doc.TablesOfFigures.Count} list(s) of figures/tables updated; {len(errors)} 'Error!' results")
    return {"fields": n_fields, "errors": errors}


def field_errors(doc) -> list[dict]:
    """Fields whose result shows 'Error!' (in all stories)."""
    out = []
    for r in story_ranges(doc):
        for f in r.Fields:
            try:
                res = f.Result.Text
            except Exception:
                continue
            if "Error!" in res:
                out.append({"code": f.Code.Text.strip(), "result": res.strip()[:80], "start": f.Result.Start,
                            "story": r.StoryType})
    return out


# --------------------------------------------------------------------------
# PDF export for visual checks
# --------------------------------------------------------------------------
def export_pdf(doc, out: Path | str, from_page: int | None = None, to_page: int | None = None) -> Path:
    out = Path(out).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)
    kw = dict(OutputFileName=str(out), ExportFormat=wdExportFormatPDF, OpenAfterExport=False,
              OptimizeFor=wdExportOptimizeForPrint, Item=wdExportDocumentContent, IncludeDocProps=True,
              KeepIRM=True, CreateBookmarks=wdExportCreateHeadingBookmarks, DocStructureTags=True,
              BitmapMissingFonts=True, UseISO19005_1=False)
    if from_page:
        kw.update(Range=wdExportFromTo, From=from_page, To=to_page or from_page)
    else:
        kw.update(Range=wdExportAllDocument)
    doc.ExportAsFixedFormat(**kw)
    print(f"[pdf] wrote {out}")
    return out


def pdf_pages_to_png(pdf: Path | str, out_dir: Path | str, pages: list[int] | None = None,
                     dpi: int = 110) -> list[Path]:
    """Render PDF pages (1-based) to PNG with PyMuPDF, for checks by eye."""
    import pymupdf
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open(str(pdf))
    pages = pages or list(range(1, doc.page_count + 1))
    files = []
    for n in pages:
        pix = doc[n - 1].get_pixmap(dpi=dpi)
        f = out_dir / f"{Path(pdf).stem}_p{n:02d}.png"
        pix.save(str(f))
        files.append(f)
    return files
