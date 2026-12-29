"""Read-only audit of a report .docx against its template and the pack's profile.

    py engine/word.py audit PATH [--out FILE]

Both documents are opened READ-ONLY in a Word instance of our own and closed
without saving. Nothing is changed. The template is read from a fresh byte copy
whose hash is checked against the profile.

How paragraphs are classified
- template: still exactly as in the template (same style, same text including
  field codes). Its formatting belongs to the template, so the strict style
  rules are not applied to it; it is only counted.
- edited:   a template paragraph whose text was replaced in place (found by
  aligning the document with the template). It must use an allowed style;
  direct formatting the template's paragraph already had is the template's own.
- ours:     a paragraph that is not in the template. Every rule applies.
- generated: table of contents and lists of figures and tables, Word's output.

Levels: VIOLATION breaks a rule; WARNING is for a check by eye; EXPECTED is a
known item of the unchanged template. Exit code 1 if there is any violation.
"""
from __future__ import annotations

import argparse
import bisect
import datetime as dt
import difflib
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import wordlib as wl  # noqa: E402
import workspace  # noqa: E402
from workspace import Project, base_name  # noqa: E402

PARA_PROPS = ["Alignment", "LeftIndent", "RightIndent", "FirstLineIndent", "SpaceBefore", "SpaceAfter",
              "LineSpacingRule", "LineSpacing", "KeepWithNext", "KeepTogether", "PageBreakBefore", "WidowControl"]
FONT_PROPS = ["Name", "Size", "Bold", "Italic", "Underline", "Color", "AllCaps", "SmallCaps", "Hidden",
              "Superscript", "Subscript"]
# Set by hand for a reason (10 to the power 6 can be written in no other way): warnings, not violations.
EMPHASIS = {"Bold", "Italic", "Superscript", "Subscript"}
STYLE_LINKS = {"BaseStyle", "LinkStyle", "NextParagraphStyle"}
# In a table with a Word table design, the design's own formatting sets the header row's
# text colour and may toggle the bold of the header style. These come from the design.
TABLE_DESIGN_FONT = {"font.Color", "font.Bold"}


def rnd(v):
    return round(v, 2) if isinstance(v, float) else v


# --------------------------------------------------------------------------
# Collect what Word sees
# --------------------------------------------------------------------------
def key_text(p) -> str:
    """Paragraph text with field CODES instead of results, so that updating
    fields does not make a template paragraph look edited."""
    r = p.Range.Duplicate
    r.TextRetrievalMode.IncludeFieldCodes = True
    return same_codes(r.Text.rstrip("\r\x07"))


def same_codes(text: str) -> str:
    """Text with field codes, each code without the spaces around it: Word for the web saves
    `{ SEQ Figure }` as `{SEQ Figure}` (D71), and the field is the same."""
    return re.sub(r"(\x13) +| +([\x14\x15])", r"\1\2", text) if "\x13" in text else text


def collect_paragraphs(doc) -> list[dict]:
    sec_starts = [s.Range.Start for s in doc.Sections]
    tables = [(t.Range.Start, t.Range.End) for t in doc.Tables]
    out = []
    for i, p in enumerate(doc.Paragraphs, start=1):
        r = p.Range
        start, end, whole = r.Start, r.End, r.Text
        style = base_name(p.Style.NameLocal)
        text = whole.rstrip("\r\x07")
        # as many characters as positions: no field, so the text is also the text with field codes
        key = text if len(whole) == end - start else key_text(p)
        out.append({
            "i": i, "start": start, "end": end, "style": style,
            "section": bisect.bisect_right(sec_starts, start),
            "table": any(a <= start < b for a, b in tables),
            "text": text, "key": (style, key),
            "empty": text.replace("\x0c", "").replace("\x0b", "").strip() == "",
            "p": p,
        })
    return out


def style_values(st) -> dict:
    """The values of a style that direct formatting is compared with."""
    out = {}
    for group, obj, props in (("para", st.ParagraphFormat, PARA_PROPS), ("font", st.Font, FONT_PROPS)):
        for prop in props:
            try:
                out[f"{group}.{prop}"] = rnd(getattr(obj, prop))
            except Exception:
                pass
    return out


def own_words(r) -> list | None:
    """The parts of a paragraph's range without its equations and footnote marks, which
    have a look of their own. None when it holds neither."""
    marks = [(m.Range.Start, m.Range.End) for m in r.OMaths]
    for notes in (r.Footnotes, r.Endnotes):
        marks += [(n.Reference.Start, n.Reference.End) for n in notes]
    if not marks:
        return None
    out, at = [], r.Start
    for a, b in sorted(marks) + [(r.End, r.End)]:
        if a > at:
            out.append(r.Document.Range(at, a))
        at = max(at, b)
    return out


def para_direct_formatting(p, styles: dict | None = None) -> dict:
    """Paragraph and font properties that differ from the paragraph's style. `styles`
    keeps each style's values, so that they are read from Word once per document."""
    diffs = {}
    st = p.Style
    name = st.NameLocal
    if styles is None or name not in styles:
        values = style_values(st)
        if styles is not None:
            styles[name] = values
    else:
        values = styles[name]
    pf = p.Format
    for prop in PARA_PROPS:
        if f"para.{prop}" not in values:
            continue
        try:
            a, b = rnd(getattr(pf, prop)), values[f"para.{prop}"]
        except Exception:
            continue
        if a != b:
            diffs[f"para.{prop}"] = (a, b)
    r = wl.content_range(p)
    if r.End > r.Start:
        f = r.Font
        for prop in FONT_PROPS:
            if f"font.{prop}" not in values:
                continue
            try:
                a, b = rnd(getattr(f, prop)), values[f"font.{prop}"]
            except Exception:
                continue
            if a in ("", wl.wdUndefined) or a == float(wl.wdUndefined):
                diffs[f"font.{prop}"] = ("mixed", b)
            elif a != b:
                diffs[f"font.{prop}"] = (a, b)
        fonts = [k for k in diffs if k.startswith("font.")]
        parts = own_words(r) if fonts else None
        if parts is not None:
            for k in fonts:
                if all(rnd(getattr(x.Font, k[5:])) == values[k] for x in parts):
                    del diffs[k]
    return diffs


def style_signature(s) -> dict:
    sig = {"Type": s.Type}
    for name, get in [("BaseStyle", lambda: s.BaseStyle), ("NextParagraphStyle", lambda: s.NextParagraphStyle),
                      ("LinkStyle", lambda: s.LinkStyle)]:
        try:
            v = get()
            sig[name] = getattr(v, "NameLocal", v)
        except Exception:
            pass
    try:
        f = s.Font
        for prop in FONT_PROPS + ["Spacing", "Position", "Scaling"]:
            try:
                sig["font." + prop] = rnd(getattr(f, prop))
            except Exception:
                pass
    except Exception:
        pass
    try:
        pf = s.ParagraphFormat
        for prop in PARA_PROPS + ["OutlineLevel", "SpaceBeforeAuto", "SpaceAfterAuto"]:
            try:
                sig["para." + prop] = rnd(getattr(pf, prop))
            except Exception:
                pass
        try:
            sig["para.TabStops"] = tuple((rnd(t.Position), t.Alignment, t.Leader) for t in pf.TabStops)
        except Exception:
            pass
    except Exception:
        pass
    try:
        n = s.ListLevelNumber
        lt = s.ListTemplate
        if lt is not None and n:
            lv = lt.ListLevels(n)
            sig["list.level"] = n
            for prop in ["NumberFormat", "NumberStyle", "StartAt", "NumberPosition", "TextPosition",
                         "TabPosition", "Alignment", "TrailingCharacter", "ResetOnHigher"]:
                try:
                    sig["list." + prop] = rnd(getattr(lv, prop))
                except Exception:
                    pass
    except Exception:
        pass
    return sig


W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
PKG_NS = "{http://schemas.microsoft.com/office/2006/xmlPackage}"
# Parts of a definition that say how Word lists a style, not how it looks.
LISTING_ONLY = {W_NS + t for t in ("rsid", "semiHidden", "unhideWhenUsed", "qFormat", "uiPriority", "locked")}


# Styles that Word stores under another name than it shows.
STORED_AS = {"annotation text": "comment text", "annotation reference": "comment reference",
             "annotation subject": "comment subject", "normal table": "table normal"}
# Word adds this one itself when a document has tracked changes, and never lists it.
NEVER_LISTED = {"revision"}


def _canon(el, skip=frozenset()) -> str:
    """One XML element as text, without the parts in `skip` and without revision ids."""
    if el is None:
        return ""
    attrs = "".join(f" {k}={v!r}" for k, v in sorted(el.attrib.items()) if "rsid" not in k.lower())
    return f"<{el.tag}{attrs}>{(el.text or '').strip()}" + "".join(
        _canon(c, skip) for c in el if c.tag not in skip) + "</>"


def style_definitions(doc) -> dict:
    """Every style definition of a document, as Word itself writes it out in one call
    (Range.WordOpenXML; read-only). Keys: styles {name: definition with its numbering},
    based {name: base style's name}, shared (document defaults, theme fonts and colours)."""
    root = ET.fromstring(doc.Range(0, 1).WordOpenXML)
    parts = {}
    for p in root:
        data = p.find(PKG_NS + "xmlData")
        if data is not None and len(data):
            parts[p.get(PKG_NS + "name")] = data[0]
    st, num = parts["/word/styles.xml"], parts.get("/word/numbering.xml")
    abstract, nums = {}, {}
    if num is not None:
        skip = {W_NS + "nsid", W_NS + "tmpl"}
        for a in num.findall(W_NS + "abstractNum"):
            i = a.get(W_NS + "abstractNumId")
            abstract[i] = "".join(_canon(c, skip) for c in a if c.tag not in skip)
        for n in num.findall(W_NS + "num"):
            ref = n.find(W_NS + "abstractNumId").get(W_NS + "val")
            nums[n.get(W_NS + "numId")] = abstract.get(ref, "") + "".join(
                _canon(c) for c in n.findall(W_NS + "lvlOverride"))
    names, styles, based = {}, {}, {}
    for s in st.findall(W_NS + "style"):
        names[s.get(W_NS + "styleId")] = s.find(W_NS + "name").get(W_NS + "val").lower()
    for s in st.findall(W_NS + "style"):
        name = names[s.get(W_NS + "styleId")]
        text = _canon(s, LISTING_ONLY)
        for n in s.iter(W_NS + "numId"):
            v = n.get(W_NS + "val")
            text = text.replace(_canon(n), "<numbering>") + nums.get(v, f"numId {v}")
        styles[name] = text
        b = s.find(W_NS + "basedOn")
        if b is not None:
            based[name] = names.get(b.get(W_NS + "val"), "")
    theme = next((v for k, v in parts.items() if k.startswith("/word/theme/theme")), None)
    shared = _canon(st.find(W_NS + "docDefaults"))
    if theme is not None:
        for tag in ("clrScheme", "fontScheme"):
            shared += _canon(next(theme.iter(A_NS + tag), None))
    return {"styles": styles, "based": based, "shared": shared}


def styles_to_compare(ref_doc, cur_doc, names) -> tuple[set[str], set[str]]:
    """Which of `names` (as Word shows them) need the property-by-property comparison:
    those whose definition, or a base style's, is not identical in both documents. All
    of them when the shared defaults differ or a changed style cannot be named. Second,
    the styles of Word's own that the template does not define and the document now does:
    Word writes one in when it is first used (a footnote's, a web link's), so there is
    nothing to compare it with and nobody changed it."""
    try:
        a, b = style_definitions(ref_doc), style_definitions(cur_doc)
    except Exception:  # noqa: BLE001 - Word gave no XML: compare every style, as before
        return set(names), set()
    if a["shared"] != b["shared"]:
        return set(names), set()
    shown = {base_name(n).lower(): n for n in names}
    fresh = set(b["styles"]) - set(a["styles"])     # what is not one of `names` came with pasted text (`added_styles`)
    own = {shown[STORED_AS.get(n, n)] for n in fresh if STORED_AS.get(n, n) in shown}
    changed = {n for n in set(a["styles"]) | set(b["styles"])
               if a["styles"].get(n) != b["styles"].get(n)} - NEVER_LISTED - fresh
    if not changed:
        return set(), own
    while True:     # a style based on a changed one looks different too
        more = {n for d in (a, b) for n, base in d["based"].items() if base in changed} - changed - fresh
        if not more:
            break
        changed |= more - fresh
    out = set()
    for n in changed:
        n = STORED_AS.get(n, n)
        if n not in shown and n.endswith(" char"):
            n = n[:-len(" char")]           # the character half of a paragraph style
            n = STORED_AS.get(n, n)
        if n not in shown:
            return set(names), own
        out.add(shown[n])
    return out, own


def styles_in_use(doc) -> set[str]:
    """Paragraph styles of every paragraph in every story, table styles, and their base styles."""
    names, seen = set(), set()
    for r in wl.story_ranges(doc):
        for p in r.Paragraphs:
            names.add(p.Style.NameLocal)
    for t in doc.Tables:
        if t.Style is not None:
            names.add(t.Style.NameLocal)
    todo = list(names)
    while todo:
        n = todo.pop()
        if n in seen:
            continue
        seen.add(n)
        try:
            b = doc.Styles(n).BaseStyle
            bn = getattr(b, "NameLocal", b)
            if bn and bn not in seen:
                todo.append(bn)
        except Exception:
            pass
    return {base_name(n) for n in seen} | seen


def added_styles(doc, template_names: set[str], in_use: set[str] | None = None) -> tuple[list[str], list[str]]:
    """(used, unused) styles that the document has and the template does not. Text pasted from
    another document brings its styles along; most of them end up on nothing."""
    extra = [s for s in doc.Styles if s.NameLocal not in template_names]
    if not extra:
        return [], []
    in_use = styles_in_use(doc) if in_use is None else in_use
    used, unused = [], []
    for s in extra:
        name = s.NameLocal
        on = name in in_use or base_name(name) in in_use
        if not on and s.Type == 2:                   # wdStyleTypeCharacter: ask Word's Find
            f = doc.Content.Find
            f.ClearFormatting()
            f.Text, f.Format, f.Forward, f.Wrap = "", True, True, 0
            try:
                f.Style = s
                on = bool(f.Execute())
            except Exception:  # noqa: BLE001 - a style that cannot be searched for: treat it as used
                on = True
        elif not on and s.Type == 4:                 # wdStyleTypeList: Word does not say where one is used
            on = True
        (used if on else unused).append(name)
    return sorted(used), sorted(unused)


def page_setup_signature(sec) -> dict:
    ps = sec.PageSetup
    sig = {}
    for prop in ["PaperSize", "PageWidth", "PageHeight", "Orientation", "TopMargin", "BottomMargin", "LeftMargin",
                 "RightMargin", "Gutter", "HeaderDistance", "FooterDistance", "DifferentFirstPageHeaderFooter",
                 "OddAndEvenPagesHeaderFooter", "SectionStart", "VerticalAlignment", "MirrorMargins"]:
        try:
            sig[prop] = rnd(getattr(ps, prop))
        except Exception:
            pass
    return sig


def header_footer_signature(sec) -> dict:
    sig = {}
    for kind, coll in (("header", sec.Headers), ("footer", sec.Footers)):
        for idx, name in ((1, "primary"), (2, "first"), (3, "even")):
            try:
                hf = coll(idx)
                r = hf.Range.Duplicate
                r.TextRetrievalMode.IncludeFieldCodes = True
                sig[f"{kind}.{name}"] = {
                    "exists": hf.Exists, "linked": hf.LinkToPrevious,
                    "text": " ".join(r.Text.split()),
                    "styles": tuple(base_name(p.Style.NameLocal) for p in hf.Range.Paragraphs),
                }
                if kind == "footer":
                    pn = hf.PageNumbers
                    sig[f"{kind}.{name}"].update(numstyle=pn.NumberStyle, restart=pn.RestartNumberingAtSection,
                                                 start=pn.StartingNumber)
            except Exception as e:  # noqa: BLE001
                sig[f"{kind}.{name}"] = f"unreadable: {e}"
    return sig


def shown_part(a, b) -> tuple:
    """Two headers or footers as the audit compares them. One that is switched off in both
    documents prints on no page, so its text does not count: Word for the web rewrites a
    symbol in it (D71). Switching it on is still a difference."""
    if isinstance(a, dict) and isinstance(b, dict) and a.get("exists") is False and b.get("exists") is False:
        return tuple({k: v for k, v in x.items() if k not in ("text", "styles")} for x in (a, b))
    return a, b


def doc_settings(doc) -> dict:
    out = {}
    for name, get in [("CompatibilityMode", lambda: doc.CompatibilityMode),
                      ("DefaultTabStop", lambda: rnd(doc.DefaultTabStop)),
                      ("AutoHyphenation", lambda: doc.AutoHyphenation),
                      ("Sections", lambda: doc.Sections.Count),
                      ("AttachedTemplate", lambda: doc.AttachedTemplate.Name)]:
        try:
            out[name] = get()
        except Exception:
            pass
    return out


# --------------------------------------------------------------------------
# The audit
# --------------------------------------------------------------------------
class Report:
    def __init__(self):
        self.lines: list[str] = []
        self.counts = {"VIOLATION": 0, "WARNING": 0, "EXPECTED": 0}

    def head(self, title: str):
        self.lines += ["", title, "-" * len(title)]

    def add(self, level: str, msg: str):
        if level in self.counts:
            self.counts[level] += 1
        self.lines.append(f"  {level:<9} {msg}")

    def info(self, msg: str):
        self.lines.append(f"  {msg}")


def short(t: str, n: int = 70) -> str:
    t = t.replace("\x0c", "<page break>").replace("\x0b", "<line break>").replace("\x1e", "-").replace("\t", " ")
    t = t.replace("‎", "")
    return (t[:n] + "...") if len(t) > n else t


def classify(orig: list[dict], cur: list[dict], generated: set[str]) -> list[dict]:
    """Set cur[k]['kind'] to template / edited / ours / generated and, for
    edited paragraphs, cur[k]['orig'] to the matching template paragraph.
    Returns the template paragraphs that were removed."""
    def keys(ps):
        return [p["key"] if p["style"] not in generated else ("<generated>", "") for p in ps]
    sm = difflib.SequenceMatcher(a=keys(orig), b=keys(cur), autojunk=False)
    for p in cur:
        p["kind"] = "ours"
    removed = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            for a, b in zip(range(i1, i2), range(j1, j2)):
                cur[b]["kind"] = "template"
                cur[b]["orig"] = orig[a]
        elif tag == "replace":
            for a, b in zip(range(i1, i2), range(j1, j2)):
                cur[b]["kind"] = "edited"
                cur[b]["orig"] = orig[a]
            removed += orig[i1 + (j2 - j1):i2] if (i2 - i1) > (j2 - j1) else []
        elif tag == "delete":
            removed += orig[i1:i2]
    for p in cur:
        if p["style"] in generated:
            p["kind"] = "generated"
    return removed


def chapter_tables(proj: Project, ws, doc) -> list[tuple[int, object, str]]:
    """The document's chapter tables: each table right after a table caption that is
    not the template's own sample. Returns (number in the document, table, caption)."""
    ref_doc = ws.open(wl.make_test_copy(proj, "_tables_reference_template"), read_only=True)
    st = proj.styles(doc)
    cur = collect_paragraphs(doc)
    classify(collect_paragraphs(ref_doc), cur, st.generated)
    ws.close(ref_doc)
    by_start = {p["start"]: p for p in cur}
    out = []
    for k in range(1, doc.Tables.Count + 1):
        t = doc.Tables(k)
        before = doc.Range(t.Range.Start - 1, t.Range.Start - 1).Paragraphs(1)
        cap = by_start.get(before.Range.Start)
        if (cap is not None and cap["kind"] != "template"
                and base_name(before.Style.NameLocal) == st.table_caption):
            out.append((k, t, short(wl.para_text(before), 60)))
    return out


def set_chapter_tables(proj: Project, ws, doc) -> list[str]:
    """Apply the workspace's table settings to every chapter table (a header row, the
    table design, kept whole). Returns one line per table."""
    lines = []
    for k, t, cap in chapter_tables(proj, ws, doc):
        before = wl.table_problems(t, proj.report)
        wl.apply_table_settings(t, proj.report)
        after = wl.table_problems(t, proj.report)
        state = "already as set" if not before else f"set ({len(before)} setting(s) fixed)"
        lines.append(f"table {k} ({cap!r}): {state}" + (f"; STILL: {'; '.join(after)}" if after else ""))
    return lines


def wildcard_word(word: str) -> str:
    """'Figure' -> '<[Ff]igure' for Word's wildcard Find (start of a word)."""
    return f"<[{word[0].upper()}{word[0].lower()}]{re.escape(word[1:])}"


def run_audit(proj: Project, target: Path, visible: bool = False) -> tuple[str, int]:
    prof = proj.profile
    report = proj.report
    design = report.get("table_design")
    keep_whole = report.get("keep_tables_whole", True)
    ref_copy = wl.make_test_copy(proj, "_audit_reference_template")
    rep = Report()
    with wl.WordSession(proj, visible=visible) as ws:
        cur_doc = ws.open(target, read_only=True)
        ref_doc = ws.open(ref_copy, read_only=True)
        ws.word.ScreenUpdating = False
        st = proj.styles(cur_doc)
        title_section = prof.get("sections.title_page", 1)
        chapter_label = prof.get("numbering.chapter_label", "Chapter")
        appendix_label = prof.get("numbering.appendix_label", "Appendix")

        rep.lines += [f"AUDIT of {target.name}  ({dt.datetime.now():%Y-%m-%d %H:%M})",
                      f"Template: {prof.id} (hash checked), pack {proj.config['pack']}",
                      "Levels: VIOLATION = breaks a rule; WARNING = check by eye; EXPECTED = known template item"]

        # ---------------- 1. template comparison ----------------
        rep.head("1. Template comparison: styles, page setup, sections, headers and footers")
        ref_styles = {s.NameLocal: s for s in ref_doc.Styles}
        cur_styles = {s.NameLocal: s for s in cur_doc.Styles}
        n_diff = n_noise = 0
        look_at, words_own = styles_to_compare(ref_doc, cur_doc, ref_styles.keys() & cur_styles.keys())
        used_styles = styles_in_use(cur_doc) | styles_in_use(ref_doc) if look_at else set()
        for name, s in ref_styles.items():
            if name not in cur_styles:
                rep.add("VIOLATION", f"style removed or renamed: {name!r}")
                n_diff += 1
                continue
            if name not in look_at:    # its definition is identical in both documents
                continue
            a, b = style_signature(s), style_signature(cur_styles[name])
            changed = {k: (a.get(k), b.get(k)) for k in set(a) | set(b) if a.get(k) != b.get(k)}
            if changed and set(changed) <= STYLE_LINKS:
                if design and name == design["style"]:
                    rep.info(f"table design {name!r} in use: its BaseStyle/NextParagraphStyle are now "
                             "Word's own for a used table style; its formatting is unchanged")
                    continue
                if name not in used_styles:
                    # COM returns meaningless BaseStyle/LinkStyle values for built-in styles the
                    # document does not use; they shift with the order styles are read. Their fonts
                    # and paragraph formats are still compared like every style's.
                    n_noise += 1
                    continue
            if changed:
                n_diff += 1
                detail = "; ".join(f"{k}: {v[0]!r} -> {v[1]!r}" for k, v in sorted(changed.items()))
                rep.add("VIOLATION", f"style {name!r} differs from the template: {detail}")
        added, idle = added_styles(cur_doc, set(ref_styles))
        for name in added:
            n_diff += 1
            rep.add("VIOLATION", f"style added that the template does not have, and used: {name!r}")
        if idle:
            rep.add("WARNING", f"{len(idle)} style(s) added that the template does not have, used nowhere "
                               f"(`word.py tidy` removes the students' own): {', '.join(idle[:10])}"
                               + (" ..." if len(idle) > 10 else ""))
        if words_own:
            rep.info(f"{len(words_own)} of Word's own styles are in the document that the template does not define "
                     f"(a footnote or a web link brings its own): {', '.join(sorted(words_own)[:10])}")
        rep.info(f"{len(ref_styles)} styles compared, {n_diff} differ"
                 + (f"; {n_noise} unused built-in style(s) show only shifted BaseStyle/LinkStyle values "
                    "(Word automation noise, ignored)" if n_noise else ""))

        if cur_doc.Sections.Count != ref_doc.Sections.Count:
            rep.add("VIOLATION", f"sections: {cur_doc.Sections.Count}, the template has {ref_doc.Sections.Count}")
        for k in range(1, min(cur_doc.Sections.Count, ref_doc.Sections.Count) + 1):
            for label, fn in (("page setup", page_setup_signature), ("headers/footers", header_footer_signature)):
                a, b = fn(ref_doc.Sections(k)), fn(cur_doc.Sections(k))
                for key in sorted(set(a) | set(b)):
                    x, y = shown_part(a.get(key), b.get(key))
                    if x != y:
                        rep.add("VIOLATION", f"section {k} {label} {key}: template {x!r}, now {y!r}")
        rep.info(f"{ref_doc.Sections.Count} sections: page setup, margins, headers, footers and page numbering compared")
        a, b = doc_settings(ref_doc), doc_settings(cur_doc)
        for key in sorted(set(a) | set(b)):
            if a.get(key) != b.get(key):
                rep.add("VIOLATION", f"document setting {key}: template {a.get(key)!r}, now {b.get(key)!r}")
        rep.info("document settings compared: " + ", ".join(f"{k}={v!r}" for k, v in b.items()))

        # ---------------- classify paragraphs ----------------
        orig = collect_paragraphs(ref_doc)
        cur = collect_paragraphs(cur_doc)
        removed = classify(orig, cur, st.generated)
        kinds = {k: sum(1 for p in cur if p["kind"] == k) for k in ("template", "edited", "ours", "generated")}
        starts = [p["start"] for p in cur]

        def para_at(pos: int) -> dict:
            return cur[max(0, bisect.bisect_right(starts, pos) - 1)]

        # ---------------- 2. styles ----------------
        rep.head("2. Paragraph styles")
        rep.info(f"{len(cur)} paragraphs: {kinds['template']} unchanged template, {kinds['edited']} edited in place, "
                 f"{kinds['ours']} new, {kinds['generated']} generated (contents and lists); "
                 f"{len(removed)} template paragraphs removed")
        left = {}
        for p in cur:
            if p["kind"] == "template" and not p["empty"] and p["style"] in st.never:
                left[p["style"]] = left.get(p["style"], 0) + 1
        if left:
            rep.info("template instruction text still in its own styles (to be replaced): "
                     + ", ".join(f"{v} x {k}" for k, v in left.items()))
        for p in cur:
            if p["kind"] not in ("edited", "ours") or p["empty"]:
                continue
            allowed = st.allowed | (st.title_page if p["section"] == title_section else set())
            if p["style"] not in allowed:
                why = st.never.get(p["style"], "not a style the template uses for this")
                rep.add("VIOLATION", f"para {p['i']} ({p['kind']}) style {p['style']!r}: {why} | {short(p['text'])}")

        # ---------------- 3 + 4. justification and direct formatting ----------------
        rep.head("3. Justified text and 4. direct formatting")
        inherited = 0
        cur_values, ref_values = {}, {}    # each style's own values, read once per document
        table_styles = {st.table_caption, st.table_header, st.table_cell}
        for p in cur:
            if p["kind"] not in ("edited", "ours") or p["empty"]:
                continue
            para = p["p"]
            diffs = para_direct_formatting(para, cur_values)
            if p["style"] in st.justified and para.Format.Alignment != wl.wdAlignParagraphJustify:
                rep.add("VIOLATION", f"para {p['i']} [{p['style']}] not justified | {short(p['text'])}")
            if (keep_whole and p["style"] in table_styles
                    and "para.KeepWithNext" in diffs and diffs["para.KeepWithNext"][0]):
                # allowed: a chapter table's caption and rows keep together (keep_tables_whole)
                del diffs["para.KeepWithNext"]
            if (design and p["table"] and p["style"] in (st.table_header, st.table_cell)
                    and para.Range.Tables(1).Style is not None
                    and para.Range.Tables(1).Style.NameLocal == design["style"]):
                for k in TABLE_DESIGN_FONT & set(diffs):
                    del diffs[k]
            if p["style"] == st.reference:
                diffs.pop("font.Italic", None)  # the citation style sets venues in italics
            if p["kind"] == "edited" and p["orig"]["style"] == p["style"]:
                odiffs = para_direct_formatting(p["orig"]["p"], ref_values)
                same = {k for k in diffs if k in odiffs and odiffs[k] == diffs[k]}
                if same:
                    inherited += 1
                for k in same:
                    del diffs[k]
            for k, (a, b) in sorted(diffs.items()):
                level = "WARNING" if k.split(".")[1] in EMPHASIS else "VIOLATION"
                rep.add(level, f"para {p['i']} [{p['style']}] direct {k} = {a!r} (style: {b!r}) | {short(p['text'])}")
        if inherited:
            rep.info(f"{inherited} edited paragraph(s) keep direct formatting that the template's placeholder "
                     "already had (the template's own)")
        rep.info("checked every edited and new paragraph"
                 + ("; Keep with next on chapter table captions and rows is allowed (keep_tables_whole)"
                    if keep_whole else "")
                 + ("; the header colour and bold that the table design sets are allowed in its cells"
                    if design else ""))

        # ---------------- 4b. tables ----------------
        rep.head("4b. Tables")
        for k in range(1, cur_doc.Tables.Count + 1):
            t = cur_doc.Tables(k)
            before = cur_doc.Range(t.Range.Start - 1, t.Range.Start - 1).Paragraphs(1)
            cap = base_name(before.Style.NameLocal)
            name = t.Style.NameLocal if t.Style else None
            label = f"table {k} (after {cap!r} {short(wl.para_text(before), 40)!r})"
            cap_p = next((p for p in cur if p["start"] == before.Range.Start), None)
            if cap_p is not None and cap_p["kind"] == "template":
                rep.add("EXPECTED", f"{label}: the template's own sample table, unchanged")
                continue
            if cap == st.table_caption:
                for prob in wl.table_problems(t, report):
                    rep.add("VIOLATION", f"{label}: {prob}")
            elif design and name == design["style"]:
                rep.add("VIOLATION", f"{label}: has the chapter table design but is not a chapter table")
        rep.info(f"{cur_doc.Tables.Count} tables checked against the workspace's table settings "
                 f"(design: {design['style'] if design else 'the template sample look'}; "
                 f"kept whole: {'yes' if keep_whole else 'no'})")

        # ---------------- 5. headings ----------------
        rep.head("5. Heading outline")
        prev = 0
        typed = re.compile(rf"^\s*({re.escape(chapter_label)}\s+\d+|{re.escape(appendix_label)}\s+[a-z]\b"
                           r"|\d+(\.\d+)*\.?\s)", re.I)
        for p in cur:
            if p["style"] == st.unnumbered_title:
                rep.info(f"   [{p['style']}]   {short(p['text'], 60)}")
                prev = 0
                continue
            lvl = st.heading_level(p["style"])
            if not lvl:
                continue
            num = ""
            try:
                num = p["p"].Range.ListFormat.ListString
            except Exception:
                pass
            text = p["text"].replace("\x0c", "")
            rep.info(f"   {'  ' * (lvl - 1)}{num} {short(text, 60)}   [{p['style']}]")
            if lvl > prev + 1:
                rep.add("VIOLATION", f"para {p['i']}: {p['style']} after level {prev} skips a level")
            if typed.match(text):
                rep.add("VIOLATION", f"para {p['i']}: heading starts with a typed number | {short(text)}")
            if p["kind"] in ("edited", "ours") and lvl >= 3 and text.isupper() and len(text) > 3:
                rep.add("WARNING", f"para {p['i']}: heading typed in capitals (use title case) | {short(text)}")
            prev = lvl
        for p in cur:
            if p["kind"] == "ours" and p["style"] == st.body and not p["empty"]:
                b = p["p"].Range.Font.Bold
                if (b is True or b == -1) and len(p["text"].split()) <= 15:
                    rep.add("WARNING", f"para {p['i']}: short all-bold Body paragraph looks like a fake heading "
                                       f"| {short(p['text'])}")

        # ---------------- 6. highlighting ----------------
        rep.head("6. Highlighted text (template placeholders)")
        rng = cur_doc.Content
        f = rng.Find
        f.ClearFormatting()
        f.Text, f.Format, f.Highlight, f.Forward, f.Wrap = "", True, True, True, 0
        n_hl = 0
        while f.Execute() and n_hl < 1000:
            n_hl += 1
            p = para_at(rng.Start)
            txt = short(rng.Text, 50)
            if p["kind"] == "template":
                rep.add("EXPECTED", f"para {p['i']} template placeholder still highlighted: {txt!r}")
            else:
                rep.add("VIOLATION", f"para {p['i']} ({p['kind']}) highlighted text: {txt!r}")
            if rng.End <= rng.Start:
                break
            rng.Collapse(wl.wdCollapseEnd)
        if not n_hl:
            rep.info("no highlighted text")

        # ---------------- 7. field errors ----------------
        rep.head("7. Field results showing 'Error!'")
        errs = wl.field_errors(cur_doc)
        for e in errs:
            if e["story"] != 1:
                rep.add("VIOLATION", f"'Error!' in a header/footer/other story: {e['code']}")
                continue
            p = para_at(e["start"])
            where = f"para {p['i']} [{p['style']}] {short(p['text'], 50)}"
            if p["kind"] == "template":
                rep.add("EXPECTED", f"template's own example text (unchanged): {{{e['code']}}} | {where}")
            else:
                rep.add("VIOLATION", f"{{{e['code']}}} -> {e['result']!r} | {where}")
        if not errs:
            rep.info("none (results only change when fields are updated)")

        # ---------------- 8. captions and typed numbers ----------------
        rep.head("8. Captions, cross-references and citations made by Word")
        field_results = []
        for fl in cur_doc.Fields:
            try:
                field_results.append((fl.Result.Start, fl.Result.End))
            except Exception:
                pass
        field_results.sort()

        def in_field(pos: int) -> bool:
            k = bisect.bisect_right(field_results, (pos, float("inf"))) - 1
            while k >= 0:
                a, b = field_results[k]
                if a <= pos < b:
                    return True
                if b < pos - 2000:
                    break
                k -= 1
            return False

        fig_period = prof.get("captions.figure.final_period", True)
        n_cap = 0
        for p in cur:
            if p["style"] in st.captions and p["kind"] in ("edited", "ours") and not p["empty"]:
                n_cap += 1
                seq = [fl for fl in p["p"].Range.Fields if fl.Type == wl.wdFieldSequence]
                if not seq:
                    rep.add("VIOLATION", f"para {p['i']} caption without a SEQ field (typed number?) | "
                                         f"{short(p['text'])}")
                if p["style"] == st.figure_caption and fig_period and not p["text"].rstrip().endswith("."):
                    rep.add("VIOLATION", f"para {p['i']} figure caption does not end with a period")
        rep.info(f"{n_cap} new caption(s) checked for SEQ fields")

        words = [(prof.get("captions.figure.label", "Figure"), "figure number"),
                 (prof.get("captions.table.label", "Table"), "table number"),
                 (prof.get("numbering.section_label", "Section"), "section number"),
                 (chapter_label, "chapter number")]
        patterns = [(wildcard_word(w) + " [0-9A-Z]", what) for w, what in words]
        if proj.citation_style == "ieee":
            patterns += [(r"\[[0-9]{1,3}\]", "citation number"), (r"\[[0-9]{1,3}[,\-–][0-9]", "citation number")]
        n_typed = 0
        for pat, what in patterns:
            rng = cur_doc.Content
            f = rng.Find
            f.ClearFormatting()
            f.Text, f.MatchWildcards, f.Forward, f.Wrap, f.Format = pat, True, True, 0, False
            hits = 0
            while f.Execute() and hits < 2000:
                hits += 1
                p = para_at(rng.Start)
                if p["kind"] in ("edited", "ours") and p["style"] not in st.generated:
                    pos = rng.End - 1 if what != "citation number" else rng.Start + 1
                    if not in_field(pos):
                        n_typed += 1
                        rep.add("VIOLATION", f"para {p['i']} typed {what} {rng.Text!r} (not a Word field) | "
                                             f"{short(p['text'], 50)}")
                rng.Collapse(wl.wdCollapseEnd)
        rep.info("searched new text for typed figure, table, section and chapter numbers and typed citations")
        if n_typed:
            rep.info(f"{n_typed} number(s) typed by hand: `word.py link --dry-run` shows which ones Word can make")

        # ---------------- 9. what reviewing left in the file ----------------
        rep.head("9. Comments and tracked changes")
        n_open = sum(1 for k in range(1, cur_doc.Comments.Count + 1) if not wl.is_resolved(cur_doc.Comments(k)))
        n_rev = cur_doc.Revisions.Count
        if n_rev:
            rep.add("WARNING", f"{n_rev} tracked change(s) still open: accept or reject each one (`word.py settle`)")
        if cur_doc.TrackRevisions:
            rep.add("WARNING", "change tracking is on: Word marks every new edit (Review > Track Changes)")
        if cur_doc.Comments.Count:
            rep.add("WARNING", f"{cur_doc.Comments.Count} comment(s) in the file, {n_open} not resolved: delete them "
                               "before the report is handed in (`word.py settle --delete-comments all`)")
        if not (n_rev or cur_doc.Comments.Count or cur_doc.TrackRevisions):
            rep.info("none")

    c = rep.counts
    rep.lines += ["", "SUMMARY",
                  f"  {c['VIOLATION']} violation(s), {c['WARNING']} warning(s), {c['EXPECTED']} expected template item(s)",
                  "  RESULT: " + ("PASS (no violations)" if c["VIOLATION"] == 0 else "FAIL (see VIOLATION lines)")]
    return "\n".join(rep.lines) + "\n", (1 if c["VIOLATION"] else 0)


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("docx", type=Path)
    ap.add_argument("--out", type=Path, help="also write the report to this file")
    ap.add_argument("--visible", action="store_true", help="show the Word window while auditing")
    ap.add_argument("--workspace", type=Path)
    a = ap.parse_args()
    proj = workspace.load(a.workspace)
    text, code = run_audit(proj, a.docx.resolve(), visible=a.visible)
    sys.stdout.reconfigure(encoding="utf-8")
    print(text)
    if a.out:
        a.out.parent.mkdir(parents=True, exist_ok=True)
        a.out.write_text(text, encoding="utf-8")
    return code


if __name__ == "__main__":
    sys.exit(main())
