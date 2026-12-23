"""Report-wide link check (read-only): is everything linked and in sync?

    py engine/word.py xrefs PATH [--out FILE]

Opens the document read-only in a Word instance of our own and changes nothing.
Exit code 1 means at least one violation. For the whole document it checks:

 1. Every REF field (heading, figure, table and citation cross-references)
    points to a bookmark that exists, and shows what its target is now: a
    chapter heading "Chapter N", a section its number ("1.4.2"), a caption its
    label and number ("Figure 1-1", "Table 2.1"), a reference entry "[n]", its
    position in the list. No field anywhere shows "Error!", except in the
    template's own example text while it is unchanged (listed as expected, as
    the audit lists it).
 2. Every figure and table caption is cited at least once. Captions that are
    still the template's own samples are listed as expected.
 3. Every reference entry is cited, and the list is in order of first citation
    (if not: `word.py sync-refs`).
 4. The table of contents lists every heading, and the lists of figures and
    tables list every caption, with the same text.
 5. Every group of citations shows its numbers in ascending order, as IEEE does
    ("[12], [27], [29]"; if not: `word.py sort-cites`).
It also prints which chapter refers to which, for a review by eye. It cannot
judge whether a reference points to the item the sentence means.
"""
from __future__ import annotations

import bisect
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import audit  # noqa: E402
import bib as bibmod  # noqa: E402
import docmap  # noqa: E402
import refs  # noqa: E402
import wordlib as wl  # noqa: E402
import workspace  # noqa: E402
from workspace import Project, base_name  # noqa: E402


def norm(s: str) -> str:
    s = s.replace("‎", "").replace("\x1e", "-").replace("‑", "-").replace("\xa0", " ")
    return re.sub(r"\s+", " ", s).strip()


class Captions:
    """Caption parsing with the labels from the profile ("Figure", "Table")."""

    def __init__(self, proj: Project):
        self.fig = proj.profile.get("captions.figure.label", "Figure")
        self.tab = proj.profile.get("captions.table.label", "Table")
        labels = "|".join(re.escape(x) for x in (self.fig, self.tab))
        self._id = re.compile(rf"^({labels})\s*([0-9A-Z]+[-.][0-9]+)\.\s")
        self._body = re.compile(rf"^({labels})\s*[0-9A-Z]+[-.][0-9]+\.\s*")

    def id(self, text: str) -> tuple[str, str] | None:
        """'Figure 1\\x1e1. Text' -> ('Figure', '1-1'); 'Table 2.1. Text' -> ('Table', '2.1')."""
        m = self._id.match(norm(text))
        return (m.group(1), m.group(2)) if m else None

    def body(self, text: str) -> str:
        return norm(self._body.sub("", norm(text)))


def run_check(proj: Project, path: Path, visible: bool = False) -> tuple[str, int]:
    out: list[str] = []
    P = out.append
    bad: list[str] = []
    expected: list[str] = []
    cap = Captions(proj)
    with wl.WordSession(proj, visible=visible) as ws:
        tpl = ws.open(wl.make_test_copy(proj, "_xrefs_reference_template"), read_only=True)
        tst = proj.styles(tpl)
        tpl_captions = {cap.body(wl.para_text(p)) for p in tpl.Paragraphs if wl.style_name(p) in tst.captions}
        # the template's paragraphs, with field codes: an 'Error!' in one of them, still unchanged,
        # is the template's own example text (as the audit treats it), not the students'
        # (read only when the report shows one)
        tpl_keys: set | None = None
        doc = ws.open(path, read_only=True)
        st = proj.styles(doc)
        doc.Bookmarks.ShowHidden = True
        paras = list(doc.Paragraphs)
        starts = [p.Range.Start for p in paras]

        def para_at(pos: int):
            return paras[bisect.bisect_right(starts, pos) - 1]

        # ---- structure ----------------------------------------------------
        h1 = []  # (start, label)
        headings = []  # (start, style, label, text)
        captions = []  # (start, label, number, text)
        for p in paras:
            s = wl.style_name(p)
            if st.heading_level(s) or s == st.unnumbered_title:
                t = wl.para_text(p).replace("\x0c", "").strip()
                if not t:
                    continue
                label = p.Range.ListFormat.ListString.strip()
                headings.append((p.Range.Start, s, label, t))
                if s == st.headings[0]:
                    h1.append((p.Range.Start, label.rstrip(".") or t))
            elif s in st.captions:
                cid = cap.id(wl.para_text(p))
                if cid:
                    captions.append((p.Range.Start, cid[0], cid[1], wl.para_text(p)))
        h1_starts = [s for s, _ in h1]

        def chap(pos: int) -> str:
            k = bisect.bisect_right(h1_starts, pos) - 1
            return "front" if k < 0 else h1[k][1]

        sub, ref_idx = refs.references_block(proj, doc)
        ref_entries = []  # (position n, bookmark lower, start)
        for n, i in enumerate(ref_idx, 1):
            r = doc.Paragraphs(i).Range
            names = [b.Name.lower() for b in r.Bookmarks if b.Name.lower().startswith(bibmod.BOOKMARK_PREFIX)]
            ref_entries.append((n, names[0] if names else None, r.Start))
        ref_by_bm = {bm: n for n, bm, _ in ref_entries if bm}
        refs_start = doc.Paragraphs(sub).Range.Start

        bms = {b.Name.lower(): (b.Name, b.Range.Start, b.Range.End) for b in doc.Bookmarks}

        lists = [(t.Range.Start, t.Range.End) for t in doc.TablesOfContents]
        lists += [(t.Range.Start, t.Range.End) for t in doc.TablesOfFigures]

        def in_lists(pos: int) -> bool:
            return any(a <= pos < b for a, b in lists)

        # ---- 1. every REF field --------------------------------------------
        kinds = Counter()
        matrix = defaultdict(Counter)  # source chapter -> Counter(target)
        cited_captions = Counter()
        cite_order = []
        n_ref = 0
        for f in doc.Fields:
            code = f.Code.Text.strip()
            res = f.Result.Text or ""
            pos = f.Code.Start
            if "Error!" in res:
                p_ = para_at(pos)
                if tpl_keys is None:
                    tpl_keys = {(base_name(p.Style.NameLocal), audit.key_text(p)) for p in tpl.Paragraphs}
                if (base_name(p_.Style.NameLocal), audit.key_text(p_)) in tpl_keys:
                    expected.append(f"'Error!' in {chap(pos)}, in the template's own example text (unchanged "
                                    f"until replaced): {{{code}}}")
                    continue
                bad.append(f"'Error!' in {chap(pos)}: {{{code}}} -> {res.strip()[:60]!r}")
            parts = code.split()
            if not parts or parts[0].upper() != "REF" or in_lists(pos):
                continue
            n_ref += 1
            tgt = parts[1].lower()
            switches = {x.lower() for x in parts[2:]}
            src = chap(pos)
            if tgt not in bms:
                bad.append(f"REF to a missing bookmark {parts[1]} in {src}: {{{code}}}")
                continue
            _, bstart, _ = bms[tgt]
            shown = norm(res)
            if tgt in ref_by_bm:
                kinds["citation"] += 1
                want = f"[{ref_by_bm[tgt]}]"
                if tgt not in cite_order:
                    cite_order.append(tgt)
                matrix[src]["References"] += 1
                if pos >= refs_start:
                    bad.append(f"citation inside the reference list: {{{code}}}")
            else:
                tp = para_at(bstart)
                s = wl.style_name(tp)
                if st.heading_level(s):
                    want = tp.Range.ListFormat.ListString.strip().rstrip(".")
                    kinds["chapter" if s == st.headings[0] else "section"] += 1
                    if "\\w" not in switches:
                        P(f"  note: heading reference without \\w (full context) in {src}: {{{code}}}")
                    matrix[src][chap(bstart)] += 1
                elif s in st.captions:
                    cid = cap.id(wl.para_text(tp))
                    want = f"{cid[0]} {cid[1]}" if cid else "?"
                    kinds[cid[0].lower() if cid else "caption"] += 1
                    if pos < tp.Range.Start or pos >= tp.Range.End:
                        cited_captions[tp.Range.Start] += 1
                    matrix[src][chap(bstart)] += 1
                else:
                    want = None
                    kinds["other"] += 1
                    P(f"  note: REF to a bookmark in a {s} paragraph, not checked: {{{code}}} shows {shown!r}")
            if want is not None and shown != norm(want):
                bad.append(f"{src}: {{{code}}} shows {shown!r}, but its target is now {want!r}")

        P(f"## 1. Cross-references: {n_ref} REF fields outside the lists: "
          + ", ".join(f"{k} {v}" for k, v in sorted(kinds.items())))
        P("   Links by chapter (from -> to: count):")
        for src in sorted(matrix, key=lambda c: (c != "front", c)):
            P(f"     {src}: " + ", ".join(f"{t} {n}" for t, n in sorted(matrix[src].items())))

        # ---- 2. every caption cited ----------------------------------------
        P(f"\n## 2. Captions: {len(captions)}")
        for start, label, num, text in captions:
            n = cited_captions[start]
            where = chap(start)
            if n:
                P(f"   {label} {num} ({where}): cited {n}x")
            elif cap.body(text) in tpl_captions:
                expected.append(f"{label} {num} ({where}) is the template's own sample, not cited")
                P(f"   {label} {num} ({where}): template sample, not cited (expected until replaced)")
            else:
                bad.append(f"{label} {num} ({where}) is never cited in the text")
                P(f"   {label} {num} ({where}): NOT CITED")

        # ---- typed by hand -------------------------------------------------
        known = {docmap.tidy(t) for t in re.split(r"[\r\x07]", tpl.Content.Text)}
        lines_ = docmap.read_lines(proj, doc)
        typed = docmap.typed_left(lines_, docmap.Outline(proj, lines_, st), st, docmap.labels_of(proj),
                                  docmap.mention_labels(proj), known)
        for kind, what in (("caption", "caption number(s)"), ("citation", "citation(s)"),
                           ("number", "figure, table, section or chapter number(s)")):
            if typed[kind]:
                some = ", ".join(dict.fromkeys(t for _, t in typed[kind][:8]))
                bad.append(f"{len(typed[kind])} {what} typed by hand, which no check can follow: {some} "
                           "(run `word.py link`)")

        # ---- 3. references -------------------------------------------------
        P(f"\n## 3. References: {len(ref_entries)} entries, {kinds['citation']} citation fields")
        uncited = [n for n, bm, _ in ref_entries if bm not in cite_order]
        # the template's sample entries, never synced
        tpl_samples = not ref_by_bm and ref_entries and all(
            docmap.tidy(wl.para_text(para_at(s))) in known for _, _, s in ref_entries)
        if tpl_samples:
            expected.append(f"{len(ref_entries)} reference entries are the template's samples (no citations yet)")
        elif not ref_by_bm and typed["citation"]:
            bad.append(f"the {len(ref_entries)} reference entries are typed by hand too: `word.py link` writes the "
                       "list from the bib")
        else:
            for n in uncited:
                bad.append(f"reference [{n}] is not cited anywhere (run sync-refs)")
            for n in [n for n, bm, _ in ref_entries if bm is None]:
                bad.append(f"reference [{n}] has no {bibmod.BOOKMARK_PREFIX} bookmark")
        order = [ref_by_bm[bm] for bm in cite_order]
        if order != sorted(order):
            first = next(i for i, (a, b) in enumerate(zip(order, sorted(order))) if a != b)
            bad.append(f"reference list not in order of first citation (first difference at citation {first + 1}): "
                       "run sync-refs")
        else:
            P("   list in order of first citation: yes; every entry cited: "
              + ("yes" if not uncited else ("template samples only" if tpl_samples else "no")))

        # ---- 4. table of contents and lists ----------------------------------
        P("\n## 4. Table of contents and lists")
        if doc.TablesOfContents.Count:
            toc = [norm(wl.para_text(p)).casefold() for p in doc.TablesOfContents(1).Range.Paragraphs]
            missing = [f"{lab} {t}" for s, _, lab, t in headings
                       if not in_lists(s) and not any(norm(t).casefold() in e for e in toc)]
            for m in missing:
                bad.append(f"heading missing from the table of contents: {m!r} (update the fields)")
            P(f"   table of contents: {len(toc)} lines, {len(headings)} headings, missing {len(missing)}")
        for t in doc.TablesOfFigures:
            lines = [norm(wl.para_text(p)) for p in t.Range.Paragraphs if norm(wl.para_text(p))]
            label = cap.fig if any(ln.startswith(cap.fig) for ln in lines) else cap.tab
            mine = [c for c in captions if c[1] == label]
            for _, lab, num, text in mine:
                body = cap.body(text).casefold()[:50]
                if not any(body in ln.casefold() for ln in lines):
                    bad.append(f"{lab} {num} missing from the list of {lab.lower()}s, or its text differs (update it)")
            P(f"   list of {label.lower()}s: {len(lines)} lines, {len(mine)} captions")

        # ---- 5. citation groups in ascending order ---------------------------
        groups = refs.citation_groups(proj, doc)
        unsorted = [g for g in groups if not refs.is_ascending(g)]
        P(f"\n## 5. Citation groups: {len(groups)}, out of order: {len(unsorted)}")
        for g in unsorted:
            ctx = norm(wl.para_text(para_at(g["start"])))[:60]
            where = "table cell" if doc.Range(g["start"], g["start"]).Information(wl.wdWithInTable) else "paragraph"
            bad.append(f"citation group not in ascending order in {chap(g['start'])}, {where} {ctx!r}: "
                       f"{', '.join(g['shown'])} (run sort-cites)")

        _refs = [k for k in bms if k.startswith("_ref")]
        referenced = set()
        for f in doc.Fields:
            parts = f.Code.Text.split()
            if len(parts) > 1 and parts[0].upper() in ("REF", "PAGEREF"):
                referenced.add(parts[1].lower())
        orphans = [bms[k][0] for k in _refs if k not in referenced]
        P(f"\n   _Ref bookmarks not used by any field (harmless): {len(orphans)}")
        ws.close(doc)

    P("\n## Expected (template samples)")
    P("\n".join("   " + e for e in expected) if expected else "   none")
    P(f"\n## Violations: {len(bad)}")
    P("\n".join("   " + b for b in bad) if bad else "   none")
    P("\nRESULT: " + ("PASS (no violations)" if not bad else "FAIL (see Violations)"))
    return "\n".join(out), (1 if bad else 0)


if __name__ == "__main__":
    proj_ = workspace.load()
    text, code = run_check(proj_, Path(sys.argv[1]).resolve())
    sys.stdout.reconfigure(encoding="utf-8")
    print(text)
    sys.exit(code)
