"""Tests for intake.py's parts that need no Word: a chapter's text as a draft, titles, the order of work."""
import sys
import tempfile
import types
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import docmap  # noqa: E402
import intake  # noqa: E402
import wordlib as wl  # noqa: E402
from test_docmap import LABELS, WORDS, line  # noqa: E402

OUTLINE = types.SimpleNamespace(label="Chapter")
KEYS = {1: "mirsky2018kitsune", 2: "meidan2018nbaiot"}
BMS = {"ref_mirsky2018kitsune": "mirsky2018kitsune"}
KNOWN = {("figure", "3-1"), ("section", "3-2")}


def draft(ln, keys=KEYS):
    return intake.draft_text(ln, BMS, keys, OUTLINE, LABELS, KNOWN, WORDS)


class DraftText(unittest.TestCase):
    def test_live_citation(self):
        self.assertEqual(draft(line("Seen in .", fields=[(8, "[4]", "REF ref_mirsky2018kitsune \\n \\h")])),
                         "Seen in [@mirsky2018kitsune].")

    def test_typed_citations_with_and_without_keys(self):
        self.assertEqual(draft(line("Seen [1], [2] twice.")),
                         "Seen [@mirsky2018kitsune], [@meidan2018nbaiot] twice.")
        self.assertEqual(draft(line("Seen [1], [7] twice.")), "Seen [1], [7] twice.")
        self.assertEqual(draft(line("Seen [1] twice."), keys={}), "Seen [1] twice.")

    def test_numbers_only_when_their_target_exists(self):
        self.assertEqual(draft(line("Figure 3.1 and Figure 3.9 show it, as Section 3.2 says.")),
                         "[XREF: Figure 3-1] and Figure 3.9 show it, as Section [XREF: 3.2] says.")

    def test_caption(self):
        ln = line("Figure 3.1: A home network [1]")
        cap = docmap.typed_caption(ln.text, LABELS)
        self.assertEqual(intake.caption_draft(ln, cap, BMS, KEYS, OUTLINE, LABELS, KNOWN, WORDS),
                         "A home network [@mirsky2018kitsune]")


class Titles(unittest.TestCase):
    def test_title_case(self):
        self.assertEqual(intake.title_case("RELATED WORK/LITERATURE REVIEW"), "Related Work/Literature Review")
        self.assertEqual(intake.title_case("THE INTERNET OF THINGS"), "The Internet of Things")
        self.assertEqual(intake.title_case("Use of IoT"), "Use of IoT")

    def test_clean_title(self):
        self.assertEqual(docmap.clean_title("Chapter 7: References:"), "REFERENCES")
        self.assertEqual(docmap.clean_title("6. Bibliography"), "BIBLIOGRAPHY")


class TypedLeft(unittest.TestCase):
    def test_counts_and_leaves_out(self):
        a = line("As [1] says, Section 3.2 and Figure 3.1 differ.", start=100)
        b = line("Figure 3.1: A home network", start=300)
        c = line("The template's own example, see Figure 1.1.", start=500)
        for ln in (a, b, c):
            ln.style = "Body"
        st = types.SimpleNamespace(generated=set(), captions={"Caption"})
        got = docmap.typed_left([a, b, c], types.SimpleNamespace(first=0, limit=9999), st, LABELS, WORDS, {c.shown})
        self.assertEqual({k: [t for _, t in v] for k, v in got.items()},
                         {"caption": ["Figure 3-1"], "citation": ["[1]"], "number": ["Section 3.2", "Figure 3.1"]})


class Steps(unittest.TestCase):
    BASE = {"file": "a.docx", "missing_styles": [], "comments": 0, "comments_open": 0, "changes": 0,
            "changed_styles": [], "sections": (4, 4), "wrong_styles": {}, "heading_problems": [], "managers": {},
            "entries": 0, "with_key": 0, "author_year": 0, "typed_captions": 0, "typed_citations": 0,
            "typed_mentions": 0, "no_caption": [], "floating": 0, "chapters": [], "title_left": []}

    def test_changes_come_before_the_styles_and_the_links(self):
        s = intake.steps({**self.BASE, "comments": 1, "comments_open": 1, "changes": 2, "wrong_styles": {"Normal": 3},
                          "entries": 2, "typed_citations": 4}, None)
        order = [next(i for i, t in enumerate(s) if w in t) for w in
                 ("word.py comments", "word.py settle", "word.py tidy", "lit.py match", "word.py link", "word.py revise")]
        self.assertEqual(order, sorted(order))

    def test_a_clean_report_has_only_the_last_two(self):
        self.assertEqual(len(intake.steps(self.BASE, None)), 2)

    def test_a_locked_file_comes_first(self):
        s = intake.steps({**self.BASE, "locked": "it is marked as final", "comments": 1}, None)
        self.assertIn("marked as final", s[0])

    def test_a_manager_and_typed_citations(self):
        s = intake.steps({**self.BASE, "managers": {"Zotero": 3}, "typed_citations": 2}, None)
        self.assertTrue(any("Zotero" in t and "2 more are typed by hand" in t for t in s))

    def test_another_template(self):
        s = intake.steps({**self.BASE, "missing_styles": ["Body"], "comments": 1}, None)
        self.assertIn("--keep-only", s[0])
        self.assertTrue(any("word.py export" in t for t in s) and not any("word.py tidy" in t for t in s))


class LockedFiles(unittest.TestCase):
    def asks(self, settings):
        with tempfile.TemporaryDirectory() as d:
            f = Path(d) / "x.docx"
            with zipfile.ZipFile(f, "w") as z:
                z.writestr("word/settings.xml", f"<w:settings>{settings}</w:settings>")
            if wl.asks_first(f) == "password":
                with self.assertRaises(ValueError):
                    intake.check_file(f)
            else:
                intake.check_file(f)
            return wl.asks_first(f)

    def test_what_word_would_ask(self):
        self.assertEqual(self.asks(""), "")
        self.assertEqual(self.asks('<w:documentProtection w:edit="readOnly" w:hash="x"/>'), "")   # Word opens it
        self.assertEqual(self.asks('<w:writeProtection w:recommended="1"/>'), "recommended")
        self.assertEqual(self.asks('<w:writeProtection w:cryptSpinCount="9" w:hash="x"/>'), "password")
        self.assertEqual(self.asks('<w:writeProtection w:hashValue="x"/>'), "password")

    def test_a_file_that_is_no_docx(self):
        with tempfile.TemporaryDirectory() as d:
            f = Path(d) / "x.docx"
            f.write_bytes(b"\xd0\xcf\x11\xe0")          # what Word writes for an encrypted document
            self.assertEqual(wl.asks_first(f), "")
            with self.assertRaises(ValueError):
                intake.check_file(f)


if __name__ == "__main__":
    unittest.main()
