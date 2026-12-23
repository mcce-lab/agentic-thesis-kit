"""Tests for edits.py's parts that need no Word: reading an edits file, and the smallest
change that makes a paragraph read as asked."""
import sys
import tempfile
import types
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import docmap  # noqa: E402
import edits  # noqa: E402
from test_docmap import line  # noqa: E402

KEYS = {"ref_a2020": "a2020", "ref_b2021": "b2021"}


def taken_out(text, words):
    ln = line(text)
    a, b = edits.without(ln, text.index(words), text.index(words) + len(words))
    return text[:a] + text[b:]


class TestReworded(unittest.TestCase):
    def test_new_words_that_touch_deleted_ones(self):
        ins, gone, look = 1, 2, 3                                   # Word's types: insert, delete, a property
        self.assertEqual(edits.wl.reworded([(5, 9, gone), (9, 14, ins), (20, 25, ins)]), [[1, 2]])
        self.assertEqual(edits.wl.reworded([(5, 9, ins), (9, 14, gone), (14, 16, ins)]), [[1, 2, 3]])
        self.assertEqual(edits.wl.reworded([(5, 9, ins), (9, 12, look), (9, 14, gone)]), [[1, 3]])
        self.assertEqual(edits.wl.reworded([(5, 9, gone), (10, 14, ins)]), [])       # a space between them
        self.assertEqual(edits.wl.reworded([(5, 9, ins), (9, 14, ins)]), [])


class TestLocate(unittest.TestCase):
    OUTLINE = types.SimpleNamespace(where=lambda start: "3.1", references=types.SimpleNamespace(start=5000))

    def find(self, text, *texts, **kw):
        """The number of the paragraph found; the sixth and later ones are the reference list."""
        lines = [line(t, start=1000 * i) for i, t in enumerate(texts)]
        for i, ln in enumerate(lines, 1):
            ln.index = i
        return edits.locate(lines, self.OUTLINE, text, None, set(), **kw)[0].index

    def test_text_must_be_found_once(self):
        self.assertEqual(self.find("b c", "a b c", "d"), 1)
        for text in ("a", "z"):
            with self.assertRaises(edits.EditError):
                self.find(text, "a b", "c a")

    def test_a_paragraph_is_named_by_its_whole_text(self):
        texts = ("The Problem is old.", "THE PROBLEM", "It states The Problem.")
        self.assertEqual(self.find("The Problem", *texts, paragraph=True), 2)
        with self.assertRaises(edits.EditError):
            self.find("The Problem", *texts)

    def test_the_reference_list_comes_last(self):
        texts = ("Kitsune learns online.", "b", "c", "d", "e", "Y. Mirsky, Kitsune", "A. Else, Kitsune")
        self.assertEqual(self.find("Kitsune", *texts), 1)
        self.assertEqual(self.find("Mirsky", *texts), 6)


class TestTakingOut(unittest.TestCase):
    def test_one_space_goes_with_the_words(self):
        self.assertEqual(taken_out("One. Two. Three.", "Two."), "One. Three.")
        self.assertEqual(taken_out("One. Two.", "Two."), "One.")
        self.assertEqual(taken_out("One. Two.", "One."), "Two.")
        self.assertEqual(taken_out("a (very) long day", "(very)"), "a long day")

    def test_what_a_whole_paragraph_is(self):
        ln = line("One. Two.")
        self.assertTrue(edits.is_whole(ln, 0, 9))
        self.assertTrue(edits.is_whole(ln, 0, 8))        # only the full stop is missing
        self.assertFalse(edits.is_whole(ln, 0, 4))


def result(ln, new, a=0, b=None):
    """The line's text after its changes, and the changes themselves."""
    ch = edits.changes(ln, a, len(ln.text) if b is None else b, new, KEYS)
    s = ln.text
    for p, q, put in reversed(ch):
        s = s[:p] + put + s[q:]
    return s, ch


class TestLoad(unittest.TestCase):
    def read(self, text):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "e.yaml"
            p.write_text(text, encoding="utf-8")
            return edits.load(p)

    def test_kinds(self):
        got = self.read("- id: C1\n  find: a b\n  with: a c\n- insert_after: x\n  text: |\n    New.\n"
                        "- delete: y\n  to: z\n- style: t\n  as: heading 2\n- done: C4, C5\n  why: kept\n")
        self.assertEqual([e["kind"] for e in got], ["find", "insert after", "delete", "style", "done"])
        self.assertEqual(edits.comment_ids(got[0]), [1])
        self.assertEqual(edits.comment_ids(got[4]), [4, 5])

    def test_words_or_a_whole_paragraph_can_go(self):
        got = self.read("- find: a b\n  with:\n- delete: a b\n  whole paragraph: yes\n- delete: c\n")
        self.assertEqual([e["kind"] for e in got], ["find", "delete", "delete"])
        self.assertNotIn("with", got[0])
        self.assertEqual(got[1]["whole paragraph"].lower(), "yes")

    def test_every_problem_at_once(self):
        with self.assertRaises(edits.EditError) as c:
            self.read("- find: a\n- style: b\n  as: big\n- find: a\n  delete: b\n  with: c\n- delete: a\n  wiht: c\n")
        msg = str(c.exception)
        for part in ("edit 1 (find): needs with", "'big'", "edit 3: needs exactly one", "unknown wiht"):
            self.assertIn(part, msg)

    def test_a_thesis_text_needs_no_quotes(self):
        got = self.read("""\
- id: C4
  in: 3.10
  find: As [1] shows: "it works" #1
  with: [XREF: Table 3-1] lists: a, b   # a comment
- insert after: The text goes on
    in the next line: like this
  text: |
    One: [XREF: Figure 3-1].

    - find: this is text, not an edit
- find: "quoted: yes"
  with: 'it''s'
""")
        self.assertEqual(got[0]["in"], "3.10")
        self.assertEqual(got[0]["find"], 'As [1] shows: "it works" #1')
        self.assertEqual(got[0]["with"], "[XREF: Table 3-1] lists: a, b")
        self.assertEqual(got[1]["insert after"], "The text goes on in the next line: like this")
        self.assertEqual(got[1]["text"], "One: [XREF: Figure 3-1].\n\n- find: this is text, not an edit\n")
        self.assertEqual((got[2]["find"], got[2]["with"]), ("quoted: yes", "it's"))
        self.assertEqual(len(got), 3)

    def test_a_broken_file_says_where(self):
        with self.assertRaises(edits.EditError) as e:
            self.read("- find: a\n with: b\n  why: c\n")
        self.assertIn("near line", str(e.exception))

    def test_empty(self):
        with self.assertRaises(edits.EditError):
            self.read("edits: []\n")


class TestChanges(unittest.TestCase):
    def test_only_the_words_that_differ(self):
        s, ch = result(line("The method are fast enough."), "The method is fast enough.")
        self.assertEqual((s, ch), ("The method is fast enough.", [(11, 14, "is")]))

    def test_nothing_to_do(self):
        self.assertEqual(result(line("It can\u2019t \u201cwork\u201d."), "It can't \"work\".")[1], [])

    def test_a_citation_stays(self):
        ln = line("As  shows, it are slow.", fields=[(3, "[3]", "REF ref_a2020 \\n \\h")])
        for new in ("As [3] shows, it is slow.", "As [@a2020] shows, it is slow."):
            s, ch = result(ln, new)
            self.assertEqual(s, "As [3] shows, it is slow.")
            self.assertEqual(len(ch), 1)

    def test_a_citation_is_added_and_removed(self):
        ln = line("Attacks grow .", fields=[(13, "[3]", "REF ref_a2020 \\n \\h")])
        s, ch = result(ln, "Attacks grow [@b2021].")
        self.assertEqual(s, "Attacks grow [@b2021].")
        self.assertEqual([put for _, _, put in ch], ["[@b2021]"])
        s, _ = result(ln, "Attacks grow.")
        self.assertEqual(s, "Attacks grow.")

    def test_part_of_a_line(self):
        ln = line("One two three. One two four.")
        a, b = ln.find("two four")[0]
        self.assertEqual(result(ln, "two five", a, b)[0], "One two three. One two five.")

    def test_an_equation_stays(self):
        ln = line("The loss  is not next.", fields=[(9, "\U0001d465", docmap.MATH)])
        self.assertEqual(ln.shown, "The loss x is not next.")
        got = edits.changes(ln, 0, len(ln.text), "The loss x is small, not next.", {})
        self.assertEqual([(ln.text[a:b], new) for a, b, new in got], [("", "small, ")])
        got = edits.changes(ln, 0, len(ln.text), "The loss is not next.", {})
        self.assertTrue(any(ln.owner[i] >= 0 for a, b, _ in got for i in range(a, b)))    # `prepare` refuses this

    def test_a_marker_stays_whole(self):
        s, ch = result(line("The design is shown here."), "The design is shown in [XREF: Figure 3-1].")
        self.assertEqual(s, "The design is shown in [XREF: Figure 3-1].")
        self.assertEqual(len(ch), 1)
        s, _ = result(line("See the next chapter."), "See Chapter [XREF: 4].")
        self.assertEqual(s, "See Chapter [XREF: 4].")

    def test_the_mark_of_a_comment_keeps_its_place(self):
        ln = docmap.build_line([(10, "Attacks grow\x05 each year.", -1)], index=1, start=10, end=40)
        s, ch = result(ln, "Attacks grew in 2023.")
        self.assertEqual(s, "Attacks grew in 2023.")
        self.assertEqual(ln.pos[12], 23)       # one more than its offset: the mark sits between


class TestPick(unittest.TestCase):
    def test_forms(self):
        self.assertEqual(edits.pick("T1,T3-T5", "T", 6), [1, 3, 4, 5])
        self.assertEqual(edits.pick("all", "C", 3), [1, 2, 3])
        self.assertEqual(edits.pick(None, "C", 3), [])
        for bad in ("T9", "x", "C1"):
            with self.assertRaises(edits.EditError):
                edits.pick(bad, "T", 6)


if __name__ == "__main__":
    unittest.main()
