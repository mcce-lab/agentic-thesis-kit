"""Tests for compare.py's parts that need no Word."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import compare  # noqa: E402
from test_docmap import WORDS, line  # noqa: E402


def rows(*texts):
    return [("1.1 A", t, t) for t in texts]


class TestDiff(unittest.TestCase):
    def test_changed_added_removed(self):
        got = compare.diff(rows("The first paragraph stays.", "The method are fast enough.", "Gone for good."),
                           rows("The first paragraph stays.", "The method is fast enough.", "Something else is new."))
        self.assertEqual([x["kind"] for x in got], ["changed", "removed", "added"])

    def test_nothing(self):
        self.assertEqual(compare.diff(rows("a", "b"), rows("a", "b")), [])
        self.assertIn("No paragraph differs", compare.table([], "a.docx", "b.docx"))

    def test_words_that_differ(self):
        self.assertEqual(compare.mark_words("The method are very slow", "The method is slow"),
                         ("The method **are very** slow", "The method **is** slow"))

    def test_added_words_keep_their_space(self):
        self.assertEqual(compare.mark_words("It attacks others.", "It attacks others. This is new."),
                         ("It attacks others.", "It attacks others. **This is new.**"))

    def test_a_number_that_word_moved_is_no_change(self):
        a = line("As  shows", fields=[(3, "[3]", "REF ref_a \\n")])
        b = line("As  shows", fields=[(3, "[7]", "REF ref_a \\n")])
        self.assertEqual(compare.same_numbers(a), compare.same_numbers(b))

    def test_another_source_is_a_change(self):
        a = line("As  shows", fields=[(3, "[3]", "REF ref_a \\n")])
        b = line("As  shows", fields=[(3, "[3]", "REF ref_b \\n")])
        got = compare.diff([self.row(a)], [self.row(b)])
        self.assertEqual([x["kind"] for x in got], ["changed"])
        self.assertIn("points to something else", compare.table(got, "a", "b"))

    @staticmethod
    def row(ln):
        return compare.Row("1.1 A", ln.shown, compare.same_numbers(ln), compare.any_numbers(ln, WORDS),
                           len({w for w in ln.owner if w >= 0}))

    def test_typed_numbers_that_became_live_are_only_counted(self):
        old = [line("Seen [2, 4], as Figure 3.1 shows."), line("Figure 3.1: A home network"), line("[1]"),
               line("Typed [2] twice.")]
        new = [line("Seen , , as Figure  shows.", fields=[(5, "[1]", "REF ref_a"), (7, "[3]", "REF ref_b"),
                                                       (19, "3-1", "REF _Ref1")]),
               line("Figure -. A home network.", fields=[(7, "3", "STYLEREF 1"), (8, "1", "SEQ Figure")]),
               line("", fields=[(0, "[4]", "REF ref_a")]), line("Typed [3] twice.")]
        self.assertEqual([x.text for x in map(self.row, new)],
                         ["Seen [1], [3], as Figure 3-1 shows.", "Figure 3-1. A home network.", "[4]", "Typed [3] twice."])
        got = compare.diff([self.row(x) for x in old], [self.row(x) for x in new])
        self.assertEqual([x["kind"] for x in got], ["numbers", "numbers", "numbers", "changed"])
        text = compare.table(got, "a", "b")
        self.assertIn("In 3 more paragraph(s) only the numbers differ", text)
        self.assertIn("1 paragraph(s) changed", text)


if __name__ == "__main__":
    unittest.main()
