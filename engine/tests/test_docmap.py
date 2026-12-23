"""Tests for docmap.py's parts that need no Word: what students type where Word should make a field."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import docmap  # noqa: E402

LABELS = {"figure": "Figure", "table": "Table"}
WORDS = {**LABELS, "section": "Section", "chapter": "Chapter"}


def line(text, start=100, fields=()):
    """A Line whose text has fields at the given (offset, shown, code) places."""
    parts, at, pos = [], 0, start
    fs = []
    for k, (off, shown, code) in enumerate(fields):
        parts.append((pos, text[at:off], -1))
        pos += off - at
        fs.append(docmap.Field(pos, pos + len(shown) + 20, code, shown))
        parts.append((pos, shown, k))
        pos += len(shown) + 20
        at = off
    parts.append((pos, text[at:], -1))
    return docmap.build_line(parts, index=1, start=start, end=pos + len(text), fields=fs)


class TestText(unittest.TestCase):
    def test_find_ignores_spaces_and_quotes(self):
        ln = line("The \u201cedge\u201d\xa0device  can\u2019t train.")
        self.assertEqual(ln.find("\"edge\" device can't"), [(4, 24)])
        self.assertEqual(ln.find("Edge"), [])
        self.assertEqual(len(ln.find("Edge", ignore_case=True)), 1)

    def test_positions_skip_hidden_marks_and_fields(self):
        ln = docmap.build_line([(10, "ab\x05c", -1), (14, "[1]", 0), (60, " d", -1)], index=1, start=10, end=62)
        self.assertEqual(ln.text, "abc[1] d")
        self.assertEqual(ln.pos, [10, 11, 13, 14, 14, 14, 60, 61])
        self.assertEqual(ln.owner, [-1, -1, -1, 0, 0, 0, -1, -1])

    def test_empty_phrase_is_refused(self):
        with self.assertRaises(ValueError):
            docmap.phrase_re("  ")


class TestEquations(unittest.TestCase):
    def test_a_slanted_letter_takes_two_positions(self):
        ln = docmap.build_line([(10, "a \U0001d465 is", -1)], index=1, start=10, end=18)
        self.assertEqual(ln.pos, [10, 11, 12, 14, 15, 16])
        self.assertEqual(docmap.units("a \U0001d465 is"), 7)

    def test_it_reads_as_a_plain_letter(self):
        ln = line("The loss \U0001d465 is small [5].")
        self.assertEqual(ln.shown, "The loss x is small [5].")
        self.assertEqual(ln.find("loss x is"), [(4, 13)])


class TestCitations(unittest.TestCase):
    def cites(self, s):
        return [(c["text"], c["numbers"]) for c in docmap.typed_citations(line(s))]

    def test_forms(self):
        self.assertEqual(self.cites("a [1], b [2, 4] c"), [("[1]", [1]), ("[2, 4]", [2, 4])])
        self.assertEqual(self.cites("see [1]-[3]."), [("[1]-[3]", [1, 2, 3])])
        self.assertEqual(self.cites("see [1\u20133]."), [("[1\u20133]", [1, 2, 3])])
        self.assertEqual(self.cites("x [1], [2] and [5] y"), [("[1], [2] and [5]", [1, 2, 5])])
        self.assertEqual(self.cites("x [1][2] y"), [("[1][2]", [1, 2])])

    def test_not_citations(self):
        self.assertEqual(self.cites("an array a[i], a note [sic] and [see 3]"), [])

    def test_a_field_is_not_typed(self):
        ln = line("as shown  here", fields=[(9, "[3]", "REF ref_x \\n \\h")])
        self.assertEqual(ln.text, "as shown [3] here")
        self.assertEqual(docmap.typed_citations(ln), [])


class TestCaptions(unittest.TestCase):
    def test_typed_forms(self):
        for s, want in (("Figure 3.1: A home network", ("figure", "3-1", "A home network")),
                        ("Fig. 3-1. A home network", ("figure", "3-1", "A home network")),
                        ("Table 3\u20131 Methods used", ("table", "3-1", "Methods used")),
                        ("Figure 4: Results", ("figure", "4", "Results")),
                        ("TABLE 2.1. Datasets", ("table", "2-1", "Datasets"))):
            c = docmap.is_caption_text(s, LABELS)
            self.assertEqual((c["kind"], c["id"], c["text"]), want, s)

    def test_a_sentence_is_not_a_caption(self):
        self.assertIsNone(docmap.is_caption_text("Figure 3.1 shows a home network.", LABELS))
        self.assertIsNone(docmap.is_caption_text("The figure shows it.", LABELS))


class TestMentions(unittest.TestCase):
    def found(self, s):
        return [(m["kind"], m["id"], m["text"]) for m in docmap.typed_mentions(line(s), WORDS) if not m["other"]]

    def test_kinds(self):
        self.assertEqual(self.found("Figure 3.1 and Table 3-1, see Section 3.2.1 and Chapter 4."),
                         [("figure", "3-1", "Figure 3.1"), ("table", "3-1", "Table 3-1"),
                          ("section", "3-2-1", "Section 3.2.1"), ("chapter", "4", "Chapter 4")])
        self.assertEqual(self.found("(Fig. 2.3)"), [("figure", "2-3", "Fig. 2.3")])

    def test_another_works_section(self):
        self.assertEqual(self.found("Section 5 of [12] and [3, Section 2] say so; Table 2 in their paper too"), [])

    def test_a_field_is_not_typed(self):
        self.assertEqual(self.found("Figures are good"), [])
        ln = line("see  here", fields=[(4, "Figure 3\x1e1", "REF _Ref1 \\h")])
        self.assertEqual(docmap.typed_mentions(ln, WORDS), [])


class TestEntries(unittest.TestCase):
    def test_ieee(self):
        e = docmap.entry_parts("[4] A. Rahman and B. Costa, \u201cEdge detection of attacks,\u201d IEEE Access, vol. 9, "
                               "2021, doi: 10.1109/ACCESS.2021.1234567.")
        self.assertEqual((e["number"], e["title"], e["author"], e["year"], e["doi"]),
                         (4, "Edge detection of attacks", "Rahman", 2021, "10.1109/ACCESS.2021.1234567"))

    def test_apa_and_web(self):
        e = docmap.entry_parts("Rahman, A. (2021). Edge detection of attacks in homes. IEEE Access, 9, 1-10.")
        self.assertEqual((e["number"], e["title"], e["author"], e["year"]),
                         (None, "Edge detection of attacks in homes", "Rahman", 2021))
        e = docmap.entry_parts("3. K. Lee, \"A model,\" arXiv:2106.09685, 2021. https://arxiv.org/abs/2106.09685")
        self.assertEqual((e["number"], e["arxiv"], e["url"]), (3, "2106.09685", "https://arxiv.org/abs/2106.09685"))

    def test_a_year_is_not_a_number(self):
        self.assertIsNone(docmap.entry_parts("3GPP, \u201cSystem architecture,\u201d TS 23.501, 2020.")["number"])


if __name__ == "__main__":
    unittest.main()
