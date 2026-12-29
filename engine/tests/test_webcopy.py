"""Tests for the parts of webcopy.py, and of what it needs in the audit, that need no Word."""
import contextlib
import io
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import audit  # noqa: E402
import webcopy  # noqa: E402
import wordlib as wl  # noqa: E402
import workspace  # noqa: E402

CITE_A, CITE_B = r"REF ref_a2020x \n \h", r"REF ref_b2021y \n \h"
FIG, SEQ, TOC = r"REF _Ref100 \h", r"SEQ Figure \* ARABIC \s 1", r'TOC \o "1-4" \h \z'


def report(**kw) -> webcopy.State:
    values = {"made": [(CITE_A, "[1]"), (CITE_B, "[2]"), (CITE_A, "[1]"), (FIG, "Figure 1-1"), (SEQ, "1"), (TOC, "Contents")],
              "bookmarks": {"ref_a2020x", "ref_b2021y", "_ref100"}, "sections": 3, "pictures": 2, "tables": 4}
    return webcopy.State(**{**values, **kw})


def without(*codes) -> list:
    left = list(report().made)
    for c in codes:
        left.remove(next(x for x in left if x[0] == c))
    return left


class TestLost(unittest.TestCase):
    def test_nothing(self):
        gone = webcopy.lost(report(), report())
        self.assertEqual((webcopy.blockers(gone), webcopy.look_at(gone)), ([], []))

    def test_a_deleted_citation_is_named_and_does_not_block(self):
        gone = webcopy.lost(report(), report(made=without(CITE_A)))
        self.assertEqual(gone["citations"], [("a2020x", 1)])
        self.assertEqual(webcopy.blockers(gone), [])
        self.assertIn("a2020x", webcopy.look_at(gone)[0])

    def test_a_deleted_cross_reference_is_named_by_what_it_showed(self):
        self.assertEqual(webcopy.lost(report(), report(made=without(FIG)))["references"], [("Figure 1-1", 1)])

    def test_a_deleted_caption_that_the_text_still_names_blocks(self):
        gone = webcopy.lost(report(), report(made=without(SEQ), bookmarks={"ref_a2020x", "ref_b2021y"}))
        self.assertEqual(gone["dead"], ["_ref100"])
        self.assertEqual(gone["numbers"], [("Figure", 1)])
        self.assertIn("_ref100", webcopy.blockers(gone)[0])

    def test_a_caption_deleted_with_every_reference_to_it_does_not_block(self):
        gone = webcopy.lost(report(), report(made=without(SEQ, FIG), bookmarks={"ref_a2020x", "ref_b2021y"}))
        self.assertEqual(webcopy.blockers(gone), [])

    def test_a_reference_that_was_dead_before_is_not_the_webs_doing(self):
        old = report(bookmarks={"ref_a2020x", "ref_b2021y"})
        self.assertEqual(webcopy.lost(old, old)["dead"], [])

    def test_sections_and_lists_block(self):
        self.assertIn("section", webcopy.blockers(webcopy.lost(report(), report(sections=2)))[0])
        self.assertIn("contents", webcopy.blockers(webcopy.lost(report(), report(made=without(TOC))))[0])

    def test_pictures_and_symbols(self):
        text = " ".join(webcopy.look_at(webcopy.lost(report(), report(pictures=1, squares=2))))
        self.assertIn("Fewer pictures than before: 1", text)
        self.assertIn("2 character(s) are now", text)

    def test_more_than_before_is_no_loss(self):
        gone = webcopy.lost(report(), report(pictures=5, tables=9, equations=3))
        self.assertEqual(webcopy.look_at(gone), [])


class TestSteps(unittest.TestCase):
    def steps(self, new, here_changed=False, taken=False, old=None):
        return webcopy.steps(new, webcopy.lost(old or report(), new), here_changed, taken)

    def test_a_blocked_copy_goes_back_to_the_web(self):
        self.assertEqual(len(self.steps(report(sections=2))), 2)

    def test_what_was_typed_is_made_live(self):
        text = " ".join(self.steps(report(typed_citations=1, typed_numbers=2)))
        self.assertIn("1 citation(s), 2 figure, table, section or chapter number(s)", text)
        self.assertIn("--take", text)

    def test_what_was_typed_before_does_not_count(self):
        self.assertNotIn("Typed by hand", " ".join(self.steps(report(typed_numbers=2), old=report(typed_numbers=2))))

    def test_tracked_changes_are_settled_then_updated(self):
        s = self.steps(report(changes=2, comments=1), taken=True)
        self.assertIn("word.py settle", s[0])
        self.assertIn("word.py update", s[0])
        self.assertNotIn("word.py update", " ".join(self.steps(report(comments=1), taken=True)))

    def test_both_sides_changed(self):
        self.assertIn("--take --replace", self.steps(report(), here_changed=True)[0])

    def test_the_report_says_what_it_did(self):
        gone = webcopy.lost(report(), report())
        text = webcopy.as_text("a.docx", "b.docx", [], report(), gone, False, True)
        self.assertIn("It is now the workspace's report.", text)
        self.assertIn("No paragraph differs.", text)


class TestOutAndGuard(unittest.TestCase):
    """The files of a copy that is out, on a folder of our own. No Word."""

    def setUp(self):
        self.dir = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, self.dir)
        (self.dir / "versions").mkdir()
        self.report = self.dir / "thesis.docx"
        self.report.write_bytes(b"PK the report")
        self.proj = SimpleNamespace(root=self.dir, paths={"report": self.report, "snapshots": self.dir / "versions",
                                                          "checks": self.dir})

    def snapshot(self, src, label, note=None):
        dest = self.dir / "versions" / f"thesis_v01_{label}.docx"
        dest.write_bytes(src.read_bytes())
        return dest

    def quiet(self, fn, *a):
        with contextlib.redirect_stdout(io.StringIO()) as said:
            fn(*a)
        return said.getvalue()

    def test_out_then_cancel(self):
        self.quiet(webcopy.out, self.proj, False, False, self.snapshot)
        state = workspace.web_copy(self.proj)
        self.assertEqual(state["sha256"], workspace.sha256(self.report))
        self.assertTrue(webcopy.copy_path(self.proj).exists())
        self.assertRaises(RuntimeError, wl.refuse_while_out, self.proj)
        self.assertRaises(RuntimeError, webcopy.out, self.proj, False, False, self.snapshot)
        self.quiet(webcopy.out, self.proj, False, True, self.snapshot)
        self.assertFalse(workspace.web_folder(self.proj).exists())
        wl.refuse_while_out(self.proj)

    def test_a_copy_edited_in_place_is_never_deleted(self):
        self.quiet(webcopy.out, self.proj, False, False, self.snapshot)
        webcopy.copy_path(self.proj).write_bytes(b"PK edited here")
        self.quiet(webcopy.out, self.proj, False, True, self.snapshot)
        self.assertTrue(webcopy.copy_path(self.proj).exists())

    def test_the_same_file_back_is_refused(self):
        self.quiet(webcopy.out, self.proj, False, False, self.snapshot)
        same = self.dir / "download.docx"
        same.write_bytes(self.report.read_bytes())
        with self.assertRaisesRegex(ValueError, "nothing in it was edited"):
            webcopy.back(self.proj, same, None, False, False, False, None, self.snapshot)

    def test_back_without_out_asks_for_the_version(self):
        f = self.dir / "download.docx"
        f.write_bytes(b"PK other")
        with self.assertRaisesRegex(RuntimeError, "--base"):
            webcopy.back(self.proj, f, None, False, False, False, None, self.snapshot)


class TestAudit(unittest.TestCase):
    def test_a_field_code_is_the_same_without_its_outer_spaces(self):
        self.assertEqual(audit.same_codes("Figure \x13 SEQ Figure \\s 1 \x15. A title"),
                         audit.same_codes("Figure \x13SEQ Figure \\s 1\x15. A title"))

    def test_the_spaces_around_a_field_still_count(self):
        self.assertNotEqual(audit.same_codes("see \x13REF a\x15 here"), audit.same_codes("see \x13REF a\x15here"))
        self.assertEqual(audit.same_codes("no field  here "), "no field  here ")

    def test_a_footer_that_prints_nowhere(self):
        a = {"exists": False, "linked": False, "text": "( /", "styles": ("Normal",), "numstyle": 2}
        b = {**a, "text": "\u25a1 /"}
        self.assertEqual(*audit.shown_part(a, b))
        self.assertNotEqual(*audit.shown_part(a, {**b, "numstyle": 0}))
        self.assertNotEqual(*audit.shown_part(a, {**a, "exists": True}))
        self.assertNotEqual(*audit.shown_part({**a, "exists": True}, {**b, "exists": True}))


if __name__ == "__main__":
    unittest.main()
