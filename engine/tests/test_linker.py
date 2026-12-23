"""Tests for linker.py's parts that need no Word: which typed numbers become live, and which stop the run."""
import sys
import types
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import linker  # noqa: E402
from test_docmap import line  # noqa: E402

KEYS = {1: "mirsky2018kitsune", 2: "meidan2018nbaiot"}
STYLES = types.SimpleNamespace(body="Body", normal="Normal", figure="Figure", captions=("Caption",),
                               generated=("TOC 1",), unnumbered_title="Title")
PROJ = types.SimpleNamespace(profile={}, styles=lambda doc: STYLES)


def plan(*texts, keys=KEYS, samples=(), **more):
    """plan_links on paragraphs with these texts, below one chapter with section 1.1."""
    lines = []
    for i, t in enumerate(texts, 1):
        ln = line(t, start=1000 * i)
        ln.index, ln.style = i, "Body"
        lines.append(ln)
    for name, value in more.items():
        setattr(lines[-1], name, value)
    chapter = types.SimpleNamespace(number="Chapter 1", start=1)
    section = types.SimpleNamespace(number="1.1", start=2)
    outline = types.SimpleNamespace(first=1, limit=10 ** 6, chapters=[chapter], heads=[chapter, section],
                                    label="Chapter")
    return linker.plan_links(PROJ, None, lines, outline, None, keys, set(samples))


class PlanLinks(unittest.TestCase):
    def test_citations_and_sections(self):
        _, swaps, unsure, stuck = plan("Seen in [1], [2], as Section 1.1 says.")
        self.assertEqual([s.get("keys") or s["xref"] for s in swaps],
                         [["mirsky2018kitsune", "meidan2018nbaiot"], "section:1.1"])
        self.assertEqual((unsure, stuck), ([], []))

    def test_a_group_with_an_unknown_number_stops_the_run(self):
        _, swaps, unsure, stuck = plan("Seen in [1], [9].")
        self.assertEqual((swaps, unsure), ([], []))
        self.assertIn("[9] is not in the reference list", stuck[0]["why"])

    def test_a_number_that_names_no_entry_is_only_listed(self):
        _, swaps, unsure, stuck = plan("The interval [9] is open.")
        self.assertEqual((swaps, stuck), ([], []))
        self.assertIn("not a citation?", unsure[0])

    def test_a_citation_in_an_uncertain_paragraph_or_a_heading_stops_the_run(self):
        self.assertEqual(len(plan("Seen in [1].", exact=False)[3]), 1)
        self.assertIn("heading", plan("Attacks [1]", level=2)[3][0]["why"])

    def test_without_keys_no_citation_is_touched(self):
        _, swaps, _, stuck = plan("Seen in [1].", "Also [2].", keys={}, exact=False)
        self.assertEqual((swaps, stuck), ([], []))

    def test_the_templates_own_text_stays(self):
        text = "As Section 1.1 shows [1]."
        self.assertEqual(plan(text, samples=[text]), ([], [], [], []))


class CitedSources(unittest.TestCase):
    def test_counts_by_bookmark(self):
        ln = line("Seen in  and .", fields=[(8, "[4]", "REF ref_mirsky2018kitsune \\n \\h"),
                                             (13, "[4]", "REF ref_mirsky2018kitsune \\n \\h")])
        self.assertEqual(dict(linker.cited_sources(ln)), {"ref_mirsky2018kitsune": 2})
        self.assertEqual(dict(linker.cited_sources(line("Seen in [4]."))), {})


if __name__ == "__main__":
    unittest.main()
