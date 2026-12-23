"""kit.py init and status: the workspace a student starts from.

    py -m unittest discover -s engine/tests
"""
import argparse
import contextlib
import io
import os
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import kit  # noqa: E402


class Out(io.StringIO):
    def reconfigure(self, **kw):
        pass


def run(fn, **kw):
    buf = Out()
    with contextlib.redirect_stdout(buf):
        rc = fn(argparse.Namespace(**kw))
    return rc, buf.getvalue()


class Checklist(unittest.TestCase):
    def test_every_chapter_has_its_points(self):
        with tempfile.TemporaryDirectory() as d:
            ws = Path(d) / "ws"
            run(kit.cmd_init, dir=str(ws), pack="liu-mcce", template=None, part="A", entry="fix",
                member=[], supervisor=None, title=None)
            self.assertTrue((ws / "drafts" / "edits").is_dir())
            self.assertIn("`/thesis:revise`", (ws / "AGENTS.md").read_text(encoding="utf-8"))
            rc, out = run(kit.cmd_checklist, path=str(ws), chapter="all")
            self.assertEqual(rc, 0)
            for n in range(1, 9):
                self.assertIn(f"Chapter {n}, ", out)
            self.assertNotIn("the profile lists nothing", out)
            rc, out = run(kit.cmd_checklist, path=str(ws), chapter="4")
            self.assertIn("so what?", out)
            self.assertNotIn("Chapter 5", out)
            self.assertEqual(run(kit.cmd_checklist, path=str(ws), chapter="12")[0], 1)


class Init(unittest.TestCase):
    def test_init_for_the_entry_nothing(self):
        with tempfile.TemporaryDirectory() as d:
            ws = Path(d) / "ws"
            rc, out = run(kit.cmd_init, dir=str(ws), pack="liu-mcce", template=None, part="A", entry="nothing",
                          member=[], supervisor=None, title=None)
            self.assertEqual(rc, 0, out)
            self.assertIn("made  ideas/README.md", out)
            readme = (ws / "ideas" / "README.md").read_text(encoding="utf-8")
            self.assertIn("## C1. Lightweight intrusion detection on a home gateway", readme)
            self.assertIn("never says a topic is novel", readme)
            brief = (ws / "AGENTS.md").read_text(encoding="utf-8")
            self.assertIn("`/thesis:ideate`", brief)
            self.assertIn("`/thesis:proposal`", brief)
            self.assertIn("`/thesis:supervisor`", brief)
            self.assertIn("`/thesis:progress`", brief)
            self.assertIn("supervisor.py rules --for SKILL", brief)
            for rel in ("log/questions.md", "log/meetings/README.md", "log/progress", "experiments/plan.md",
                        "experiments/README.md", "experiments/runs", "data/datasets.yaml", "code/README.md",
                        "code/figures"):
                self.assertTrue((ws / rel).exists(), rel)
            self.assertIn("`/thesis:experiments`", brief)
            self.assertIn("`/thesis:figures`", brief)
            self.assertIn("[RUN: E1/pca f1 mean]", brief)
            self.assertIn("data/*\n!data/datasets.yaml", (ws / ".gitignore").read_text(encoding="utf-8"))
            self.assertIn("| ID | Rule | Applies to | Check | Source | Status |",
                          (ws / "rules" / "supervisor.md").read_text(encoding="utf-8"))
            self.assertIn("stage: ideate ", (ws / "thesis.yaml").read_text(encoding="utf-8"))
            self.assertIn("`## References`", (ws / "drafts" / "README.md").read_text(encoding="utf-8"))
            (ws / "ideas" / "candidates.md").write_text(
                "# Topic candidates\n\n- **Chosen:** not yet\n\n## C1. An idea\n\n## C2. Another\n", encoding="utf-8")
            rc, out = run(kit.cmd_status, workspace=str(ws))
            self.assertIn("ideas: 2 candidates, 0 summaries, none chosen yet", out)
            for p in (ws / "report" / "template").glob("*"):
                os.chmod(p, 0o666)                 # the read-only copy, so the folder can be removed

    def test_init_for_the_entry_idea(self):
        with tempfile.TemporaryDirectory() as d:
            ws = Path(d) / "ws"
            rc, out = run(kit.cmd_init, dir=str(ws), pack="liu-mcce", template=None, part="A", entry="idea",
                          member=[], supervisor=None, title=None)
            self.assertIn("stage: proposal ", (ws / "thesis.yaml").read_text(encoding="utf-8"))
            for p in (ws / "report" / "template").glob("*"):
                os.chmod(p, 0o666)


if __name__ == "__main__":
    unittest.main()
