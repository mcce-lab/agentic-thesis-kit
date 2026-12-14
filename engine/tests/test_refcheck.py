"""The reference check (refcheck.py, links.py, inventory.py) on recorded answers: no Word, no network.

    py -m unittest discover -s engine/tests

Reading a report through Word is covered by the self-test (selftest.py, check 12).
"""
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from litfake import ENGINE, FakeNet  # noqa: E402

import bib  # noqa: E402
import inventory  # noqa: E402
import links  # noqa: E402
import lit  # noqa: E402
import refcheck  # noqa: E402
import scholar  # noqa: E402
import workspace  # noqa: E402

TESTS = ENGINE / "tests"
BIB = (TESTS / "selftest.bib").read_text(encoding="utf-8") + """
@misc{vaswani2017attention,
  author        = {Vaswani, Ashish and Shazeer, Noam and Parmar, Niki and Uszkoreit, Jakob and Jones, Llion and Gomez, Aidan N. and Kaiser, Lukasz and Polosukhin, Illia},
  title         = {Attention Is All You Need},
  year          = {2017},
  eprint        = {1706.03762},
  archiveprefix = {arXiv},
  url           = {https://arxiv.org/abs/1706.03762}
}

@online{example2026page,
  author       = {{Example Organization}},
  organization = {Example Organization},
  title        = {Home Network Guide},
  url          = {https://example.org/guide},
  year         = {2026},
  urldate      = {2026-12-01}
}

@software{example2026tool,
  author  = {{Example Organization}},
  title   = {Flowmeter: Network Flow Features},
  url     = {https://github.com/example/flowmeter/tree/0123456789abcdef0123456789abcdef01234567},
  year    = {2026},
  urldate = {2026-12-01}
}
"""
HANDLE = json.dumps({"responseCode": 1, "values": [{"type": "URL", "data": {
    "value": "https://www.ndss-symposium.org/ndss2018/"}}]}).encode()
ABS = (b'<html><head><meta name="citation_title" content="Attention Is All You Need"><title>[1706.03762] '
       b'Attention Is All You Need</title></head><body><a href="http://arxiv.org/licenses/nonexclusive-distrib/'
       b'1.0/" title="Rights to this article">license</a><p>Abstract text.</p></body></html>')
GUIDE = b"<html><head><title>Home Network Guide | Example Organization</title></head><body><p>Guide.</p></body></html>"
ROBOT = (b"<html><head><title>Just a moment...</title></head><body>Checking your browser before accessing. "
         b"challenge-platform</body></html>")
REPO = json.dumps({"full_name": "example/flowmeter", "archived": False, "pushed_at": "2026-11-30T10:00:00Z"}).encode()
COMMIT = json.dumps({"sha": "0123456789abcdef0123456789abcdef01234567",
                     "commit": {"committer": {"date": "2026-11-29T09:00:00Z"}}}).encode()


def entry_text(entries, key):
    return bib.format_entry(entries[key], "ieee")


class Pure(unittest.TestCase):
    """The functions that need neither Word nor the network."""

    def test_clean_keeps_offsets_and_drops_marks(self):
        self.assertEqual(inventory.clean("a\rb\x07c\x0bd\x1ee\xa0f\x1fg‎"), "a b c d-e fg")

    def test_urls_without_closing_punctuation(self):
        self.assertEqual(inventory.urls_in("Available: https://example.org/a.pdf. Accessed: x (https://b.org/c)."),
                         ["https://example.org/a.pdf", "https://b.org/c"])

    def test_sentences_respect_abbreviations(self):
        t = "Work by Mirsky et al. [3] shows it. A second one, e.g. this. Third [4]."
        spans = inventory.sentence_spans(t)
        self.assertEqual([t[a:b] for a, b in spans],
                         ["Work by Mirsky et al. [3] shows it.", "A second one, e.g. this.", "Third [4]."])

    def test_each_citation_gets_its_sentence_and_co_cited_keys(self):
        t = "One claim [1]. Two sources agree [2], [3]. Last."
        marks = [{"start": t.index(s), "end": t.index(s) + 3, "key": k, "bookmark": "ref_" + k, "shown": s}
                 for s, k in (("[1]", "a"), ("[2]", "b"), ("[3]", "c"))]
        out = inventory.citations_in_paragraph(t, marks)
        self.assertEqual([c["sentence"] for c in out], ["One claim [1].", "Two sources agree [2], [3].",
                                                        "Two sources agree [2], [3]."])
        self.assertEqual([c["co_cited"] for c in out], [[], ["c"], ["b"]])

    def test_table_row_with_its_column_names(self):
        self.assertEqual(inventory.row_text(["Dataset", "Year", "Size"], ["N-BaIoT [2]", "2018", ""]),
                         "Dataset: N-BaIoT [2] | Year: 2018")

    def test_fingerprint_ignores_renumbering_only(self):
        a = refcheck.fingerprint("k", "It ran at 5,400 packets per second [3].")
        self.assertEqual(a, refcheck.fingerprint("k", "It ran at 5,400 packets per second [12]."))
        self.assertEqual(a, refcheck.fingerprint("k", "It ran at 5,400  packets per second [3]."))
        self.assertNotEqual(a, refcheck.fingerprint("k", "It ran at 5,500 packets per second [3]."))
        self.assertNotEqual(a, refcheck.fingerprint("j", "It ran at 5,400 packets per second [3]."))

    def test_title_words_on_the_landing_page(self):
        self.assertEqual(links.lands_share("Attention Is All You Need", "[1706.03762] Attention Is All You Need"), 1.0)
        self.assertEqual(links.lands_share("A Practical Approach to Packet Processing",
                                           "A PR ACTICAL APPR OACH TO PACKET PR OCESSING"), 1.0)  # words split in a PDF
        self.assertLess(links.lands_share("Deep Learning", "Sign in to continue"), 0.6)

    def test_licence_names(self):
        self.assertEqual(links.licence_name("https://creativecommons.org/licenses/by/4.0/"), "CC BY 4.0")
        self.assertTrue(links.licence_name("http://arxiv.org/licenses/nonexclusive-distrib/1.0/").startswith("arXiv"))

    def test_facts_found_with_their_page_and_note(self):
        text = "Intro page.\fIt processed about 5,400 packets per second.\fThe FPR was 0.0071 “in the lab”."
        note = [{"id": "K1", "fact": "an ensemble of 35 autoencoders", "where": "p. 9"}]
        facts = refcheck.facts_in("About 5,400 packets with 35 autoencoders, an FPR of 0.007 “in the lab” [3].",
                                  text, note, "k")
        by = {f["fact"]: f for f in facts}
        self.assertEqual(by["5,400"]["page"], 2)
        self.assertEqual(by["0.007"]["rounded"], "0.0071")
        self.assertEqual(by["35"]["note"], "k:K1 (p. 9)")
        self.assertIsNone(by["35"]["page"])
        self.assertEqual(by["“in the lab”"]["page"], 3)
        self.assertNotIn("3", by)                           # the citation number is not a fact

    def test_the_demo_thesis_verdicts_are_complete(self):
        demo = ENGINE.parent / "examples" / "demo-thesis" / "log" / "checks"
        v = refcheck.load_verdicts(demo / "verdicts.yaml")
        self.assertEqual(len(v["claims"]), 14)
        for fp, x in v["claims"].items():
            self.assertEqual(refcheck.check_verdict(fp, x), [], fp)
        report = sorted(demo.glob("*-references-*.md"))[-1].read_text(encoding="utf-8")
        self.assertTrue(report.rstrip().endswith("RESULT: PASS"))

    def test_verdict_validation(self):
        self.assertEqual(refcheck.check_verdict("k#1", {"verdict": "supported", "where": "p. 2", "evidence": "x"}), [])
        self.assertTrue(refcheck.check_verdict("k#1", {"verdict": "partly", "where": "p. 2", "evidence": "x"}))
        self.assertTrue(refcheck.check_verdict("k#1", {"verdict": "maybe"}))
        self.assertTrue(refcheck.check_verdict("nohash", {"verdict": "not checkable"}))
        self.assertEqual(refcheck.check_verdict("k#1", {"verdict": "not checkable", "note": "paywalled"}), [])


class Workspace(unittest.TestCase):
    """A scratch workspace with a bib, and an inventory as inventory.read() would give it."""

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        (self.root / "thesis.yaml").write_text("pack: liu-mcce\ntemplate: cce-2025-2026\n", encoding="utf-8")
        (self.root / "sources").mkdir()
        (self.root / "notes").mkdir()
        (self.root / "sources" / "references.bib").write_text(BIB, encoding="utf-8")
        self.proj = workspace.load(self.root)
        self.entries = self.proj.bib()
        self.run = self.proj.paths["cache"] / "refcheck" / "thesis"
        self.run.mkdir(parents=True)

    def tearDown(self):
        self.tmp.cleanup()

    def ref(self, n, key, text=None):
        text = text or entry_text(self.entries, key)
        return {"n": n, "number": f"[{n}]", "bookmark": bib.bookmark_name(key), "key": key, "text": text,
                "urls": inventory.urls_in(text), "hyperlinks": []}

    def cite(self, i, key, n, sentence, section="1.1 First Section"):
        return {"id": f"c{i:03d}", "key": key, "bookmark": bib.bookmark_name(key), "shown": f"[{n}]",
                "chapter": "Chapter 1", "chapter_title": "Introduction", "section": section, "kind": "text",
                "sentence": sentence, "co_cited": []}

    def inventory(self, refs, cites, groups=()):
        return {"meta": {"file": str(self.root / "report" / "thesis.docx"), "sha256": "0" * 64,
                         "read": "2026-12-14T10:00:00", "kit": "test", "citation_style": "ieee"},
                "references": refs, "citations": cites, "groups": list(groups)}

    def checker(self, extra=None):
        shutil.rmtree(self.proj.paths["cache"] / "scholar", ignore_errors=True)   # each case its own answers
        net = FakeNet(extra or {})
        client = scholar.Client(self.proj.paths["cache"] / "scholar", urlopen=net, sleep=lambda s: None)
        lit_ = lit.Lit(self.root, self.proj.paths, client, out=lambda *a: None)
        return links.Checker(self.proj, lit_, self.run, out=lambda *a: None), net

    @staticmethod
    def statuses(res):
        return {c["check"]: c["status"] for c in res["checks"]}


class Links(Workspace):
    def test_doi_entry_resolves_and_matches_its_record(self):
        ch, net = self.checker({r"doi\.org/api/handles/": (200, HANDLE, {})})
        res = ch.check(self.ref(1, "mirsky2018kitsune"))
        st = self.statuses(res)
        self.assertEqual(st["entry text = bib"], "ok")
        self.assertEqual(st["DOI resolves: 10.14722/ndss.2018.23204"], "ok")
        self.assertEqual(st["record"], "ok", res["checks"])
        self.assertFalse(any("ndss-symposium.org/ndss2018" in u for u in net.calls))  # no publisher page opened

    def test_unknown_doi_fails(self):
        ch, _ = self.checker({r"doi\.org/api/handles/": (404, json.dumps({"responseCode": 100}).encode(), {})})
        res = ch.check(self.ref(1, "mirsky2018kitsune"))
        self.assertEqual(self.statuses(res)["DOI resolves: 10.14722/ndss.2018.23204"], "fail")
        self.assertEqual(res["status"], "fail")

    def test_entry_that_drifted_from_the_bib(self):
        ch, _ = self.checker({r"doi\.org/api/handles/": (200, HANDLE, {})})
        old = entry_text(self.entries, "mirsky2018kitsune").replace("San Diego", "Los Angeles")
        res = ch.check(self.ref(1, "mirsky2018kitsune", old))
        c = next(c for c in res["checks"] if c["check"] == "entry text = bib")
        self.assertEqual(c["status"], "warn")
        self.assertIn("report “Los Angeles,”, bib “San Diego,”", c["detail"])
        self.assertIn("sync-refs", c["detail"])

    def test_web_page_opens_lands_and_keeps_its_text(self):
        ch, _ = self.checker({r"example\.org/guide": (200, GUIDE, {"Content-Type": "text/html"})})
        res = ch.check(self.ref(1, "example2026page"))
        st = self.statuses(res)
        self.assertEqual(st["opens: https://example.org/guide"], "ok")
        self.assertEqual(st["lands on the right page"], "ok")
        self.assertEqual(st["access date"], "ok")
        self.assertEqual(st["record"], "info")         # no registry holds a web page
        self.assertEqual(Path(res["text_file"]).read_text(encoding="utf-8"), "Guide.")

    def test_broken_refused_robot_and_moved_pages(self):
        cases = {404: "fail", 403: "manual"}
        for code, want in cases.items():
            ch, _ = self.checker({r"example\.org/guide": (code, b"", {})})
            self.assertEqual(self.statuses(ch.check(self.ref(1, "example2026page")))["opens: https://example.org/guide"],
                             want, code)
        ch, _ = self.checker({r"example\.org/guide": (200, ROBOT, {})})
        res = ch.check(self.ref(1, "example2026page"))
        self.assertEqual(self.statuses(res)["opens: https://example.org/guide"], "manual")
        self.assertEqual(res["text_file"], "")             # a robot-check page is not the source's text
        ch, _ = self.checker({r"example\.org/guide": (200, GUIDE, {}, "https://www.example.net/guide")})
        self.assertEqual(self.statuses(ch.check(self.ref(1, "example2026page")))["opens: https://example.org/guide"],
                         "info")

    def test_arxiv_version_licence_and_abs_page(self):
        extra = {r"arxiv\.org/abs/1706\.03762": (200, ABS, {"Content-Type": "text/html"})}
        ch, _ = self.checker(extra)
        res = ch.check(self.ref(1, "vaswani2017attention"))
        st = self.statuses(res)
        self.assertEqual(st["opens: arxiv.org/abs/1706.03762"], "ok")
        self.assertEqual(st["lands on the right page"], "ok")
        self.assertEqual(st["arXiv: version"], "info")    # no version cited; the latest is v7
        self.assertIn("non-exclusive", next(c["detail"] for c in res["checks"] if c["check"] == "arXiv: licence"))
        text = entry_text(self.entries, "vaswani2017attention").replace("arXiv:1706.03762", "arXiv:1706.03762v9")
        ch, _ = self.checker(extra)
        self.assertEqual(self.statuses(ch.check(self.ref(1, "vaswani2017attention", text)))["arXiv: version"], "fail")

    def test_github_repository_and_pinned_commit(self):
        ok = {r"api\.github\.com/repos/example/flowmeter$": (200, REPO, {}),
              r"api\.github\.com/repos/example/flowmeter/commits/": (200, COMMIT, {}),
              r"^https://github\.com/example/flowmeter": (200, b"<title>GitHub - example/flowmeter</title>", {})}
        ch, _ = self.checker(ok)
        st = self.statuses(ch.check(self.ref(1, "example2026tool")))
        self.assertEqual(st["GitHub: repository"], "ok")
        self.assertEqual(st["GitHub: commit 0123456789ab"], "ok")
        self.assertEqual(st["lands on the right page"], "ok")
        gone = {**ok, r"api\.github\.com/repos/example/flowmeter/commits/": (404, b"{}", {})}
        ch, _ = self.checker(gone)
        self.assertEqual(self.statuses(ch.check(self.ref(1, "example2026tool")))["GitHub: commit 0123456789ab"], "fail")

    def test_an_offline_run_uses_the_records_asked_afresh(self):
        ch, _ = self.checker({r"doi\.org/api/handles/": (200, HANDLE, {})})
        self.assertEqual(self.statuses(ch.check(self.ref(1, "mirsky2018kitsune")))["record"], "ok")
        client = scholar.Client(self.proj.paths["cache"] / "scholar", urlopen=FakeNet({}), sleep=lambda s: None,
                                offline=True)
        lit_ = lit.Lit(self.root, self.proj.paths, client, out=lambda *a: None)
        off = links.Checker(self.proj, lit_, self.run, out=lambda *a: None)
        st = self.statuses(off.check(self.ref(1, "mirsky2018kitsune")))
        self.assertEqual(st["record"], "ok")
        self.assertEqual(st["DOI resolves: 10.14722/ndss.2018.23204"], "ok")

    def test_entry_whose_bookmark_is_not_in_the_bib(self):
        ch, _ = self.checker()
        r = self.ref(1, "mirsky2018kitsune")
        r.update(key=None, bookmark="ref_typed_by_hand")
        res = ch.check(r)
        self.assertEqual(res["status"], "fail")
        self.assertEqual(res["checks"][0]["check"], "bib entry")


class Report(Workspace):
    def setUp(self):
        super().setUp()
        self.refs = [self.ref(1, "mirsky2018kitsune"), self.ref(2, "meidan2018nbaiot")]
        self.cites = [self.cite(1, "mirsky2018kitsune", 1, "Kitsune ran at 5,400 packets per second [1]."),
                      self.cite(2, "meidan2018nbaiot", 2, "N-BaIoT used nine devices [2], [1]."),
                      self.cite(3, "mirsky2018kitsune", 1, "N-BaIoT used nine devices [2], [1].")]
        self.groups = [{"section": "1.1 First Section", "keys": ["meidan2018nbaiot", "mirsky2018kitsune"],
                        "shown": ["[2]", "[1]"], "numbers": [2, 1]}]

    def links_ok(self):
        return [{"n": r["n"], "number": r["number"], "key": r["key"], "bookmark": r["bookmark"], "kind": "journal",
                 "type": "article", "title": bib.tex(self.entries[r["key"]]["title"]),
                 "year": self.entries[r["key"]]["year"], "doi": "", "text": r["text"], "status": "ok",
                 "checks": [{"check": "record", "status": "ok", "detail": "Crossref"}], "records": [], "pages": [],
                 "text_file": ""} for r in self.refs]

    def test_consistency_finds_each_kind_of_fault(self):
        inv = self.inventory(self.refs, self.cites, self.groups)
        got = {c["check"]: c["status"] for c in refcheck.consistency(inv, self.links_ok())}
        self.assertEqual(got["every entry is cited"], "ok")
        self.assertEqual(got["citation groups in ascending order"], "warn")
        self.assertEqual(got["entries numbered by first citation"], "ok")
        refs = [dict(self.refs[1], n=1, number="[1]"), dict(self.refs[0], n=2, number="[2]"),
                self.ref(3, "vaswani2017attention")]
        cites = self.cites + [dict(self.cite(4, "x", 9, "Lost [9]."), bookmark="ref_gone")]
        bad = refcheck.consistency(self.inventory(refs, cites), self.links_ok())
        got = {c["check"]: c["status"] for c in bad}
        self.assertEqual(got["every entry is cited"], "fail")                     # vaswani
        self.assertEqual(got["every citation points to an entry"], "fail")        # ref_gone
        self.assertEqual(got["every citation shows its entry's number"], "fail")  # [1] shown for entry [2]
        self.assertEqual(got["entries numbered by first citation"], "fail")
        dup = self.links_ok() + [dict(self.links_ok()[0], number="[3]", key="copy")]
        self.assertEqual({c["check"]: c["status"] for c in refcheck.consistency(
            self.inventory(self.refs, self.cites), dup)}["no source listed twice"], "warn")

    def test_report_lists_everything_and_carries_verdicts_over(self):
        inv = self.inventory(self.refs, self.cites)
        verdicts = {"claims": {}, "links": {}}
        claims = refcheck.make_claims(self.proj, inv, self.run, verdicts)
        self.assertEqual(len(claims), 3)
        fp = claims[0]["fingerprint"]
        verdicts["claims"][fp] = {"verdict": "supported", "where": "p. 9", "evidence": "the paper's throughput test"}
        verdicts["links"]["meidan2018nbaiot"] = {"status": "ok", "how": "in a browser", "detail": "right paper"}
        lk = self.links_ok()
        lk[1]["checks"].append({"check": "opens: https://example.org/x", "status": "manual", "detail": "robot check"})
        out = self.root / "log" / "checks" / "r.md"
        s = refcheck.write_report(self.proj, inv, lk, refcheck.make_claims(self.proj, inv, self.run, verdicts),
                                  verdicts, out)
        text = out.read_text(encoding="utf-8")
        for head in ("## 1. Summary", "## 2. What needs attention", "## 3. Consistency", "## 4. Notes",
                     "## 5. Every reference", "## 6. Every citation"):
            self.assertIn(head, text)
        self.assertIn("checked by hand (in a browser): right paper", text)
        self.assertIn("**supported**", text)
        self.assertEqual(s["attention"], 2)               # two claims still to read
        self.assertTrue(text.rstrip().endswith("2 to verify"))
        # renumbered: the same sentences with other numbers keep their verdicts
        inv2 = self.inventory(self.refs, [dict(c, sentence=c["sentence"].replace("[1]", "[7]")) for c in self.cites])
        self.assertEqual(refcheck.make_claims(self.proj, inv2, self.run, verdicts)[0]["verdict"]["where"], "p. 9")

    def test_merge_and_report_commands(self):
        inv = self.inventory(self.refs, self.cites)
        (self.run / "inventory.json").write_text(json.dumps(inv), encoding="utf-8")
        (self.run / "links.json").write_text(json.dumps(self.links_ok()), encoding="utf-8")
        args = ["--workspace", str(self.root)]
        self.assertEqual(refcheck.main(args + ["report"]), 1)          # claims to verify
        todo = refcheck.load_yaml(self.run / "todo.yaml")["claims"]
        self.assertEqual(len(todo), 3)
        for v in todo.values():
            v.update(verdict="supported", where="p. 1", evidence="the abstract says so")
        part = self.root / "part.yaml"
        part.write_text(refcheck.yaml_mod().safe_dump({"claims": todo}), encoding="utf-8")
        self.assertEqual(refcheck.main(args + ["merge", str(part)]), 0)
        self.assertEqual(len(refcheck.load_verdicts(self.proj.paths["verdicts"])["claims"]), 3)
        self.assertIn("# Verdicts of the reference check", self.proj.paths["verdicts"].read_text(encoding="utf-8"))
        self.assertEqual(refcheck.main(args + ["report"]), 0)
        reports = list(self.proj.paths["checks"].glob("*-references-thesis.md"))
        self.assertEqual(len(reports), 1)
        self.assertTrue(reports[0].read_text(encoding="utf-8").rstrip().endswith("RESULT: PASS"))

    def test_find_shows_the_page(self):
        t = self.proj.paths["papers_text"]
        t.mkdir(parents=True)
        (t / "mirsky2018kitsune.txt").write_text("First page.\fIt ran at 5,400 packets per second.", encoding="utf-8")
        self.assertEqual(refcheck.main(["--workspace", str(self.root), "find", "mirsky2018kitsune", r"5,400"]), 0)
        self.assertEqual(refcheck.main(["--workspace", str(self.root), "find", "mirsky2018kitsune", "absent"]), 1)


if __name__ == "__main__":
    unittest.main()
