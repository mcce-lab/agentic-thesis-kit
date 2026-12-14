"""Check each entry of a report's reference list: its link, where it lands, its record (read-only).

    results = links.check_all(proj, inv, lit_, run_dir, only=None, out=print)

For each entry of the inventory (inventory.py), in its order (D60):

  entry text  the entry is what the bib gives in the citation style today (if
              not: the bib changed after it was placed, `word.py sync-refs`)
  locator     a URL or a DOI; a web page or software also has an access date
  opens       every URL answers after its redirects, and the page's title has
              the entry's title words ("lands on the right page"); a DOI is
              registered at doi.org (its publisher's page is not opened)
  record      title, authors, year, venue, pages and retraction against the
              registered record, fetched again (the same check as lit.py verify)
  arXiv       the cited version against the latest, a withdrawn paper, the licence
  GitHub      the repository, a pinned commit and a linked file exist
  copy        the source's text in the workspace, for the claims

Each check has a status: ok; info (worth knowing, nothing wrong); warn (looks
wrong: check it); manual (a script cannot check it: the site refused an
automated reader or showed a robot check, which is never worked around; a
person opens it and records the result in the verdicts file); fail (wrong).
Every answer is cached in .cache/scholar/ (D23); nothing personal is sent.
"""
from __future__ import annotations

import difflib
import re
import unicodedata
import xml.etree.ElementTree as ET
from pathlib import Path

import bib as bibmod
import records as rec
import scholar

ARXIV_IN = re.compile(r"arxiv\.org/(?:abs|pdf)/(\d{4}\.\d{4,5})(v\d+)?|arXiv:\s?(\d{4}\.\d{4,5})(v\d+)?", re.I)
DOI_IN = re.compile(r"\b(10\.\d{4,9}/[^\s,;\"<>]+[^\s,;.)\"<>\]])")
DOI_URL = re.compile(r"^https?://(?:dx\.)?doi\.org/(.+)$", re.I)
GITHUB_IN = re.compile(r"^https?://(?:www\.)?github\.com/([\w.-]+)/([\w.-]+?)(?:\.git)?"
                       r"(?:/(blob|tree)/([^/\s]+)(?:/(\S+?))?)?/?$", re.I)
COMMIT_IN = re.compile(r"\bcommit\s+([0-9a-f]{7,40})\b", re.I)
SHA = re.compile(r"^[0-9a-f]{7,40}$", re.I)
ORDER = {"fail": 0, "warn": 1, "manual": 2, "info": 3, "ok": 4}
LEVEL = {"FAIL": "fail", "WARN": "warn", "INFO": "info"}
ATOM = {"a": "http://www.w3.org/2005/Atom", "arxiv": "http://arxiv.org/schemas/atom"}
LICENCES = [("creativecommons.org/licenses/by/", "CC BY"), ("creativecommons.org/licenses/by-sa/", "CC BY-SA"),
            ("creativecommons.org/licenses/by-nc-sa/", "CC BY-NC-SA"),
            ("creativecommons.org/licenses/by-nc-nd/", "CC BY-NC-ND"),
            ("creativecommons.org/licenses/by-nc/", "CC BY-NC"), ("creativecommons.org/licenses/by-nd/", "CC BY-ND"),
            ("publicdomain/zero", "CC0"), ("nonexclusive-distrib", "arXiv's non-exclusive licence (no right to reuse)")]
WEB_KINDS = ("web", "software", "dataset", "other")
PAGE_KEYS = ("url", "status", "final_url", "content_type", "robot", "title", "licence", "error")


def norm(s: str) -> str:
    """Text compared as a reader compares it: one kind of quote, dash and space."""
    s = unicodedata.normalize("NFKC", s or "")
    s = s.translate(str.maketrans({"“": '"', "”": '"', "„": '"', "‘": "'", "’": "'", "–": "-", "—": "-",
                                   "‑": "-", "\xa0": " "}))
    return re.sub(r"\s+", " ", s).strip()


def title_words(title: str) -> list[str]:
    t = unicodedata.normalize("NFKD", title or "").encode("ascii", "ignore").decode().lower()
    return [w for w in re.findall(r"[a-z0-9]+", t) if len(w) > 2]


def lands_share(entry_title: str, page_title: str) -> float:
    """How many of the entry title's words are in the page's title (also with the
    page's spaces removed: a PDF's text often splits words)."""
    want = title_words(entry_title)
    if not want:
        return 0.0
    have = " ".join(title_words(page_title))
    raw = unicodedata.normalize("NFKD", page_title or "").encode("ascii", "ignore").decode().lower()
    squeezed = re.sub(r"[^a-z0-9]", "", raw)
    return sum(1 for w in want if re.search(rf"\b{w}\b", have) or w in squeezed) / len(want)


def licence_name(url: str) -> str:
    u = url.lower()
    for part, name in LICENCES:
        if part in u:
            m = re.search(r"/(\d\.\d)/?", u)
            return f"{name} {m.group(1)}" if m and name.startswith("CC") and name != "CC0" else name
    return url


class Entry:
    """The checks of one reference entry."""

    def __init__(self, ref: dict, e: dict | None):
        self.ref, self.e = ref, e or {}
        self.checks: list[dict] = []
        self.records: list[dict] = []
        self.pages: list[dict] = []
        self.text_file = ""

    def add(self, check: str, status: str, detail: str) -> None:
        self.checks.append({"check": check, "status": status, "detail": detail})

    def result(self) -> dict:
        worst = min((c["status"] for c in self.checks), key=lambda s: ORDER[s], default="ok")
        return {"n": self.ref["n"], "number": self.ref["number"], "key": self.ref["key"],
                "bookmark": self.ref["bookmark"], "kind": self.e.get("kind", ""), "type": self.e.get("type", ""),
                "title": bibmod.tex(self.e.get("title", "")), "year": self.e.get("year", ""),
                "doi": rec.norm_doi(self.e.get("doi")), "text": self.ref["text"], "status": worst,
                "checks": self.checks, "records": self.records, "pages": self.pages, "text_file": self.text_file}


class Checker:
    def __init__(self, proj, lit_, run_dir: Path, out=print):
        self.proj, self.lit, self.client = proj, lit_, lit_.client
        self.run_dir, self.out = Path(run_dir), out
        self.style = proj.citation_style

    # ------------------------------------------------------------------ one entry
    def check(self, ref: dict) -> dict:
        e = self.proj.bib().get(ref["key"]) if ref["key"] else None
        x = Entry(ref, e)
        if ref["key"]:     # a page kept by an earlier run is replaced by what this run opens
            (self.run_dir / "text" / f"{ref['key']}.txt").unlink(missing_ok=True)
        if not e:
            x.add("bib entry", "fail", f"the entry's bookmark {ref['bookmark'] or '(none)'} names no key in the bib: "
                                       "a typed entry, or its source was removed from the bib")
            return x.result()
        self.entry_text(x)
        urls, dois = self.locators(x)
        aid, version = self.arxiv_id(x)
        for u in urls:
            if DOI_URL.match(u) or (aid and ARXIV_IN.search(u)):
                continue                     # a DOI or arXiv link: checked below, without opening the publisher
            self.open_page(x, u)
        for d in dois:
            self.doi(x, d)
        self.record(x)
        if aid:
            self.arxiv(x, aid, version)
            self.busy_arxiv(x)
        for u in urls:
            if GITHUB_IN.match(u):
                self.github(x, u)
        self.copy(x)
        return x.result()

    def entry_text(self, x: Entry) -> None:
        want, have = norm(bibmod.format_entry(x.e, self.style)), norm(x.ref["text"])
        if want == have:
            x.add("entry text = bib", "ok", f"the {self.style.upper()} text the bib gives today")
            return
        hw, ww = have.split(" "), want.split(" ")
        sm = difflib.SequenceMatcher(None, hw, ww, autojunk=False)
        bits = [f"report “{' '.join(hw[i1:i2])}”, bib “{' '.join(ww[j1:j2])}”"
                for op, i1, i2, j1, j2 in sm.get_opcodes() if op != "equal"]
        x.add("entry text = bib", "warn", "the entry differs from the bib (changed after it was placed? check the bib, "
                                          "then `word.py sync-refs`): " + "; ".join(bits)[:400])

    def locators(self, x: Entry) -> tuple[list[str], list[str]]:
        urls = list(x.ref["urls"])
        dois = []
        for d in DOI_IN.findall(x.ref["text"]) + ([x.e["doi"]] if x.e.get("doi") else []):
            d = rec.norm_doi(d)
            if d and d not in dois and not d.startswith("10.48550/"):
                dois.append(d)
        for u in urls:
            m = DOI_URL.match(u)
            if m and rec.norm_doi(m.group(1)) not in dois:
                dois.append(rec.norm_doi(m.group(1)))
        if not urls and not dois:
            x.add("locator", "warn" if x.e.get("kind") in WEB_KINDS else "info",
                  "no URL or DOI in the entry" + ("" if x.e.get("kind") in WEB_KINDS
                                                  else ": a reader finds it by its title and venue"))
        else:
            x.add("locator", "ok", ", ".join(urls + [f"doi:{d}" for d in dois if not any(d in u.lower() for u in urls)]))
        if x.e.get("kind") in WEB_KINDS and urls and self.style == "ieee":
            has = "accessed" in x.ref["text"].lower()
            x.add("access date", "ok" if has else "warn",
                  "present" if has else "a web source without an access date (IEEE asks for one): "
                                        "add urldate to its bib entry")
        if any(u.startswith("http://") for u in urls):
            x.add("https", "info", "the entry's URL uses http://")
        return urls, dois

    def open_page(self, x: Entry, url: str) -> dict:
        res = self.client.page(url)
        x.pages.append({k: res.get(k, "") for k in PAGE_KEYS})
        name = f"opens: {url}"
        if res["robot"]:
            x.add(name, "manual", f"HTTP {res['status']}: the site shows automated readers a robot check; "
                                  "open it in a browser")
            return res
        if res["status"] == 200:
            host = re.sub(r"^www\.", "", url.split("/")[2].lower())
            fhost = re.sub(r"^www\.", "", (res["final_url"] or url).split("/")[2].lower())
            moved = fhost != host
            x.add(name, "info" if moved else "ok",
                  f"200, moved to {res['final_url']}" if moved else f"200 ({res['content_type'] or 'unknown type'})")
            gh = GITHUB_IN.match(url)
            if gh:      # a repository's page: its name should be in the entry's title
                share = lands_share(gh.group(2).replace("-", " ").replace("_", " "), bibmod.tex(x.e.get("title", "")))
                x.add("lands on the right page", "ok" if share >= 0.6 else "info",
                      f"repository {gh.group(1)}/{gh.group(2)}"
                      + ("" if share >= 0.6 else " (its name is not in the entry's title: compare by eye)"))
            elif res["title"]:
                share = lands_share(bibmod.tex(x.e.get("title", "")), res["title"])
                x.add("lands on the right page", "ok" if share >= 0.6 else "info",
                      f"page title “{res['title'][:110]}”"
                      + ("" if share >= 0.6 else " (not the entry's title: compare by eye)"))
            self.keep_text(x, res, url)
        elif res["status"] in scholar.REFUSED_STATUS:
            x.add(name, "manual", f"HTTP {res['status']}: the site refuses automated readers; open it in a browser")
        elif res["status"] == 0:
            x.add(name, "warn", f"no answer ({res['error']}); run the check again later")
        else:
            x.add(name, "fail", f"HTTP {res['status']}: the link is broken" + (f" ({res['error']})" if res["error"] else ""))
        return res

    def keep_text(self, x: Entry, res: dict, url: str) -> None:
        """The first page fetched for an entry gives its text when the workspace has none."""
        if x.text_file or not res.get("text") or (self.proj.paths["papers_text"] / f"{x.ref['key']}.txt").exists():
            return
        d = self.run_dir / "text"
        d.mkdir(parents=True, exist_ok=True)
        p = d / f"{x.ref['key']}.txt"
        p.write_text(res["text"], encoding="utf-8")
        x.text_file = p.as_posix()

    def doi(self, x: Entry, doi: str) -> None:
        try:
            target = self.client.doi_handle(doi)
            x.add(f"DOI resolves: {doi}", "ok", f"registered; points to {target[:100]}" if target else "registered")
        except scholar.NotFound:
            x.add(f"DOI resolves: {doi}", "fail", "doi.org does not know this DOI")
        except scholar.ServiceError as err:
            x.add(f"DOI resolves: {doi}", "warn", f"not checked: {err}")

    def record(self, x: Entry) -> None:
        try:
            r, how, issues = self.lit.check_entry(x.e)
        except scholar.ServiceError as err:
            x.add("record", "warn", f"not checked: {err}")
            return
        if r:
            x.records.append({"source": r.get("source"), "found_by": how, "kind": r.get("kind"), "title": r.get("title"),
                              "year": r.get("year"), "venue": r.get("venue"), "doi": r.get("doi")})
        if not issues and r:
            x.add("record", "ok", f"{r.get('source')} (by {how}): title, authors, year and venue match")
        for level, msg in issues:
            if msg.startswith("a web page or software"):
                x.add("record", "info", "no registry holds it: checked through its link")
            else:
                x.add("record", LEVEL.get(level, "info"), msg)

    @staticmethod
    def busy_arxiv(x: Entry) -> None:
        """arXiv's API can answer nothing when busy, so the record check says NOT FOUND.
        If the abs page opened and has the entry's title, that is a warning, not a fail."""
        landed = any(c["check"] == "lands on the right page" and c["status"] == "ok" for c in x.checks)
        for c in x.checks:
            if landed and c["check"] == "record" and c["status"] == "fail" and "arXiv has no paper" in c["detail"]:
                c["status"] = "warn"
                c["detail"] = ("arXiv's API gave no record (busy?), but its abs page opens with this title: "
                               "run the check again later")

    def arxiv_id(self, x: Entry) -> tuple[str | None, str | None]:
        m = ARXIV_IN.search(x.ref["text"])
        if m:
            aid, ver = m.group(1) or m.group(3), m.group(2) or m.group(4)
            mt = re.search(r"arXiv:\s?(\d{4}\.\d{4,5})(v\d+)", x.ref["text"])   # the version printed wins
            return aid, (mt.group(2) if mt else ver)
        if x.e.get("archiveprefix", "").lower() == "arxiv" and x.e.get("eprint"):
            return rec.norm_arxiv(x.e["eprint"]), None
        return None, None

    def arxiv(self, x: Entry, aid: str, version: str | None) -> None:
        latest, comment = None, ""
        try:
            feed = ET.fromstring(self.client.arxiv_atom([aid]))
            for ent in feed.findall("a:entry", ATOM):
                ident = ent.findtext("a:id", "", ATOM) or ""
                if aid in ident:
                    m = re.search(r"v(\d+)$", ident)
                    latest = int(m.group(1)) if m else None
                    comment = " ".join((ent.findtext("arxiv:comment", "", ATOM) or "").split())
        except (scholar.ServiceError, ET.ParseError):
            pass
        page = self.client.page(f"https://arxiv.org/abs/{aid}", service="arxiv")
        x.pages.append({k: page.get(k, "") for k in PAGE_KEYS})
        if page["status"] == 200:
            x.add(f"opens: arxiv.org/abs/{aid}", "ok", "200")
            share = lands_share(bibmod.tex(x.e.get("title", "")), page["title"])
            x.add("lands on the right page", "ok" if share >= 0.6 else "warn",
                  f"page title “{page['title'][:110]}”"
                  + ("" if share >= 0.6 else " (not the entry's title: is the arXiv ID right?)"))
        elif page["status"] == 404:
            x.add(f"opens: arxiv.org/abs/{aid}", "fail", "arXiv has no paper with this ID")
            return
        else:
            x.add(f"opens: arxiv.org/abs/{aid}", "warn", f"HTTP {page['status']} {page['error']}".strip()
                  + "; run the check again later")
        src_withdrawn = bool(re.search(r"\bwithdrawn\b", comment, re.I)) or "this paper has been withdrawn" in \
            (page.get("text") or "").lower()
        if src_withdrawn:
            x.add("arXiv: withdrawn", "fail", comment or "the abs page says the paper was withdrawn")
        if latest:
            if version:
                v = int(version[1:])
                if v > latest:
                    x.add("arXiv: version", "fail", f"cites {version}, but the latest is v{latest}")
                elif v < latest:
                    x.add("arXiv: version", "info", f"cites {version}; newer versions exist, up to v{latest}")
                else:
                    x.add("arXiv: version", "ok", f"cites {version}, the latest")
            elif latest > 1:
                x.add("arXiv: version", "info", f"no version cited; the latest is v{latest}")
        else:
            x.add("arXiv: version", "info", "arXiv's API gave no record (busy?); the version was not checked")
        if comment and not src_withdrawn:
            x.add("arXiv: comment", "info", comment[:200])
        if page.get("licence"):
            x.add("arXiv: licence", "info", licence_name(page["licence"]))
        self.keep_text(x, page, page["url"])

    def github(self, x: Entry, url: str) -> None:
        m = GITHUB_IN.match(url)
        owner, repo, kind, ref_name, path = m.group(1), m.group(2), m.group(3), m.group(4), m.group(5)
        api = "https://api.github.com/repos"
        try:
            d = self.client.get(f"{api}/{owner}/{repo}", "github", accept="application/vnd.github+json")
        except scholar.NotFound:
            x.add("GitHub: repository", "fail", f"{owner}/{repo} does not exist (or is private)")
            return
        except scholar.ServiceError as err:
            x.add("GitHub: repository", "warn", f"not checked: {err} (GitHub limits unauthenticated readers to "
                                                "60 requests an hour; run the check again later)")
            return
        full = d.get("full_name") or f"{owner}/{repo}"
        same = full.lower() == f"{owner}/{repo}".lower()
        x.add("GitHub: repository", "ok" if same else "warn",
              f"{full}{', archived' if d.get('archived') else ''}, last pushed {str(d.get('pushed_at'))[:10]}"
              + ("" if same else f" (renamed or moved from {owner}/{repo}: update the URL)"))
        sha = None
        cm = COMMIT_IN.search(x.ref["text"])
        if cm:
            sha = cm.group(1)
        elif ref_name and SHA.match(ref_name):
            sha = ref_name
        if sha:
            try:
                c = self.client.get(f"{api}/{full}/commits/{sha}", "github", accept="application/vnd.github+json")
                when = (((c.get("commit") or {}).get("committer") or {}).get("date") or "")[:10]
                x.add(f"GitHub: commit {sha[:12]}", "ok", f"exists, committed {when}" if when else "exists")
            except scholar.NotFound:
                x.add(f"GitHub: commit {sha[:12]}", "fail", f"no such commit in {full}")
            except scholar.ServiceError as err:
                x.add(f"GitHub: commit {sha[:12]}", "warn", f"not checked: {err}")
        if kind and path:
            try:
                self.client.get(f"{api}/{full}/contents/{path}?ref={ref_name}", "github",
                                accept="application/vnd.github+json")
                x.add(f"GitHub: file {path}", "ok", f"present at {ref_name}")
            except scholar.NotFound:
                x.add(f"GitHub: file {path}", "fail", f"not in {full} at {ref_name}")
            except scholar.ServiceError as err:
                x.add(f"GitHub: file {path}", "warn", f"not checked: {err}")

    def copy(self, x: Entry) -> None:
        t = self.proj.paths["papers_text"] / f"{x.ref['key']}.txt"
        if t.exists():
            n = t.read_text(encoding="utf-8", errors="replace").count("\f") + 1
            x.add("source text", "ok", ("no page breaks" if n == 1 else f"{n} pages") + f" in {t.parent.name}/{t.name} "
                                       "(the claims are checked against it)")
        elif x.text_file:
            x.add("source text", "info", "no copy in the workspace; the claims use the page the check opened")
        else:
            note = self.proj.paths["notes"] / f"{x.ref['key']}.md"
            x.add("source text", "info", "no text: its claims are checked against its note only" if note.exists()
                  else "no text and no note: its claims must be checked by hand (`lit.py fetch`, or a note)")


def check_all(proj, inv: dict, lit_, run_dir: Path, only: set[str] | None = None, out=print) -> list[dict]:
    """Check every entry (or only the keys in `only`). Results come in the list's order."""
    ch = Checker(proj, lit_, run_dir, out)
    res = []
    for ref in inv["references"]:
        if only and ref["key"] not in only:
            continue
        r = ch.check(ref)
        res.append(r)
        out(f"  {ref['number']:>5} {str(ref['key'] or ref['bookmark']):<40} {r['status']}")
    return res
