"""Find, file and check a thesis's sources: the engine of the literature and audit skills.

Run it inside a workspace (the folder with thesis.yaml), with `py` on Windows:

  search "WORDS" [--years 2018-2026] [--type T] [--oa] [-n 25] [--sort cited|recent]
                 [--in titles|abstracts|all] [--abstracts]
                    search OpenAlex; logs the search in sources/searches.md. Sorted searches look
                    in titles and abstracts only, unless --in all
  add ID [ID ...] --subject S --why W [--candidate] [--preprint]
                    resolve each DOI, arXiv ID, OpenAlex ID or PMCID to its registered record;
                    an included source gets a bib entry; every one gets a catalogue row
  exclude KEY|ID [...] --why W   mark sources as excluded, with the reason
  fetch [KEY ...]   download legal open-access copies of included sources, and their text
  text [KEY ...]    extract the text of the PDFs in sources/papers/ (pages kept)
  list [--status S] the catalogue, with what each source still lacks
  note KEY [KEY ...] start notes/KEY.md for each key (never overwrites)
  read KEY [--page N] [--find TEXT]
                    one page of a source's text, or every place a phrase occurs, with its page
  check-notes       check the notes and the gap list
  verify [KEY ...]  audit the bib entries against their records (never edits)
  claims DRAFT      check every number in a draft's cited sentences against the sources
  coverage [-n 15]  works the set cites often but lacks, and the most cited works citing it
  import-bib FILE [--subject S]    bring in a BibTeX or Zotero export (file each one later
                                   with `add KEY --subject S`)
  import-pdfs FOLDER --subject S   bring in a folder of PDFs (identified by their DOI or arXiv ID)
  match [N ...] [--add]            find the record of each reference the report already lists
                                   (sources/report-references.yaml, from `word.py references`);
                                   --add puts the sure ones, or entries N, in the bib
  budget            what is left of today's OpenAlex budget

Every service answer is cached in .cache/scholar/ (D23); --offline uses only the cache.
Exit status: 0 done, 1 something to check (listed), 2 the command could not run.
"""
from __future__ import annotations

import argparse
import collections
import datetime as dt
import re
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import catalogue as catmod  # noqa: E402
import claims  # noqa: E402
import papers  # noqa: E402
import records as rec  # noqa: E402
import scholar  # noqa: E402

TODAY = dt.date.today().isoformat()
SORTS = {"cited": "cited_by_count:desc", "recent": "publication_date:desc", "relevance": None}
SEARCHES_HEAD = """# Searches

Every literature search, as `lit.py search` ran it (D24). With the catalogue, it
shows how the sources were found, and lets anyone run the same search again.

| Date | Words | Filters | Shown | Found |
|---|---|---|---|---|
"""
NOTE_TEMPLATE = """# {title} ({key})

{citation}
Page numbers below are the copy in sources/papers/ (say which copy: the publisher's PDF, arXiv, ...).

| ID | Fact | Where |
|---|---|---|
| {p}1 |  |  |

Use for: (which chapter and claim). Limits: (scope: data, setting, size, year).
"""


class Lit:
    """The literature commands on one workspace."""

    def __init__(self, root: Path, paths: dict, client: scholar.Client, out=print):
        self.root = Path(root)
        self.paths = paths
        self.client = client
        self.out = out
        self.cat = catmod.Catalogue(paths["catalogue"])

    # ------------------------------------------------------------------ helpers
    def file_arg(self, p: Path | str) -> Path:
        """A path from the command line, read from the current folder or else the workspace's root."""
        import workspace
        return workspace.file_arg(p, self.root)

    def rel(self, p: Path) -> str:
        try:
            return Path(p).resolve().relative_to(self.root.resolve()).as_posix()
        except ValueError:
            return str(p)

    def bib_entries(self) -> dict:
        import bib
        p = self.paths["bib"]
        return bib.load(p) if p.exists() else {}

    def bib_match(self, entries: dict, r: dict) -> str | None:
        """The key of a bib entry for the same work: same DOI, arXiv ID or title."""
        for k, e in entries.items():
            if r.get("doi") and rec.norm_doi(e.get("doi")) == r["doi"]:
                return k
            arx = rec.norm_arxiv(e.get("eprint")) if (e.get("archiveprefix", "").lower() == "arxiv") else ""
            if not arx and "arxiv.org" in (e.get("url") or ""):
                arx = rec.norm_arxiv(e["url"])
            if r.get("arxiv") and arx == r["arxiv"]:
                return k
        for k, e in entries.items():
            if r.get("title") and rec.similarity(e.get("title", ""), r["title"]) >= 0.95:
                return k
        return None

    def append_bib(self, text: str) -> None:
        """Append entries; the file must still parse, or nothing changes."""
        import bib
        p = self.paths["bib"]
        old = p.read_text(encoding="utf-8") if p.exists() else ""
        new = old + ("" if old.endswith("\n") or not old else "\n") + "\n" + text
        part = p.with_suffix(".bib.part")
        part.write_text(new, encoding="utf-8", newline="\n")
        try:
            bib.load(part)
        except (SystemExit, Exception) as e:   # noqa: BLE001
            part.unlink(missing_ok=True)
            raise RuntimeError(f"the new entry would break the bib file ({e}); nothing written") from None
        part.replace(p)

    def text_file(self, key: str) -> Path:
        return self.paths["papers_text"] / f"{key}.txt"

    # ------------------------------------------------------------------ resolving
    def resolve(self, ident: str, fresh: bool = False) -> dict:
        kind, value = rec.parse_identifier(ident)
        if kind == "doi":
            return self.resolve_doi(value, fresh=fresh)
        if kind == "arxiv":
            return self.resolve_arxiv(value, fresh=fresh)
        if kind == "openalex":
            w = self.client.openalex_work(value, cache=not fresh)
            doi = rec.norm_doi(w.get("doi"))
            if doi.startswith("10.48550/arxiv."):
                return self.resolve_arxiv(doi.split("arxiv.", 1)[1], fresh=fresh)
            if doi:
                return self.resolve_doi(doi, work=w)
            return rec.from_openalex(w)
        if kind == "pmcid":
            hit = self.client.europepmc_search(f"PMCID:{value}")
            if hit and hit.get("doi"):
                r = self.resolve_doi(rec.norm_doi(hit["doi"]), fresh=fresh)
                r["pmcid"] = r.get("pmcid") or value
                return r
            raise scholar.NotFound(f"Europe PMC has no DOI for {value}")
        raise ValueError(f"not a DOI, arXiv ID, OpenAlex work ID or PMCID: {ident}")

    def resolve_doi(self, doi: str, work: dict | None = None, fresh: bool = False) -> dict:
        if doi.startswith("10.48550/arxiv."):
            return self.resolve_arxiv(doi.split("arxiv.", 1)[1], fresh=fresh)
        ra = self.client.registration_agency(doi)
        if ra is None:
            raise scholar.NotFound(f"doi.org does not know the DOI {doi}")
        if ra == "Crossref":
            r = rec.from_crossref(self.client.crossref_work(doi))
        elif ra == "DataCite":
            r = rec.from_datacite(self.client.datacite_doi(doi))
        else:
            r = rec.from_csl(self.client.csl(doi))
            r["source"] = f"doi.org ({ra})"
        r["doi"] = r.get("doi") or doi
        if work is None:
            try:
                work = self.client.openalex_work("doi:" + doi, cache=not fresh)
            except scholar.NotFound:
                work = None
        if work:
            rec.add_openalex(r, work)
        return r

    def resolve_arxiv(self, aid: str, fresh: bool = False) -> dict:
        aid = rec.norm_arxiv(aid)
        found = [x for x in rec.from_arxiv_atom(self.client.arxiv_atom([aid])) if x["arxiv"] == aid]
        if not found:
            raise scholar.NotFound(f"arXiv has no paper {aid}")
        r = found[0]
        try:
            w = self.client.openalex_work("doi:10.48550/arxiv." + aid, cache=not fresh)
            oa_pdf = r["oa_pdf"]
            rec.add_openalex(r, w)
            r["oa_pdf"] = oa_pdf
        except scholar.NotFound:
            pass
        return r

    def published_version(self, r: dict) -> dict | None:
        """For a preprint without a known published DOI: a published work with the
        same title and first author, from an OpenAlex title filter (costs like a search)."""
        words = " ".join(rec.norm_title(r["title"]).split()[:12])
        if not words:
            return None
        try:
            hits = self.client.openalex_list({"title.search": words}, per_page=10)
        except scholar.ServiceError:
            return None
        fam = rec.norm_title((r["authors"][0].get("family") or r["authors"][0].get("literal") or "")
                             if r["authors"] else "")
        for w in hits:
            cand = rec.from_openalex(w)
            if cand["kind"] == "preprint" or not cand.get("doi") or cand["doi"].startswith("10.48550/"):
                continue
            if rec.similarity(cand["title"], r["title"]) < 0.93:
                continue
            cf = rec.norm_title((cand["authors"][0].get("family") or "") if cand["authors"] else "")
            if fam and cf and fam not in cf and cf not in fam:
                continue
            return cand
        return None

    def find_by_title(self, title: str, first_author: str = "") -> dict | None:
        words = " ".join(rec.norm_title(title).split()[:14])
        if not words:
            return None
        hits = self.client.openalex_list({"title.search": words}, per_page=10)
        best, score = None, 0.0
        for w in hits:
            s = rec.similarity(w.get("title") or w.get("display_name") or "", title)
            if s > score:
                best, score = w, s
        if best is None or score < 0.9:
            return None
        r = rec.from_openalex(best)
        if first_author and r["authors"]:
            fam = rec.norm_title(r["authors"][0].get("family") or "")
            fa = rec.norm_title(first_author)
            if fam and fa and fa not in fam and fam not in fa:
                return None
        return r

    # ------------------------------------------------------------------ catalogue rows
    def row_values(self, r: dict, key: str) -> dict:
        names = [a.get("family") or a.get("literal") or "" for a in r["authors"]]
        authors = "; ".join(names[:3]) + (" et al." if len(names) > 3 else "")
        return {"key": key, "year": r.get("year") or "", "title": r.get("title") or "", "authors": authors,
                "venue": r.get("venue") or r.get("publisher") or "", "kind": r.get("kind") or "",
                "doi": r.get("doi") or "", "arxiv": r.get("arxiv") or "", "openalex": r.get("openalex") or "",
                "pmcid": r.get("pmcid") or "", "cited_by": "" if r.get("cited_by") is None else r["cited_by"],
                "oa_pdf": r.get("oa_pdf") or "", "oa_url": r.get("oa_url") or ""}

    # ------------------------------------------------------------------ search
    def search(self, words: str, years: str | None = None, kind: str | None = None, oa: bool = False,
               n: int = 25, sort: str | None = None, abstracts: bool = False, where: str | None = None) -> int:
        # Sorted by citations or date, a full-text match brings up famous works that only mention
        # the words somewhere in their text (D36): such searches look in titles and abstracts.
        where = where or ("abstracts" if sort in ("cited", "recent") else "all")
        if where not in ("all", *scholar.SEARCH_FIELDS):
            raise ValueError("--in takes titles, abstracts or all")
        filters = {}
        if years:
            if not re.fullmatch(r"\d{4}(-\d{4})?|\d{4}-|-\d{4}", years):
                raise ValueError("--years takes 2018-2026, 2018- or -2020")
            filters["publication_year"] = years
        if kind:
            filters["type"] = kind
        if oa:
            filters["is_oa"] = "true"
        res = self.client.openalex_search(words, filters, per_page=n, sort=SORTS.get(sort or "relevance"),
                                          abstracts=abstracts, where=where)
        total = (res.get("meta") or {}).get("count", 0)
        results = res.get("results") or []
        self.out(f"OpenAlex: {total} works match “{words}” in their "
                 + {"all": "titles, abstracts or full texts", "abstracts": "titles or abstracts",
                    "titles": "titles"}[where]
                 + (f" ({', '.join(f'{k}={v}' for k, v in filters.items())})" if filters else "")
                 + f"; the first {len(results)}" + (f", by {sort}" if sort and sort != "relevance" else "") + ":")
        for i, w in enumerate(results, 1):
            r = rec.from_openalex(w)
            row = self.cat.find(doi=r.get("doi") or "", arxiv=r.get("arxiv") or "", openalex=r.get("openalex") or "")
            mark = f"[{row['status']}: {row['key']}] " if row else ""
            first = r["authors"][0] if r["authors"] else {}
            who = (first.get("family") or first.get("literal") or "?") + (" et al." if len(r["authors"]) > 1 else "")
            ident = r["doi"] or (f"arXiv:{r['arxiv']}" if r.get("arxiv") else r["openalex"])
            flags = []
            if r.get("is_retracted"):
                flags.append("RETRACTED")
            if r.get("oa_pdf") or r.get("arxiv"):
                flags.append("open copy")
            self.out(f"{i:>3}. {mark}{r['year']} {who}: {r['title']}")
            self.out(f"     {r['kind']}, {r['venue'] or 'no venue'}; cited by {r['cited_by'] or 0}; {ident}"
                     + (f"; {', '.join(flags)}" if flags else ""))
            if abstracts:
                ab = rec.abstract_from_index(w.get("abstract_inverted_index"))
                if ab:
                    self.out("     " + (ab if len(ab) <= 700 else ab[:699] + "…"))
        self.log_search(words, filters, sort, len(results), total, where)
        self.out(self.client.budget_line())
        return 0

    def log_search(self, words: str, filters: dict, sort: str | None, shown: int, total: int,
                   where: str = "all") -> None:
        p = self.paths["searches"]
        p.parent.mkdir(parents=True, exist_ok=True)
        text = p.read_text(encoding="utf-8") if p.exists() else SEARCHES_HEAD
        f = ", ".join([f"in={where}"] * (where != "all") + [f"{k}={v}" for k, v in filters.items()])
        if sort and sort != "relevance":
            f = (f + ", " if f else "") + f"sort={sort}"
        cell = words.replace("|", "\\|")
        text = text.rstrip("\n") + f"\n| {TODAY} | {cell} | {f or '-'} | {shown} | {total} |\n"
        p.write_text(text, encoding="utf-8", newline="\n")

    # ------------------------------------------------------------------ add, exclude
    def add(self, idents: list[str], subject: str = "", why: str = "", candidate: bool = False,
            preprint: bool = False) -> int:
        entries = self.bib_entries()
        taken = set(entries) | {r["key"] for r in self.cat.rows}
        problems = 0
        for ident in idents:
            known = self.cat.find(key=ident)
            target = ident
            if known:
                target = known["doi"] or (f"arXiv:{known['arxiv']}" if known["arxiv"] else known["openalex"])
            try:
                r = self.resolve(target)
            except (scholar.ServiceError, ValueError) as e:
                self.out(f"!! {ident}: {e}")
                problems += 1
                continue
            if r["kind"] == "preprint" and not preprint:
                if r.get("published_doi"):
                    self.out(f"   {ident}: published as DOI {r['published_doi']}; adding the published version "
                             "(its arXiv copy stays the open copy)")
                    arx = r.get("arxiv")
                    try:
                        r = self.resolve_doi(r["published_doi"])
                        r["arxiv"] = r.get("arxiv") or arx
                    except scholar.ServiceError as e:
                        self.out(f"   could not read the published version ({e}); adding the preprint")
                else:
                    pub = self.published_version(r)
                    if pub:
                        self.out(f"   {ident}: a published version seems to exist: {pub['venue']}, {pub['year']}, "
                                 f"DOI {pub['doi']}. If it is the same work, add that DOI instead and exclude this.")
            status = "candidate" if candidate else "included"
            reason = why
            if r.get("is_retracted"):
                status = "excluded"
                reason = "RETRACTED: " + (why or "retracted, so not usable as evidence")
                self.out(f"!! {ident}: the work is RETRACTED; recorded as excluded")
                problems += 1
            row = self.cat.find(doi=r.get("doi") or "", arxiv=r.get("arxiv") or "", openalex=r.get("openalex") or "")
            in_bib = self.bib_match(entries, r)
            key = in_bib or (row["key"] if row else None) or (known["key"] if known else None) \
                or rec.make_key(r, taken)
            taken.add(key)
            if row and row["status"] == "included" and status == "candidate":
                status = "included"
            wrote = ""
            if status == "included" and not in_bib:
                try:
                    self.append_bib(rec.bibtex(r, key))
                except RuntimeError as e:
                    self.out(f"!! {ident}: {e}")
                    problems += 1
                    continue
                entries[key] = {"key": key, "doi": r.get("doi") or "", "title": r["title"], "type": "",
                                "archiveprefix": "arXiv" if r.get("arxiv") and not r.get("doi") else "",
                                "eprint": r.get("arxiv") or ""}
                wrote = "bib entry written"
            elif in_bib:
                wrote = f"already in the bib as {in_bib}"
            vals = self.row_values(r, key)
            vals.update(status=status, why=reason, subject=catmod.slug(subject) if subject else "",
                        checked=f"{TODAY} {r['source']}" + (" + OpenAlex" if r.get("openalex") and
                                                            r["source"] != "OpenAlex" else ""))
            existing = self.cat.find(key=key) or row
            if existing and existing["doi"] and not r.get("doi"):
                # A preprint of a published work already catalogued: keep the published
                # version's description; only fill what it lacks (its arXiv ID, say).
                for c in ("year", "title", "authors", "venue", "kind", "cited_by", "oa_pdf", "oa_url", "checked"):
                    if existing[c]:
                        vals.pop(c, None)
            if not existing:
                vals["added"] = TODAY
            self.cat.upsert(vals)
            self.out(f"{status:>9}  {key}: {r['year']} {r['kind']}, {r['title'][:80]}"
                     + (f" [{r['source']}]" if r.get("source") else "") + (f"; {wrote}" if wrote else ""))
            if r["source"] == "OpenAlex" and wrote == "bib entry written":
                self.out(f"   {key}: no registry holds this work (no DOI), so its entry comes from OpenAlex. Check its "
                         "title (and its capitals), authors, venue and URL against the paper's first page, and "
                         "correct the entry by hand.")
                problems += 1
        self.cat.save()
        return 1 if problems else 0

    def exclude(self, idents: list[str], why: str) -> int:
        if not why:
            raise ValueError("say why with --why: the catalogue keeps the reason")
        problems = 0
        for ident in idents:
            row = self.cat.find(key=ident)
            if row is None:
                kind, value = rec.parse_identifier(ident)
                row = self.cat.find(doi=value if kind == "doi" else "", arxiv=value if kind == "arxiv" else "",
                                    openalex=value if kind == "openalex" else "")
            if row is None:
                try:
                    r = self.resolve(ident)
                except (scholar.ServiceError, ValueError) as e:
                    self.out(f"!! {ident}: {e}")
                    problems += 1
                    continue
                taken = set(self.bib_entries()) | {x["key"] for x in self.cat.rows}
                row = self.cat.upsert({**self.row_values(r, rec.make_key(r, taken)), "added": TODAY,
                                       "checked": f"{TODAY} {r['source']}"})
            row["status"], row["why"] = "excluded", why
            note = ""
            if row["key"] in self.bib_entries():
                note = " (it stays in the bib: remove the entry by hand if no draft cites it)"
            self.out(f" excluded  {row['key']}: {row['title'][:80]}{note}")
        self.cat.save()
        return 1 if problems else 0

    # ------------------------------------------------------------------ fetch, text
    def fetch(self, keys: list[str] | None = None) -> int:
        rows = [r for r in self.cat.rows if (r["key"] in keys if keys else r["status"] == "included")]
        if keys:
            missing = set(keys) - {r["key"] for r in rows}
            for k in sorted(missing):
                self.out(f"!! {k}: not in the catalogue (add it first)")
        got, had, text_only, by_hand, datasets = [], [], [], [], []
        for row in rows:
            key = row["key"]
            if row["pdf"] and (self.root / row["pdf"]).exists():
                continue
            if row["kind"] == "dataset":
                datasets.append(key)
                continue
            dest = self.paths["papers"] / (row["subject"] or "general") / f"{key}.pdf"
            have = self._own_pdf(key, dest)
            if have:                       # the students' own copy: used where it is, never moved
                row["pdf"] = self.rel(have)
                txt = self.text_file(key)
                if not txt.exists() or not self._pages_match(have, txt):
                    self._extract(have, row)
                had.append(f"{key} ({self.rel(have)})")
                continue
            urls = []
            if row["oa_pdf"] and "arxiv.org" not in row["oa_pdf"]:
                urls.append(row["oa_pdf"])
            if row["arxiv"]:
                urls.append(f"https://arxiv.org/pdf/{row['arxiv']}")
            elif row["oa_pdf"] and row["oa_pdf"] not in urls:
                urls.append(row["oa_pdf"])
            reasons = []
            for url in urls:
                try:
                    self.client.download_pdf(url, dest)
                except scholar.ServiceError as e:
                    reasons.append(f"{url}: {e}")
                    continue
                row["pdf"] = self.rel(dest)
                kind = "arXiv copy" if "arxiv.org" in url else "open copy"
                got.append(f"{key} ({kind})")
                self._extract(dest, row)
                break
            else:
                if row["pmcid"]:
                    try:
                        xml = self.client.europepmc_fulltext(row["pmcid"])
                        out = self.text_file(key)
                        out.parent.mkdir(parents=True, exist_ok=True)
                        out.write_text(papers.jats_text(xml), encoding="utf-8", newline="\n")
                        row["text"] = self.rel(out)
                        text_only.append(f"{key} (Europe PMC {row['pmcid']})")
                    except (scholar.ServiceError, Exception) as e:  # noqa: BLE001
                        reasons.append(f"Europe PMC {row['pmcid']}: {e}")
                landing = row["oa_url"] or (f"https://doi.org/{row['doi']}" if row["doi"] else "")
                by_hand.append((key, landing, dest, reasons))
        self.cat.save()
        if had:
            self.out(f"already in your papers folder, not downloaded again: {', '.join(had)}")
        self.out(f"downloaded {len(got)}: {', '.join(got) or '-'}")
        if text_only:
            self.out(f"text only, no PDF (page numbers unknown): {', '.join(text_only)}")
        if datasets:
            self.out(f"datasets, no paper to fetch (their notes quote the record): {', '.join(datasets)}")
        if by_hand:
            self.out("download these in a browser (or through the library), and save each PDF as shown:")
            for key, landing, dest, reasons in by_hand:
                self.out(f"  {key}: {landing or 'no landing page known'} -> {self.rel(dest)}")
                for r in reasons[:2]:
                    self.out(f"      tried {r}")
            self.out("then run `lit.py text` to extract their text.")
        return 1 if by_hand else 0

    def read(self, key: str, page: int | None = None, find: str | None = None, width: int = 160) -> int:
        """Show one page of a source's text, or every place a phrase occurs with
        its page (and section, for text with headings). Line breaks inside the
        phrase do not matter."""
        f = self.text_file(key)
        if not f.exists():
            self.out(f"!! {key}: no text yet (run `lit.py fetch`, or `lit.py text` for a PDF you saved)")
            return 1
        text = f.read_text(encoding="utf-8")
        pages = text.split(papers.PAGE_BREAK)
        paged = len(pages) > 1
        where = f"{len(pages)} pages" if paged else "no page numbers (Europe PMC text: cite the section)"
        if page is not None:
            if not paged or not 1 <= page <= len(pages):
                self.out(f"!! {key}: there is no page {page} ({where})")
                return 1
            self.out(f"## {key}, page {page} of {len(pages)} (PDF page; the note says which copy)")
            self.out(pages[page - 1].strip())
            return 0
        if not find:
            self.out(f"{key}: {where}, {len(text):,} characters. Use --page N or --find TEXT.")
            return 0
        pat = re.compile(r"\s+".join(map(re.escape, find.split())), re.I)
        hits = list(pat.finditer(text))
        if not hits:
            self.out(f"{key}: “{find}” not found ({where})")
            return 1
        self.out(f"{key}: “{find}” found {len(hits)} time{'s' if len(hits) > 1 else ''} ({where})")
        for m in hits:
            heads = re.findall(r"(?m)^#{1,4} (.+)$", text[:m.start()])
            label = f"p. {papers.page_of(text, m.start())}" if paged else (f"§ {heads[-1].strip()}" if heads else "-")
            context = re.sub(r"\s+", " ", text[max(0, m.start() - width):m.end() + width]).strip()
            self.out(f"  {label}: …{context}…")
        return 0

    @staticmethod
    def _pages_match(pdf: Path, txt: Path) -> bool:
        """Whether a text file has one page per page of its PDF. Text made by an
        older kit may have no page breaks, or too many (D26)."""
        try:
            import pymupdf
            with pymupdf.open(pdf) as doc:
                n = doc.page_count
        except Exception:  # noqa: BLE001  (cannot tell: keep the text)
            return True
        return txt.read_text(encoding="utf-8").count(papers.PAGE_BREAK) + 1 == n

    def _own_pdf(self, key: str, dest: Path) -> Path | None:
        """A PDF named after the key that the students already have: in its
        subject folder, or anywhere else under the papers folder."""
        if dest.exists():
            return dest
        folder = self.paths["papers"]
        found = sorted(folder.rglob(f"{key}.pdf")) if folder.exists() else []
        return found[0] if found else None

    def _extract(self, pdf: Path, row: dict | None) -> str:
        out = self.text_file(pdf.stem)
        out.parent.mkdir(parents=True, exist_ok=True)
        text = papers.pdf_text(pdf)
        out.write_text(text, encoding="utf-8", newline="\n")
        if row is not None:
            row["text"] = self.rel(out)
        return text

    def text(self, keys: list[str] | None = None, force: bool = False) -> int:
        folder = self.paths["papers"]
        pdfs = sorted(folder.rglob("*.pdf")) if folder.exists() else []
        done, kept, failed, unnamed, scans, refreshed = 0, 0, [], [], [], []
        known = {r["key"] for r in self.cat.rows} | set(self.bib_entries())
        for pdf in pdfs:
            key = pdf.stem
            if keys and key not in keys:
                continue
            out = self.text_file(key)
            row = self.cat.find(key=key)
            if row is not None and not row["pdf"]:
                row["pdf"] = self.rel(pdf)
            if out.exists() and out.stat().st_mtime >= pdf.stat().st_mtime and not force:
                if self._pages_match(pdf, out):
                    kept += 1
                    if row is not None and not row["text"]:
                        row["text"] = self.rel(out)
                    continue
                refreshed.append(key)     # made by an older kit: no page breaks, or too many
            try:
                text = self._extract(pdf, row)
            except Exception as e:  # noqa: BLE001  (report and go on)
                failed.append(f"{self.rel(pdf)} ({e})")
                continue
            done += 1
            if len(text.strip()) < 500:
                scans.append(self.rel(pdf))
            if key not in known:
                unnamed.append(self.rel(pdf))
        self.cat.save()
        self.out(f"text extracted: {done}, already there: {kept}, failed: {len(failed)}")
        if refreshed:
            self.out(f"  extracted again, because their pages did not match the PDF: {', '.join(sorted(set(refreshed)))}")
        for f in failed:
            self.out(f"  !! could not read {f}")
        for s in scans:
            self.out(f"  !! {s}: almost no text (a scanned PDF?): its numbers cannot be checked")
        for u in unnamed:
            self.out(f"  note: {u} is not named after a bib key, so no check can link it to a source")
        return 1 if failed or scans else 0

    # ------------------------------------------------------------------ list, note
    def list_sources(self, status: str | None = None) -> int:
        rows = [r for r in self.cat.rows if not status or r["status"] == status]
        c = self.cat.count()
        self.out(f"catalogue: {c['included']} included, {c['candidate']} candidates, {c['excluded']} excluded")
        notes = self.paths["notes"]
        entries = self.bib_entries()
        for r in sorted(rows, key=lambda r: (r["status"], r["subject"], r["key"])):
            lacks = []
            if r["status"] == "included":
                if r["key"] not in entries:
                    lacks.append("bib entry")
                paper = r["kind"] != "dataset"      # a dataset has no paper: its note quotes its record
                if paper and (not r["pdf"] or not (self.root / r["pdf"]).exists()):
                    lacks.append("PDF")
                if paper and not self.text_file(r["key"]).exists():
                    lacks.append("text")
                if not (notes / f"{r['key']}.md").exists():
                    lacks.append("note")
            self.out(f"  {r['status']:<9} {r['subject'] or '-':<14} {r['key']:<28} {r['year']:<4} "
                     f"{r['kind']:<10} {r['title'][:60]}" + (f"  [needs: {', '.join(lacks)}]" if lacks else ""))
        return 0

    def note(self, key: str) -> int:
        import bib
        entries = self.bib_entries()
        if key not in entries:
            self.out(f"!! {key} is not in the bib: add the source first")
            return 1
        p = self.paths["notes"] / f"{key}.md"
        if p.exists():
            self.out(f"{self.rel(p)} exists: nothing changed")
            return 0
        e = entries[key]
        title = bib.tex(e.get("title", key))
        short = re.split(r"[:.?]", title)[0].strip() or title
        word = re.sub(r"^[a-z]+\d{4}", "", key) or key
        prefix = (re.sub(r"[^A-Za-z]", "", word)[:1] or "F").upper()
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(NOTE_TEMPLATE.format(title=short, key=key, citation=bib.format_entry(e), p=prefix),
                     encoding="utf-8", newline="\n")
        self.out(f"made {self.rel(p)}: fill in one fact per row, with its exact numbers and where it is")
        return 0

    def notes(self, keys: list[str]) -> int:
        """Start the note of each key: 0 if every one was made or exists, else 1."""
        return max([self.note(k) for k in keys] + [0])

    def check_notes(self) -> int:
        problems, counts = claims.check_notes(self.paths["notes"], set(self.bib_entries()),
                                              self.paths["papers_text"])
        gaps = claims.check_gaps(self.paths["notes"] / "gaps.md", self.paths["notes"])
        self.out(f"notes: {len(counts)}, facts: {sum(counts.values())}")
        for level, name, msg in problems:
            self.out(f"  {level:<4} {name}: {msg}")
        for level, msg in gaps:
            self.out(f"  {level:<4} gaps.md: {msg}")
        included = [r["key"] for r in self.cat.rows if r["status"] == "included"]
        no_note = [k for k in included if k not in counts]
        if no_note:
            self.out(f"  INFO included sources without a note: {', '.join(no_note)}")
        bad = [p for p in problems if p[0] == "FAIL"] + [g for g in gaps if g[0] == "FAIL"]
        warn = [p for p in problems if p[0] == "WARN"] + [g for g in gaps if g[0] == "WARN"]
        self.out(f"RESULT: {'FAIL' if bad else 'WARN' if warn else 'PASS'}")
        return 1 if bad or warn else 0

    # ------------------------------------------------------------------ the audit
    def verify(self, keys: list[str] | None = None) -> int:
        entries = self.bib_entries()
        if keys:
            unknown = [k for k in keys if k not in entries]
            if unknown:
                self.out(f"!! not in the bib: {', '.join(unknown)}")
            entries = {k: e for k, e in entries.items() if k in keys}
        lines = [f"# Source check, {TODAY}", "", "Each bib entry against its registered record (D27).", ""]
        counts = collections.Counter()
        for key, e in entries.items():
            r, how, issues = self.check_entry(e)
            level = "FAIL" if any(i[0] == "FAIL" for i in issues) else \
                "WARN" if any(i[0] == "WARN" for i in issues) else "OK"
            counts[level] += 1
            src = f" [{r['source']}" + (f", by {how}" if how else "") + "]" if r else ""
            self.out(f"{level:<4} {key}{src}")
            lines.append(f"- **{level}** `{key}`{src}")
            for lv, msg in issues:
                self.out(f"       {lv}: {msg}")
                lines.append(f"  - {lv}: {msg}")
        if not keys:
            for level, msg in self.cross_check():
                counts[level] += 1
                self.out(f"{level:<4} {msg}")
                lines.append(f"- **{level}** {msg}")
        summary = f"RESULT: {counts['OK']} OK, {counts['WARN']} WARN, {counts['FAIL']} FAIL"
        self.out(summary)
        lines += ["", summary, ""]
        self._write_audit("sources", lines)
        self.out(self.client.budget_line())
        return 1 if counts["FAIL"] or counts["WARN"] else 0

    def check_entry(self, e: dict) -> tuple[dict | None, str, list[tuple[str, str]]]:
        """One bib entry against its registered record, fetched again: (the record or
        None, how it was found, [(level, message)]). The audit and the reference
        check (refcheck.py) both use it."""
        import bib
        found, how = self._record_for(e)
        issues: list[tuple[str, str]] = []
        if isinstance(found, str):
            issues.append(("FAIL" if found.startswith("NOT FOUND") else "INFO", found))
            return None, "", issues
        r = found
        issues += rec.compare(e, r, plain=bib.tex)
        if e["kind"] == "arxiv" or r["kind"] == "preprint":
            if r.get("published_doi"):
                issues.append(("WARN", f"cited as a preprint, but it is published: DOI {r['published_doi']}"))
            else:
                pub = self.published_version(r)
                if pub:
                    issues.append(("WARN", f"cited as a preprint; a published version seems to exist: "
                                           f"{pub['venue']}, {pub['year']}, DOI {pub['doi']}"))
        if how == "title" and r.get("doi"):
            issues.append(("INFO", f"found by its title; the record has the DOI {r['doi']}: add it to the entry"))
        return r, how, issues

    def cross_check(self) -> list[tuple[str, str]]:
        """The drafts, the bib and the catalogue agree: every cited key is in the
        bib, no cited source is excluded, every included source has its entry."""
        entries = self.bib_entries()
        cited: dict[str, list[str]] = {}
        drafts = self.paths["drafts"]
        for p in sorted(drafts.glob("*.md")) if drafts.exists() else []:
            if p.name.lower() == "readme.md":       # the draft format, with example citations
                continue
            text = re.sub(r"<!--.*?-->", "", p.read_text(encoding="utf-8"), flags=re.S)
            for k in claims.CITE.findall(text):
                cited.setdefault(k, [])
                if p.name not in cited[k]:
                    cited[k].append(p.name)
        out = []
        for k, where in sorted(cited.items()):
            row = self.cat.find(key=k)
            if k not in entries:
                out.append(("FAIL", f"`{k}` is cited in {', '.join(where)} but is not in the bib"))
            elif row and row["status"] == "excluded":
                out.append(("WARN", f"`{k}` is cited in {', '.join(where)}, but the catalogue excludes it "
                                    f"({row['why'] or 'no reason given'})"))
        for row in self.cat.rows:
            if row["status"] == "included" and row["key"] not in entries:
                out.append(("WARN", f"`{row['key']}` is included in the catalogue but has no bib entry"))
        return out

    def _record_for(self, e: dict) -> tuple[dict | str, str]:
        """(the record, how it was found) or (a message, '')."""
        doi = rec.norm_doi(e.get("doi"))
        arx = rec.norm_arxiv(e.get("eprint")) if e.get("archiveprefix", "").lower() == "arxiv" else ""
        if not arx and "arxiv.org" in (e.get("url") or ""):
            arx = rec.norm_arxiv(re.sub(r".*arxiv\.org/(abs|pdf)/", "", e["url"]))
        try:
            if doi:
                return self.resolve_doi(doi, fresh=True), "DOI"
            if arx:
                return self.resolve_arxiv(arx, fresh=True), "arXiv ID"
            import bib
            first = e["names"][0].get("last", "") if e.get("names") else ""
            r = self.find_by_title(bib.tex(e.get("title", "")), first)
            if r:
                return r, "title"
        except scholar.NotFound as err:
            return f"NOT FOUND: {err}", ""
        except scholar.ServiceError as err:
            return f"not checked: {err}", ""
        if e["kind"] in ("web", "software", "other") and e.get("url"):
            return "a web page or software: no registry has it; open the URL and check it by hand", ""
        return "NOT FOUND: no DOI or arXiv ID, and no work with this title in OpenAlex: check that it exists", ""

    def _write_audit(self, name: str, lines: list[str]) -> Path:
        d = self.paths["cache"] / "audit"
        d.mkdir(parents=True, exist_ok=True)
        p = d / f"{name}_{TODAY}.md"
        p.write_text("\n".join(lines), encoding="utf-8", newline="\n")
        self.out(f"report: {self.rel(p)}")
        return p

    def claims(self, draft: Path, verbose: bool = False) -> int:
        draft = self.file_arg(draft)
        years = {k: e.get("year", "") for k, e in self.bib_entries().items()}
        src = claims.Sources(self.paths["papers_text"], self.paths["notes"], years)
        res = claims.check_draft(draft.read_text(encoding="utf-8"), src)
        lines = claims.draft_report(draft.name, res, verbose=verbose)
        for ln in lines:
            if ln.startswith("# "):
                continue
            self.out(ln)
        result = "FAIL" if res.missing else "WARN" if res.no_source or res.uncited else "PASS"
        self.out(f"RESULT: {result}")
        self._write_audit(f"claims_{draft.stem}", lines + [f"RESULT: {result}"])
        return 1 if result != "PASS" else 0

    def coverage(self, top: int = 15) -> int:
        rows = [r for r in self.cat.rows if r["status"] == "included"]
        own, refs = set(), collections.Counter()
        known = {r["openalex"] for r in self.cat.rows if r["openalex"]}
        for row in rows:
            ident = f"doi:{row['doi']}" if row["doi"] else row["openalex"]   # by DOI: cached by add
            if not ident:
                continue
            try:
                w = self.client.openalex_work(ident)
            except scholar.ServiceError:
                continue
            wid = (w.get("id") or "").rsplit("/", 1)[-1]
            if wid:
                own.add(wid)
                row["openalex"] = row["openalex"] or wid
            for ref in w.get("referenced_works") or []:
                refs[ref.rsplit("/", 1)[-1]] += 1
        self.cat.save()
        if not own:
            self.out("no included source has an OpenAlex record yet: add sources first")
            return 1
        lines = [f"# Coverage, {TODAY}", "", f"{len(rows)} included sources, {len(own)} of them in OpenAlex.", ""]
        years = collections.Counter(r["year"] for r in rows if r["year"])
        kinds = collections.Counter(r["kind"] for r in rows)
        lines.append("By year: " + ", ".join(f"{y}: {n}" for y, n in sorted(years.items())))
        lines.append("By kind: " + ", ".join(f"{k}: {n}" for k, n in kinds.most_common()))
        often = [(w, n) for w, n in refs.most_common() if w not in own and w not in known and n >= 2][:top]
        lines += ["", f"## Cited by two or more of your sources, not in your catalogue ({len(often)})", ""]
        if often:
            found = self.client.openalex_many([w for w, _ in often])
            details = {(w.get('id') or '').rsplit('/', 1)[-1]: w for w in found}
            for wid, n in often:
                w = details.get(wid)
                if not w:            # the list filter misses some works; one by ID is free
                    try:
                        w = self.client.openalex_work(wid)
                    except scholar.ServiceError:
                        w = None
                if w:
                    r = rec.from_openalex(w)
                    lines.append(f"- cited by {n}: {r['year']} {self._who(r)}, “{r['title']}”, "
                                 f"{r['venue'] or r['kind']}; {r['doi'] or wid}")
                else:
                    lines.append(f"- cited by {n}: {wid} (OpenAlex gave no details)")
        else:
            lines.append("- none: your sources share no reference that you lack")
        try:
            citing = self.client.openalex_list({"cites": "|".join(sorted(own)[:50])}, per_page=min(50, top * 3),
                                               sort="cited_by_count:desc")
        except scholar.ServiceError as e:
            citing = None
            lines.append(f"(could not list the works citing your sources: {e})")
        new = [w for w in citing or [] if (w.get("id") or "").rsplit("/", 1)[-1] not in own | known][:top]
        lines += ["", f"## The most cited works that cite your sources, not in your catalogue ({len(new)})", ""]
        if not new and citing is not None:
            lines.append("- none found")
        for w in new:
            r = rec.from_openalex(w)
            lines.append(f"- {r['year']} {self._who(r)}, “{r['title']}”, {r['venue'] or r['kind']}; "
                         f"cited by {r['cited_by']}; {r['doi'] or r['openalex']}")
        lines += ["", "Read these lists as leads, not as gaps: decide for each whether it belongs in the review, "
                      "then add it (`lit.py add`) or exclude it with a reason (`lit.py exclude`).", ""]
        for ln in lines[1:]:
            self.out(ln)
        self._write_audit("coverage", lines)
        self.out(self.client.budget_line())
        return 0

    @staticmethod
    def _who(r: dict) -> str:
        a = r["authors"][0] if r["authors"] else {}
        return (a.get("family") or a.get("literal") or "?") + (" et al." if len(r["authors"]) > 1 else "")

    # ------------------------------------------------------------------ imports
    # ------------------------------------------------------------------ the report's own list
    def _match_entry(self, e: dict) -> dict:
        """The registered record of one typed reference: {status, id, title, year, author,
        source, why}. Status: sure, check (a person must compare) or none."""
        title = str(e.get("title") or "")
        fam = rec.norm_title(str(e.get("author") or ""))
        tried = []

        def judge(r: dict, how: str) -> dict:
            names = [rec.norm_title(a.get("family") or a.get("literal") or "") for a in r["authors"]]
            score = rec.similarity(r.get("title") or "", title) if title else 0.0
            inside = rec.norm_title(r.get("title") or "") in rec.norm_title(str(e.get("text") or ""))
            why = []
            if not (score >= 0.9 or inside):
                why.append(f"the title is different: {(r.get('title') or '?')[:90]!r}")
            if e.get("year") and r.get("year") and abs(int(e["year"]) - int(r["year"])) > (0 if how == "title" else 1):
                why.append(f"the record says {r['year']}, the report {e['year']}")
            if fam and names and not any(fam in n or n in fam for n in names if n):
                why.append(f"{e['author']!r} is not among its authors ({', '.join(n for n in names[:3])})")
            if r.get("is_retracted"):
                why.append("the work is RETRACTED")
            ident = r.get("doi") or (f"arXiv:{r['arxiv']}" if r.get("arxiv") else r.get("openalex") or "")
            return {"status": "check" if why else "sure", "id": ident, "title": r.get("title") or "",
                    "year": r.get("year"), "by": how, **({"why": "; ".join(why)} if why else {})}

        best = None
        for kind, value in (("DOI", e.get("doi")), ("arXiv", f"arXiv:{e['arxiv']}" if e.get("arxiv") else "")):
            if not value:
                continue
            try:
                m = judge(self.resolve(str(value)), kind)
            except (scholar.NotFound, ValueError):
                tried.append(f"its {kind} ({value}) is not registered")
                continue
            if m["status"] == "sure":
                return m
            best = best or m
        if title:
            r = self.find_by_title(title)
            if r is not None:
                if r.get("doi"):
                    try:
                        r = self.resolve_doi(r["doi"])
                    except scholar.NotFound:
                        pass
                m = judge(r, "title")
                if tried or best:       # the report's own identifier is wrong or names another work
                    m["status"] = "check"
                    m["why"] = "; ".join(x for x in (*tried, best and f"its {best['by']} names another work: "
                                                     f"{best['title'][:80]!r}", m.get("why")) if x)
                return m
        if best:
            return best
        return {"status": "none", "why": "; ".join(tried) or "no work with this title was found"}

    def match(self, numbers: list[int] | None = None, add: bool = False, subject: str = "") -> int:
        """Find the record of every entry of the report's own reference list and write what
        was found beside it. With `add`: the sure ones, or the entries named, go in the bib
        (as `add` does it) and get their key."""
        import linker
        path = self.paths["report_references"]
        data = linker.load_list(path)
        entries = data["entries"]
        if not entries:
            self.out(f"!! {path.name} has no entries: run `word.py references` first")
            return 2
        unknown = set(numbers or []) - {e["n"] for e in entries}
        if unknown:
            self.out(f"!! no entry {', '.join(map(str, sorted(unknown)))} in {path.name}")
            return 2
        bib = self.bib_entries()
        left = 0
        for e in entries:
            if e.get("key") and e["key"] in bib:
                continue
            if numbers and e["n"] not in numbers:
                left += 1
                continue
            same = self.bib_match(bib, {"doi": rec.norm_doi(e.get("doi")), "arxiv": rec.norm_arxiv(e.get("arxiv") or "")
                                        if e.get("arxiv") else "", "title": e.get("title") or ""})
            if same:
                e["key"] = same
                self.out(f"  [{e['n']}] in the bib as {same}")
                continue
            if not (add and (e.get("found") or {}).get("id")):
                try:
                    e["found"] = self._match_entry(e)
                except scholar.ServiceError as x:
                    self.out(f"!! [{e['n']}] {x}")
                    left += 1
                    continue
            f = e["found"]
            text = str(e.get("text") or "")[:80]
            if add and f.get("id") and (f["status"] == "sure" or numbers):
                self.add([f["id"]], subject, "cited in the students' report")
                bib = self.bib_entries()
                r = {"doi": rec.norm_doi(f["id"]) if f["id"].startswith("10.") else "",
                     "arxiv": rec.norm_arxiv(f["id"]) if f["id"].lower().startswith("arxiv") else "",
                     "title": f["title"]}
                e["key"] = self.bib_match(bib, r)
                left += not e["key"]
                continue
            left += 1
            if f["status"] == "sure":
                self.out(f"  [{e['n']}] sure, by {f['by']}: {f['title'][:80]} ({f['year']}), {f['id']}")
            elif f["status"] == "check":
                self.out(f"? [{e['n']}] {text}\n      found {f['title'][:80]!r} ({f['year']}), {f['id']}; {f['why']}")
            else:
                self.out(f"! [{e['n']}] {text}\n      {f['why']}")
        linker.save_list(path, data)
        done = sum(1 for e in entries if e.get("key"))
        self.out(f"{done} of {len(entries)} entries have a bib key" + (
            "" if not left else f"; {left} without. Sure ones: `match --add`. After the students compared a '?' entry "
            "with its record: `match N --add`. For the others, add the source to the bib and write its key in "
            f"{path.name}"))
        return 1 if left else 0

    def import_bib(self, file: Path, subject: str) -> int:
        """Bring in another bib file. An entry whose work a registry holds is
        written again from its record (D25), keeping its key if it is free; an
        entry only OpenAlex knows (no DOI) keeps the student's own text, which is
        usually better than OpenAlex's; an entry that matches no record is left
        out and listed."""
        import bib
        import bibtexparser
        file = self.file_arg(file)
        theirs = bib.load(file)
        raw = {b.key: b.raw for b in bibtexparser.parse_file(str(file)).entries}
        problems = 0
        for key, e in theirs.items():
            entries = self.bib_entries()
            found, how = self._record_for(e)
            if isinstance(found, str):
                self.out(f"!! {key}: {found}; not imported")
                problems += 1
                continue
            r = found
            same = self.bib_match(entries, r)
            if same:
                self.out(f"   {key}: already in the bib as {same}")
                self.cat.upsert({**self.row_values(r, same), "status": "included",
                                 "subject": catmod.slug(subject) if subject else "",
                                 "checked": f"{TODAY} {r['source']}", "why": f"imported from {file.name}"})
                continue
            differs = [m for lv, m in rec.compare(e, r, plain=bib.tex) if lv == "FAIL"]
            if differs:
                self.out(f"!! {key}: the entry does not match the record it names ({'; '.join(differs)}); "
                         "not imported: check it by hand")
                problems += 1
                continue
            new_key = key if key not in entries and not self.cat.find(key=key) else \
                rec.make_key(r, set(entries) | {x["key"] for x in self.cat.rows})
            if r["source"] == "OpenAlex" and raw.get(key):
                text = re.sub(r"^(@\w+\s*\{)\s*[^,\s]+", lambda m: m.group(1) + new_key, raw[key].strip(), count=1)
                self.append_bib(text + "\n")
            else:
                self.append_bib(rec.bibtex(r, new_key))
            self.cat.upsert({**self.row_values(r, new_key), "status": "included",
                             "subject": catmod.slug(subject) if subject else "", "added": TODAY,
                             "checked": f"{TODAY} {r['source']}" + (f", by {how}" if how != "DOI" else ""),
                             "why": f"imported from {file.name}"})
            self.out(f" imported  {new_key}" + (f" (was {key})" if new_key != key else "")
                     + f": {r['title'][:70]} [{r['source']}]")
        self.cat.save()
        return 1 if problems else 0

    def import_pdfs(self, folder: Path, subject: str) -> int:
        folder = self.file_arg(folder)
        unknown = []
        for pdf in sorted(folder.rglob("*.pdf")):
            try:
                text = papers.pdf_text(pdf)
            except Exception as e:  # noqa: BLE001
                unknown.append(f"{pdf.name}: cannot read it ({e})")
                continue
            ids = papers.ids_in_text(text)
            first = rec.norm_title(papers.first_pages(text, 1))
            chosen = None
            for kind, value in ids:
                try:
                    r = self.resolve(("arXiv:" if kind == "arxiv" else "") + value)
                except (scholar.ServiceError, ValueError):
                    continue
                words = rec.norm_title(r["title"]).split()
                if words and sum(w in first for w in words) / len(words) >= 0.8:
                    chosen = r
                    break
            if not chosen:
                unknown.append(f"{pdf.name}: no DOI or arXiv ID on its first pages matches its title")
                continue
            ident = chosen["doi"] or f"arXiv:{chosen['arxiv']}"
            before = {r["key"] for r in self.cat.rows}
            self.add([ident], subject=subject, why=f"imported from {folder.name}/{pdf.name}", preprint=False)
            row = self.cat.find(doi=chosen.get("doi") or "", arxiv=chosen.get("arxiv") or "")
            if row is None:
                continue
            dest = self.paths["papers"] / (row["subject"] or "general") / f"{row['key']}.pdf"
            if not dest.exists():
                dest.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(pdf, dest)
            row["pdf"] = self.rel(dest)
            out = self.text_file(row["key"])
            out.parent.mkdir(parents=True, exist_ok=True)
            out.write_text(text, encoding="utf-8", newline="\n")
            row["text"] = self.rel(out)
            if row["key"] not in before:
                self.out(f"   copied {pdf.name} -> {self.rel(dest)}")
        self.cat.save()
        for u in unknown:
            self.out(f"!! {u}: add it with `lit.py add` (its DOI, arXiv ID, or OpenAlex ID from `lit.py search`), "
                     "then save the PDF as sources/papers/<subject>/<key>.pdf")
        return 1 if unknown else 0

    def budget(self) -> int:
        try:
            self.client.openalex("works/W2741809807", {"select": "id"}, cache=False)   # one work: free
        except scholar.ServiceError as e:
            self.out(f"OpenAlex did not answer: {e}")
            return 2
        self.out(self.client.budget_line())
        if self.client.api_key:
            self.out("key: OPENALEX_API_KEY is set")
        else:
            self.out("key: none. " + scholar.KEY_HELP)
        return 0


# --------------------------------------------------------------------------
def workspace_paths(start: Path | None = None) -> tuple[Path, dict]:
    """The workspace's root and its paths (thesis.yaml may move any of them)."""
    import workspace
    root = workspace.find_root(start)
    cfg = workspace._read_yaml(root / workspace.WORKSPACE_FILE)
    paths = {k: (root / v).resolve() for k, v in {**workspace.DEFAULT_PATHS, **(cfg.get("paths") or {})}.items()}
    return root, paths


def main(argv: list[str] | None = None) -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--workspace", type=Path, help="the workspace folder (default: this folder or one above)")
    ap.add_argument("--offline", action="store_true", help="use only cached answers")
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("search")
    s.add_argument("words")
    s.add_argument("--years")
    s.add_argument("--type", dest="kind", help="article, preprint, book-chapter, dataset, review, ...")
    s.add_argument("--oa", action="store_true", help="only works with an open copy")
    s.add_argument("-n", type=int, default=25)
    s.add_argument("--sort", choices=list(SORTS))
    s.add_argument("--in", dest="where", choices=["titles", "abstracts", "all"],
                   help="where the words are looked for: titles; titles and abstracts; or titles, abstracts and "
                        "full texts (default: all, or abstracts with --sort cited or recent)")
    s.add_argument("--abstracts", action="store_true")
    s = sub.add_parser("add")
    s.add_argument("ids", nargs="+")
    s.add_argument("--subject", default="")
    s.add_argument("--why", default="")
    s.add_argument("--candidate", action="store_true", help="record it as a candidate: no bib entry yet")
    s.add_argument("--preprint", action="store_true", help="keep the preprint even if it is published")
    s = sub.add_parser("exclude")
    s.add_argument("ids", nargs="+")
    s.add_argument("--why", required=True)
    s = sub.add_parser("fetch")
    s.add_argument("keys", nargs="*")
    s = sub.add_parser("text")
    s.add_argument("keys", nargs="*")
    s.add_argument("--force", action="store_true")
    s = sub.add_parser("list")
    s.add_argument("--status", choices=catmod.STATUSES)
    s = sub.add_parser("note")
    s.add_argument("keys", nargs="+")
    s = sub.add_parser("read", help="one page of a source's text, or where a phrase occurs")
    s.add_argument("key")
    s.add_argument("--page", type=int)
    s.add_argument("--find")
    sub.add_parser("check-notes")
    s = sub.add_parser("verify")
    s.add_argument("keys", nargs="*")
    s = sub.add_parser("claims")
    s.add_argument("draft", type=Path)
    s.add_argument("--verbose", action="store_true", help="also list where each number was found")
    s = sub.add_parser("coverage")
    s.add_argument("-n", type=int, default=15)
    s = sub.add_parser("import-bib")
    s.add_argument("file", type=Path)
    s.add_argument("--subject", default="")
    s = sub.add_parser("import-pdfs")
    s.add_argument("folder", type=Path)
    s.add_argument("--subject", default="")
    s = sub.add_parser("match", help="the records of the references the report already lists")
    s.add_argument("numbers", nargs="*", type=int, metavar="N")
    s.add_argument("--add", action="store_true", help="put the sure ones (or entries N) in the bib")
    s.add_argument("--subject", default="")
    sub.add_parser("budget")
    a = ap.parse_args(argv)
    try:
        root, paths = workspace_paths(a.workspace)
    except Exception as e:  # noqa: BLE001
        print(f"!! {e}")
        return 2
    client = scholar.Client(paths["cache"] / "scholar", offline=a.offline)
    lit = Lit(root, paths, client)
    try:
        if a.cmd == "search":
            return lit.search(a.words, a.years, a.kind, a.oa, a.n, a.sort, a.abstracts, a.where)
        if a.cmd == "add":
            return lit.add(a.ids, a.subject, a.why, a.candidate, a.preprint)
        if a.cmd == "exclude":
            return lit.exclude(a.ids, a.why)
        if a.cmd == "fetch":
            return lit.fetch(a.keys or None)
        if a.cmd == "text":
            return lit.text(a.keys or None, a.force)
        if a.cmd == "list":
            return lit.list_sources(a.status)
        if a.cmd == "note":
            return lit.notes(a.keys)
        if a.cmd == "read":
            return lit.read(a.key, a.page, a.find)
        if a.cmd == "check-notes":
            return lit.check_notes()
        if a.cmd == "verify":
            return lit.verify(a.keys or None)
        if a.cmd == "claims":
            return lit.claims(a.draft, a.verbose)
        if a.cmd == "coverage":
            return lit.coverage(a.n)
        if a.cmd == "import-bib":
            return lit.import_bib(a.file, a.subject)
        if a.cmd == "import-pdfs":
            return lit.import_pdfs(a.folder, a.subject)
        if a.cmd == "match":
            return lit.match(a.numbers or None, a.add, a.subject)
        if a.cmd == "budget":
            return lit.budget()
    except scholar.BudgetExhausted as e:
        print(f"!! {e}")
        return 2
    except (scholar.ServiceError, ValueError, FileNotFoundError) as e:
        print(f"!! {e}")
        return 2
    return 2


if __name__ == "__main__":
    sys.exit(main())
