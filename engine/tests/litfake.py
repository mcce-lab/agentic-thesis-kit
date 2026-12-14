"""A fake network for the literature tests: recorded answers, no Internet.

The fixtures in fixtures/lit/ are real answers from Crossref, DataCite, doi.org,
OpenAlex, arXiv and Europe PMC (public metadata), trimmed: no abstracts and no
reference lists.
"""
from __future__ import annotations

import io
import json
import re
import sys
import urllib.error
from email.message import Message
from pathlib import Path

ENGINE = Path(__file__).resolve().parents[1]
if str(ENGINE) not in sys.path:
    sys.path.insert(0, str(ENGINE))

FIX = Path(__file__).resolve().parent / "fixtures" / "lit"

RA = {"10.14722/ndss.2018.23204": "Crossref", "10.1109/mprv.2018.03367731": "Crossref",
      "10.3390/s23135941": "Crossref", "10.1007/978-0-387-84858-7": "Crossref",
      "10.1007/978-3-319-24574-4_28": "Crossref", "10.5281/zenodo.4743746": "DataCite",
      "10.3390/s22020432": "Crossref", "10.1109/icdcs.2019.00080": "Crossref",
      "10.9999/medra.1": "mEDRA"}


def fixture(name: str) -> bytes:
    return (FIX / name).read_bytes()


def crossref_file(doi: str) -> str:
    return "crossref_" + re.sub(r"[./]", "_", doi) + ".json"


class Answer:
    def __init__(self, body: bytes, status: int = 200, headers: dict | None = None, url: str = ""):
        self._body, self.status, self.url = body, status, url
        self.headers = Message()
        for k, v in (headers or {}).items():
            self.headers[k] = v

    def read(self, n: int = -1):
        return self._body if n is None or n < 0 else self._body[:n]

    def geturl(self):
        return self.url

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


def http_error(url: str, code: int, headers: dict | None = None, body: bytes = b""):
    h = Message()
    for k, v in (headers or {}).items():
        h[k] = v
    return urllib.error.HTTPError(url, code, "error", h, io.BytesIO(body or b""))


class FakeNet:
    """Routes a request URL to a recorded answer. `extra` maps a regex to
    (status, body bytes, headers) for a test's own answers, or (status, body
    bytes, headers, final URL) for a page reached by a redirect."""

    def __init__(self, extra: dict | None = None, budget: str = "0.0950"):
        self.calls: list[str] = []
        self.extra = extra or {}
        self.budget = budget

    def __call__(self, req, timeout=None):
        url = req.full_url
        self.calls.append(url)
        for pat, ans in self.extra.items():
            if re.search(pat, url):
                status, body, headers = ans[:3]
                if status >= 400:
                    raise http_error(url, status, headers, body)
                return Answer(body, status, headers, url=ans[3] if len(ans) > 3 else url)
        oa = {"X-RateLimit-Remaining-USD": self.budget, "X-RateLimit-Cost-USD": "0"}
        m = re.match(r"https://doi\.org/ra/(.+)$", url)
        if m:
            doi = m.group(1).lower()
            ra = RA.get(doi)
            body = [{"DOI": doi, "RA": ra}] if ra else [{"DOI": doi, "status": "DOI does not exist"}]
            return Answer(json.dumps(body).encode())
        m = re.match(r"https://api\.crossref\.org/works/(.+)$", url)
        if m:
            f = FIX / crossref_file(m.group(1).lower())
            if not f.exists():
                raise http_error(url, 404)
            return Answer(f.read_bytes())
        if url.startswith("https://api.datacite.org/dois/10.5281/zenodo.4743746"):
            return Answer(fixture("datacite_iot23.json"))
        if url.startswith("https://doi.org/10.9999/medra.1"):
            csl = json.loads(fixture("csl_ndss_kitsune.json"))
            csl["DOI"] = "10.9999/medra.1"
            return Answer(json.dumps(csl).encode())
        if url.startswith("https://api.openalex.org/works/doi:10.14722/ndss.2018.23204"):
            return Answer(fixture("oa_work_kitsune.json"), headers=oa)
        if url.startswith("https://api.openalex.org/works/doi:10.3390/s23135941"):
            return Answer(fixture("oa_work_ciciot.json"), headers=oa)
        if url.startswith("https://api.openalex.org/works?") and "title.search" in url:
            if "mirai" in url.lower():
                return Answer(fixture("oa_title_mirai.json"), headers={**oa, "X-RateLimit-Cost-USD": "0.001"})
            return Answer(json.dumps({"meta": {"count": 0}, "results": []}).encode(), headers=oa)
        if url.startswith("https://api.openalex.org/"):
            raise http_error(url, 404, oa)
        if url.startswith("https://export.arxiv.org/api/query"):
            if "1805.03409" in url or "1802.09089" in url:
                return Answer(fixture("arxiv_kitsune_nbaiot.xml"))
            if "1706.03762" in url:
                return Answer(fixture("arxiv_attention.xml"))
            return Answer(b'<feed xmlns="http://www.w3.org/2005/Atom"></feed>')
        if "europepmc" in url and "search" in url:
            return Answer(fixture("epmc_search_ciciot.json"))
        raise http_error(url, 404)


def tiny_pdf(path: Path, pages: list[str]) -> bool:
    """Write a small PDF with one text block per page. False if PyMuPDF is missing."""
    try:
        import pymupdf
    except ImportError:
        return False
    doc = pymupdf.open()
    for text in pages:
        page = doc.new_page()
        page.insert_text((72, 72), text, fontsize=11)
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    doc.close()
    return True
