"""Ask scholarly services for records: OpenAlex, Crossref, DataCite, doi.org, arXiv, Europe PMC.

The literature commands (`lit.py`) get every record through a `Client`:

    client = scholar.Client(cache_dir=proj.paths["cache"] / "scholar")
    work = client.openalex_work("doi:10.3390/s23135941")      # one work: free
    hits = client.openalex_search("iot intrusion detection")   # a search: $0.001
    msg = client.crossref_work("10.3390/s23135941")            # the registered record

Rules it keeps (docs/decisions.md, D23):

- No personal data leaves the machine: a generic User-Agent, no email address.
- Every answer is cached in the workspace (`.cache/scholar/`), so asking again
  costs nothing. `refresh=True` asks again (the audit does, for retractions).
- OpenAlex gives each network address a small free daily budget (in US
  dollars). A search or a title filter costs $0.001, a list of up to 200 works
  by other filters $0.0001, and one work by its ID or DOI nothing. The client
  reads the budget from each answer.
  A student may get a free key at https://openalex.org/settings/api and put it
  in the environment variable OPENALEX_API_KEY; it is never written to a file.
- Each service is called at its own polite pace (arXiv: one call per 3 seconds),
  and busy answers (HTTP 429, 5xx) are retried with a pause.
- Downloads keep only PDFs: a web page instead of a PDF, a refusal (HTTP 401 or
  403) or a file over 60 MB is reported, never worked around.
- `page(url)` opens a cited link as a reader would, for the reference check
  (refcheck.py, D60). A refusal or a robot check (a "verify you are human"
  page) is reported as such, never worked around: a person opens it.
"""
from __future__ import annotations

import hashlib
import html
import json
import os
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

HOME = "https://github.com/mcce-lab/agentic-thesis-kit"
OPENALEX = "https://api.openalex.org"
CROSSREF = "https://api.crossref.org"
DATACITE = "https://api.datacite.org"
DOI_ORG = "https://doi.org"
ARXIV_API = "https://export.arxiv.org/api/query"
EUROPEPMC = "https://www.ebi.ac.uk/europepmc/webservices/rest"
CSL_JSON = "application/vnd.citationstyles.csl+json"
TIMEOUT = 40
MAX_DOWNLOAD = 60 * 1024 * 1024
FREE_BUDGET_USD = 0.10            # OpenAlex, per network address and day, without a key
SEARCH_COST_USD = 0.001
# Seconds between two calls to the same service.
PACE = {"openalex": 0.15, "crossref": 0.1, "datacite": 0.2, "doi": 0.2, "arxiv": 3.1,
        "europepmc": 0.2, "download": 1.0, "web": 0.5, "github": 1.0}
RETRY_STATUS = {429, 500, 502, 503, 504}
REFUSED_STATUS = {401, 403, 429, 503}     # a page that refuses an automated reader: a person opens it
PAGE_MAX = 20 * 1024 * 1024               # the most of one page or PDF read for the reference check
PAGE_TEXT_MAX = 400_000                   # the most of a page's text kept in the cache
# A licence link on a landing page (arXiv's and open-access publishers' pages carry one).
LICENCE_LINK = re.compile(r'href=["\'](https?://(?:creativecommons\.org/(?:licenses|publicdomain)/[^"\']+|'
                          r'arxiv\.org/licenses/[^"\']+))', re.I)
# Words of a robot check ("are you human?") page; such a page is reported, never answered by the kit.
ROBOT_WORDS = re.compile(r"just a moment\.\.\.|cf-chl|challenge-platform|captcha|are you a robot|"
                         r"verify (?:that )?you are (?:a )?human|verifying (?:that )?you are (?:a )?human|"
                         r"verifying your browser|checking (?:if the site connection is secure|your browser)|"
                         r"unusual traffic|access denied", re.I)
OPENALEX_SELECT = ("id,doi,title,display_name,publication_year,publication_date,type,type_crossref,"
                   "cited_by_count,is_retracted,open_access,best_oa_location,primary_location,"
                   "locations,authorships,biblio,ids,referenced_works_count")
# Where a search looks, besides "all" (titles, abstracts and full texts): an OpenAlex .search filter.
SEARCH_FIELDS = {"abstracts": "title_and_abstract.search", "titles": "title.search"}


class ServiceError(Exception):
    """A service did not give an answer the kit can use."""


class NotFound(ServiceError):
    """The service has no record for this identifier."""


class Blocked(ServiceError):
    """The server refused a download (HTTP 401 or 403), or sent a web page
    instead of a PDF. The student downloads it in a browser."""


class BudgetExhausted(ServiceError):
    """OpenAlex's free budget for today is spent."""


def kit_version() -> str:
    try:
        manifest = Path(__file__).resolve().parent.parent / ".claude-plugin" / "plugin.json"
        return json.loads(manifest.read_text(encoding="utf-8")).get("version", "0")
    except (OSError, ValueError):
        return "0"


USER_AGENT = f"agentic-thesis-kit/{kit_version()} (+{HOME})"


class Client:
    def __init__(self, cache_dir: Path | None = None, *, refresh: bool = False, offline: bool = False,
                 urlopen=None, sleep=time.sleep, clock=time.monotonic):
        self.cache_dir = Path(cache_dir) if cache_dir else None
        self.refresh = refresh
        self.offline = offline
        self.api_key = os.environ.get("OPENALEX_API_KEY", "").strip()
        self._urlopen = urlopen or urllib.request.urlopen
        self._sleep = sleep
        self._clock = clock
        self._last_call: dict[str, float] = {}
        self.openalex_left: float | None = None    # US dollars left today, from the last answer
        self.openalex_spent = 0.0                  # spent by this client
        self.calls = 0                             # network calls (not cache hits)

    # ------------------------------------------------------------------ plumbing
    def _pace(self, service: str) -> None:
        gap = PACE.get(service, 0.2)
        last = self._last_call.get(service)
        if last is not None:
            wait = gap - (self._clock() - last)
            if wait > 0:
                self._sleep(wait)
        self._last_call[service] = self._clock()

    def _cache_file(self, service: str, url: str, accept: str) -> Path | None:
        if not self.cache_dir:
            return None
        h = hashlib.sha256(f"{accept} {url}".encode("utf-8")).hexdigest()[:32]
        return self.cache_dir / service / f"{h}.json"

    def _open(self, url: str, accept: str, service: str):
        """One HTTP GET with retries. Returns (status, headers, body bytes)."""
        if self.offline:
            raise ServiceError(f"offline, and {service} has no cached answer for this request")
        real = url
        if service == "openalex" and self.api_key:
            real += ("&" if "?" in url else "?") + "api_key=" + urllib.parse.quote(self.api_key)
        req = urllib.request.Request(real, headers={"User-Agent": USER_AGENT, "Accept": accept})
        for attempt in range(5):
            self._pace(service)
            self.calls += 1
            try:
                with self._urlopen(req, timeout=TIMEOUT) as r:
                    body = r.read()
                    self._note_budget(service, r.headers)
                    return r.status, r.headers, body
            except urllib.error.HTTPError as e:
                e.close()
                self._note_budget(service, e.headers)
                if e.code == 404:
                    raise NotFound(f"{service}: no record ({url})") from None
                if service == "openalex" and e.code == 429 and self.openalex_left is not None \
                        and self.openalex_left <= 0:
                    raise BudgetExhausted(budget_help()) from None
                if e.code in (401, 403):
                    raise Blocked(f"{service}: the server refused the request (HTTP {e.code})") from None
                if e.code in RETRY_STATUS and attempt < 4:
                    self._sleep(retry_after(e.headers, attempt))
                    continue
                raise ServiceError(f"{service}: HTTP {e.code} for {url}") from None
            except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
                if attempt < 4:
                    self._sleep(min(2 ** attempt, 20))
                    continue
                raise ServiceError(f"{service}: cannot connect ({getattr(e, 'reason', e)})") from None
        raise ServiceError(f"{service}: no answer after 5 tries ({url})")

    def _note_budget(self, service: str, headers) -> None:
        if service != "openalex" or headers is None:
            return
        left, cost = headers.get("X-RateLimit-Remaining-USD"), headers.get("X-RateLimit-Cost-USD")
        try:
            if left is not None:
                self.openalex_left = float(left)
            if cost is not None:
                self.openalex_spent += float(cost)
        except ValueError:
            pass

    def get(self, url: str, service: str, accept: str = "application/json", cache: bool = True):
        """GET a JSON answer (or text, for XML), cached in the workspace. With
        cache=False the service is asked again (a record checked afresh), and its
        answer replaces the cached one, so that an offline run can use it."""
        cf = self._cache_file(service, url, accept)
        if cf and cf.exists() and ((cache and not self.refresh) or self.offline):
            return json.loads(cf.read_text(encoding="utf-8"))["body"]
        _, _, raw = self._open(url, accept, service)
        text = raw.decode("utf-8", errors="replace")
        body = json.loads(text) if "json" in accept else text
        if service == "arxiv" and "atom" in accept and "<entry" not in text:
            cf = None    # arXiv's API sometimes answers an empty feed when busy: ask again next time
        if cf:
            cf.parent.mkdir(parents=True, exist_ok=True)
            stamp = datetime.now(timezone.utc).isoformat(timespec="seconds")
            cf.write_text(json.dumps({"url": url, "fetched": stamp, "body": body}, ensure_ascii=False),
                          encoding="utf-8")
        return body

    def budget_line(self) -> str:
        if self.openalex_left is None:
            return "OpenAlex budget: not known yet (no OpenAlex call made)"
        n = int(self.openalex_left / SEARCH_COST_USD)
        whose = "your key's" if self.api_key else "today's free"
        return (f"OpenAlex: ${self.openalex_left:.4f} of {whose} budget left (about {n} searches); "
                f"this run spent ${self.openalex_spent:.4f}")

    # ------------------------------------------------------------------ DOI records
    def registration_agency(self, doi: str) -> str | None:
        """'Crossref', 'DataCite', another agency's name, or None if the DOI is unknown."""
        ans = self.get(f"{DOI_ORG}/ra/{urllib.parse.quote(doi)}", "doi")
        if isinstance(ans, list) and ans:
            ra = ans[0].get("RA")
            return None if not ra or ra.lower().startswith("doi does not exist") else ra
        return None

    def crossref_work(self, doi: str) -> dict:
        return self.get(f"{CROSSREF}/works/{urllib.parse.quote(doi)}", "crossref")["message"]

    def datacite_doi(self, doi: str) -> dict:
        return self.get(f"{DATACITE}/dois/{urllib.parse.quote(doi)}", "datacite")["data"]["attributes"]

    def csl(self, doi: str) -> dict:
        return self.get(f"{DOI_ORG}/{urllib.parse.quote(doi)}", "doi", accept=CSL_JSON)

    # ------------------------------------------------------------------ OpenAlex
    def openalex(self, path: str, params: dict | None = None, cache: bool = True):
        q = urllib.parse.urlencode(params or {}, safe=",:|\"")
        return self.get(f"{OPENALEX}/{path}" + (f"?{q}" if q else ""), "openalex", cache=cache)

    def openalex_work(self, ident: str, select: str = OPENALEX_SELECT + ",referenced_works",
                      cache: bool = True) -> dict:
        """One work by OpenAlex ID (W123...) or 'doi:10....': free."""
        return self.openalex(f"works/{urllib.parse.quote(ident, safe=':/')}", {"select": select}, cache=cache)

    def openalex_search(self, query: str, filters: dict | None = None, per_page: int = 25,
                        sort: str | None = None, abstracts: bool = False, where: str = "all") -> dict:
        """A search, $0.001: over titles, abstracts and full texts (where="all"), titles and
        abstracts only ("abstracts") or titles only ("titles")."""
        params = {"search": query} if where == "all" else {}
        params.update({"per-page": per_page,
                       "select": OPENALEX_SELECT + (",abstract_inverted_index" if abstracts else "")})
        if where != "all":  # a .search filter: a comma would end the filter's value
            filters = {SEARCH_FIELDS[where]: " ".join(query.replace(",", " ").split()), **(filters or {})}
        if filters:
            params["filter"] = ",".join(f"{k}:{v}" for k, v in filters.items())
        if sort:
            params["sort"] = sort
        return self.openalex("works", params)

    def openalex_list(self, filters: dict, per_page: int = 50, sort: str | None = None,
                      select: str = OPENALEX_SELECT) -> list[dict]:
        """Works that match filters: $0.0001, or $0.001 with a .search filter."""
        params = {"filter": ",".join(f"{k}:{v}" for k, v in filters.items()), "per-page": per_page,
                  "select": select}
        if sort:
            params["sort"] = sort
        return self.openalex("works", params).get("results", [])

    def openalex_many(self, ids: list[str], select: str = OPENALEX_SELECT) -> list[dict]:
        """Many works by OpenAlex ID, 50 per call."""
        out = []
        for i in range(0, len(ids), 50):
            chunk = [x.rsplit("/", 1)[-1] for x in ids[i:i + 50]]
            out += self.openalex_list({"openalex_id": "|".join(chunk)}, per_page=50, select=select)
        return out

    def doi_handle(self, doi: str) -> str:
        """Where a DOI resolves to, from doi.org's handle record (no publisher page is
        opened). Raises NotFound for a DOI that is not registered."""
        ans = self.get(f"{DOI_ORG}/api/handles/{urllib.parse.quote(doi, safe='/')}", "doi")
        if not isinstance(ans, dict) or ans.get("responseCode") != 1:
            raise NotFound(f"doi.org does not know the DOI {doi}")
        for v in ans.get("values") or []:
            if v.get("type") == "URL":
                return str((v.get("data") or {}).get("value") or "")
        return ""

    # ------------------------------------------------------------------ cited pages
    def page(self, url: str, service: str = "web") -> dict:
        """Open a cited web page or PDF as a reader would. Never raises for an HTTP
        status: returns {url, status, final_url, content_type, robot, title, text,
        pages, error}. `robot` is True for a refusal that is a robot check; such a
        page is never answered or worked around (a person opens it in a browser).
        `text` is the page's text (a PDF's pages joined by form feeds, `pages` their
        number); `licence` a licence link on the page (Creative Commons, arXiv).
        Cached in the workspace: a page that opened, and one that is gone (404,
        410); a refusal, a robot check or no answer is asked again next time."""
        cf = self._cache_file(service + "-page", url, "page")
        if cf and cf.exists() and not self.refresh:
            return json.loads(cf.read_text(encoding="utf-8"))
        out = {"url": url, "status": 0, "final_url": url, "content_type": "", "robot": False, "title": "",
               "licence": "", "text": "", "pages": 0, "error": ""}
        if self.offline:
            out["error"] = "offline, and no cached answer for this page"
            return out
        req = urllib.request.Request(url, headers={
            "User-Agent": USER_AGENT,
            "Accept": "text/html,application/xhtml+xml,application/pdf;q=0.9,*/*;q=0.8"})
        self._pace(service)
        self.calls += 1
        headers = None
        try:
            with self._urlopen(req, timeout=TIMEOUT) as r:
                out["status"] = getattr(r, "status", 200)
                out["final_url"] = r.geturl() if hasattr(r, "geturl") else url
                headers = r.headers
                body = r.read(PAGE_MAX + 1)
        except urllib.error.HTTPError as e:
            out["status"] = e.code
            out["final_url"] = e.geturl() or url
            headers = e.headers
            try:
                body = e.read(200_000) or b""
            except Exception:  # noqa: BLE001 - an error page without a body
                body = b""
            e.close()
        except (urllib.error.URLError, TimeoutError, ConnectionError, ValueError) as e:
            out["error"] = f"cannot connect ({getattr(e, 'reason', e)})"
            return out
        out["content_type"] = ((headers.get("Content-Type") if headers is not None else "") or "").split(";")[0]
        if len(body) > PAGE_MAX:
            out["error"] = f"over {PAGE_MAX // 2**20} MB: only its start was read"
            body = body[:PAGE_MAX]
        if body.lstrip()[:5] == b"%PDF-" or "pdf" in out["content_type"]:
            out["text"], out["pages"] = pdf_bytes_text(body)
            out["title"] = " ".join(out["text"].split())[:160]
        else:
            src = decode_html(body, headers)
            out["title"] = html_title(src)
            m = LICENCE_LINK.search(src)
            out["licence"] = html.unescape(m.group(1)) if m else ""
            out["text"] = html_to_text(src)[:PAGE_TEXT_MAX]
            out["pages"] = 1 if out["text"].strip() else 0
            cf_mitigated = (headers.get("cf-mitigated") if headers is not None else "") or ""
            refused = out["status"] in REFUSED_STATUS
            out["robot"] = cf_mitigated.lower() == "challenge" or bool(ROBOT_WORDS.search(out["title"])) or (
                (refused or len(out["text"]) < 3000) and bool(ROBOT_WORDS.search(src[:20000])))
        if cf and (200 <= out["status"] < 400 or out["status"] in (404, 410)) and not out["robot"]:
            cf.parent.mkdir(parents=True, exist_ok=True)
            cf.write_text(json.dumps(out, ensure_ascii=False), encoding="utf-8")
        return out

    # ------------------------------------------------------------------ arXiv, Europe PMC
    def arxiv_atom(self, ids: list[str]) -> str:
        q = urllib.parse.urlencode({"id_list": ",".join(ids), "max_results": len(ids)})
        return self.get(f"{ARXIV_API}?{q}", "arxiv", accept="application/atom+xml")

    def europepmc_search(self, query: str) -> dict | None:
        """The first Europe PMC result for a query such as 'DOI:"10..."' or 'PMCID:PMC123'."""
        q = urllib.parse.urlencode({"query": query, "format": "json", "resultType": "lite"})
        res = self.get(f"{EUROPEPMC}/search?{q}", "europepmc").get("resultList", {}).get("result", [])
        return res[0] if res else None

    def europepmc_by_doi(self, doi: str) -> dict | None:
        return self.europepmc_search(f'DOI:"{doi}"')

    def europepmc_fulltext(self, pmcid: str) -> str:
        return self.get(f"{EUROPEPMC}/{urllib.parse.quote(pmcid)}/fullTextXML", "europepmc",
                        accept="application/xml")

    # ------------------------------------------------------------------ downloads
    def download_pdf(self, url: str, dest: Path) -> Path:
        """Save the PDF at url to dest. Raises Blocked if the server refuses or
        sends something else than a PDF."""
        dest = Path(dest)
        dest.parent.mkdir(parents=True, exist_ok=True)
        part = dest.with_suffix(dest.suffix + ".part")
        status, headers, body = self._open(url, "application/pdf,*/*;q=0.5", "download")
        if len(body) > MAX_DOWNLOAD:
            raise Blocked(f"the file is over {MAX_DOWNLOAD // 2**20} MB: download it by hand if it is right")
        if not body.lstrip()[:5] == b"%PDF-":
            kind = (headers.get("Content-Type") or "unknown type").split(";")[0]
            raise Blocked(f"the server sent {kind}, not a PDF (often a sign-in or robot check page)")
        part.write_bytes(body)
        part.replace(dest)
        return dest


def decode_html(body: bytes, headers=None) -> str:
    m = re.search(r"charset=([\w-]+)", (headers.get("Content-Type") or "") if headers is not None else "", re.I)
    try:
        return body.decode(m.group(1) if m else "utf-8", errors="replace")
    except LookupError:
        return body.decode("utf-8", errors="replace")


def html_title(src: str) -> str:
    """A page's title: its citation_title or og:title tag, else its <title>."""
    for name in ("citation_title", "og:title", "dc.title"):
        m = re.search(rf'<meta[^>]+(?:name|property)=["\']{re.escape(name)}["\'][^>]*content=["\']([^"\']+)',
                      src, re.I) or re.search(rf'<meta[^>]+content=["\']([^"\']+)["\'][^>]*(?:name|property)='
                                              rf'["\']{re.escape(name)}["\']', src, re.I)
        if m:
            return " ".join(html.unescape(m.group(1)).split())
    m = re.search(r"<title[^>]*>(.*?)</title>", src, re.I | re.S)
    return " ".join(html.unescape(re.sub(r"<[^>]+>", " ", m.group(1))).split()) if m else ""


def html_to_text(src: str) -> str:
    """The readable text of a page: no scripts, styles or tags."""
    src = re.sub(r"(?is)<(script|style|noscript|svg|head)\b.*?</\1>", " ", src)
    src = re.sub(r"(?i)<br\s*/?>|</(p|div|li|tr|h[1-6]|section|article|table)>", "\n", src)
    text = html.unescape(re.sub(r"<[^>]+>", " ", src))
    return "\n".join(" ".join(line.split()) for line in text.splitlines() if line.strip())


def pdf_bytes_text(body: bytes) -> tuple[str, int]:
    """The text of a PDF given as bytes, its pages joined by form feeds, and the
    number of pages. ('', 0) if PyMuPDF is missing or the PDF cannot be read."""
    try:
        import pymupdf
    except ImportError:
        return "", 0
    try:
        with pymupdf.open(stream=body, filetype="pdf") as d:
            pages = [pg.get_text() for pg in d]
    except Exception:  # noqa: BLE001 - a broken PDF is just no text
        return "", 0
    return "\f".join(" ".join(p.split()) for p in pages), len(pages)


def retry_after(headers, attempt: int) -> float:
    try:
        return min(float(headers.get("Retry-After")), 60.0)
    except (TypeError, ValueError):
        return min(2.0 ** (attempt + 1), 30.0)


KEY_HELP = ("For a larger daily budget, the student can get a free key at https://openalex.org/settings/api "
            "and set it in the environment variable OPENALEX_API_KEY (never in a workspace file).")


def budget_help() -> str:
    return "OpenAlex's free budget for today is used up on this network. It renews every day. " + KEY_HELP
