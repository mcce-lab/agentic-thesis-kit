"""Turn scholarly records into one shape, write BibTeX entries, and compare a
bib entry with its registered record.

A record is a plain dict:

    kind      journal | conference | chapter | book | preprint | dataset | report | thesis | other
    title, authors [{family, given} or {literal}], year, month
    venue     the journal, the proceedings, the book a chapter is in, or the repository
    series, publisher, place, volume, issue, pages, version, institution, isbn
    doi, arxiv, openalex, pmcid, url
    source    where the record came from: "Crossref", "DataCite", "doi.org", "arXiv", "OpenAlex"
    is_retracted, oa_pdf, oa_url, oa_license, cited_by, published_doi (for a preprint)

Bib entries are written from the registered record, never typed (D25). The
fields match what bib.py formats.
"""
from __future__ import annotations

import difflib
import html
import re
import unicodedata
import xml.etree.ElementTree as ET

KINDS = ("journal", "conference", "chapter", "book", "preprint", "dataset", "report", "thesis", "other")
DOI_RE = re.compile(r"\b(10\.\d{4,9}/[^\s\"'<>{}|\\^`]+)", re.I)
ARXIV_NEW = re.compile(r"(?<![\d.])(\d{4}\.\d{4,5})(v\d+)?(?![\d])")
ARXIV_OLD = re.compile(r"\b([a-z\-]+(?:\.[A-Z]{2})?/\d{7})(v\d+)?\b")
OPENALEX_RE = re.compile(r"\b(W\d{4,12})\b")
PMCID_RE = re.compile(r"\b(PMC\d{4,9})\b", re.I)
SERIES_RE = re.compile(r"^(Lecture Notes|Communications in|Advances in Intelligent|Studies in|Springer Series|"
                       r"Smart Innovation|Learning and Analytics|Springer Proceedings|IFIP Advances|"
                       r"Intelligent Systems Reference)", re.I)
CONFERENCE_HINT = re.compile(r"(Conference|Symposium|Workshop|Congress|Proceedings|Colloquium|Summit|"
                             r"\b[A-Z][A-Za-z]{1,9}[ -]?['’]?\d{2,4}\b)")
STOP_WORDS = {"a", "an", "the", "on", "of", "for", "in", "to", "and", "towards", "toward", "with", "from", "via",
              "is", "are", "at", "by", "using"}
MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"]
ATOM = {"a": "http://www.w3.org/2005/Atom", "arxiv": "http://arxiv.org/schemas/atom"}

CROSSREF_KIND = {"journal-article": "journal", "proceedings-article": "conference", "book-chapter": "chapter",
                 "book-section": "chapter", "book-part": "chapter", "reference-entry": "chapter",
                 "book": "book", "monograph": "book", "edited-book": "book", "reference-book": "book",
                 "posted-content": "preprint", "dataset": "dataset", "report": "report", "report-component": "report",
                 "dissertation": "thesis", "standard": "report"}
CSL_KIND = {"article-journal": "journal", "paper-conference": "conference", "chapter": "chapter", "book": "book",
            "article": "preprint", "dataset": "dataset", "report": "report", "thesis": "thesis",
            **CROSSREF_KIND}
DATACITE_KIND = {"Dataset": "dataset", "Software": "other", "Text": "other", "Preprint": "preprint",
                 "JournalArticle": "journal", "ConferencePaper": "conference", "Book": "book",
                 "BookChapter": "chapter", "Report": "report", "Dissertation": "thesis"}
OPENALEX_KIND = {"article": "journal", "preprint": "preprint", "book": "book", "book-chapter": "chapter",
                 "conference-paper": "conference",
                 "dataset": "dataset", "report": "report", "dissertation": "thesis", "review": "journal",
                 "standard": "report"}


# --------------------------------------------------------------------------
# Identifiers
# --------------------------------------------------------------------------
def norm_doi(s: str | None) -> str:
    """'https://doi.org/10.1/ABC' -> '10.1/abc'. DOIs are case-insensitive, and
    Crossref and doi.org give them in lower case."""
    if not s:
        return ""
    s = re.sub(r"^(https?://(dx\.)?doi\.org/|doi:\s*)", "", s.strip(), flags=re.I)
    return s.rstrip(".,;)").lower()


def norm_arxiv(s: str | None) -> str:
    """'arXiv:1802.09089v2' or an arxiv.org URL -> '1802.09089' (no version)."""
    if not s:
        return ""
    s = re.sub(r"^(https?://(export\.)?arxiv\.org/(abs|pdf)/|arxiv:)", "", s.strip(), flags=re.I)
    s = re.sub(r"\.pdf$", "", s)
    return re.sub(r"v\d+$", "", s)


def norm_pmcid(s: str | None) -> str | None:
    """OpenAlex writes a PMCID as a URL ending in its number: -> 'PMC10346235'."""
    tail = (s or "").rstrip("/").rsplit("/", 1)[-1].upper()
    if not tail:
        return None
    return tail if tail.startswith("PMC") else f"PMC{tail}"


def parse_identifier(s: str) -> tuple[str, str]:
    """('doi'|'arxiv'|'openalex'|'pmcid'|'unknown', value) for a DOI, an arXiv
    ID, an OpenAlex work ID, a PMCID or a URL holding one of them."""
    s = s.strip()
    m = re.search(r"10\.48550/arxiv\.(\S+)", s, re.I)
    if m:
        return "arxiv", norm_arxiv(m.group(1))
    m = DOI_RE.search(s)
    if m:
        return "doi", norm_doi(m.group(1))
    if re.search(r"arxiv", s, re.I) or ARXIV_NEW.fullmatch(s.split("v")[0] if "v" in s else s):
        m = ARXIV_NEW.search(s) or ARXIV_OLD.search(s)
        if m:
            return "arxiv", m.group(1)
    m = OPENALEX_RE.search(s)
    if m:
        return "openalex", m.group(1)
    m = PMCID_RE.search(s)
    if m:
        return "pmcid", m.group(1).upper()
    return "unknown", s


# --------------------------------------------------------------------------
# Text helpers
# --------------------------------------------------------------------------
def clean(s) -> str:
    """Plain text from an API string: tags (<i>, <sub>, MathML) and entities removed."""
    if isinstance(s, list):
        s = s[0] if s else ""
    if not s:
        return ""
    s = re.sub(r"<[^>]+>", "", str(s))
    s = html.unescape(s)
    return re.sub(r"\s+", " ", s).strip()


def ascii_fold(s: str) -> str:
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")


def norm_title(s: str) -> str:
    """For comparing titles: no LaTeX braces or commands, no punctuation, lower case."""
    s = re.sub(r"\\[a-zA-Z]+\s*", "", s or "")
    s = re.sub("[\u2010-\u2015\u2212]", " ", s)      # a dash parts two words: "N-BaIoT\u2014Network-Based"
    s = ascii_fold(s.replace("{", "").replace("}", "")).lower()
    return re.sub(r"[^a-z0-9]+", " ", s).strip()


def similarity(a: str, b: str) -> float:
    a, b = norm_title(a), norm_title(b)
    if not a or not b:
        return 0.0
    return difflib.SequenceMatcher(None, a, b).ratio()


def venue_words(s: str) -> set[str]:
    s = norm_title(s)
    drop = {"proceedings", "proc", "of", "the", "in", "on", "and", "international", "conference", "journal",
            "symposium", "annual", "ieee", "acm", "transactions", "workshop"}
    return {w for w in s.split() if w not in drop and not w.isdigit() and len(w) > 1}


def drop_title(name: str) -> str:
    """'Dr. Jane Roe' -> 'Jane Roe': a person's name loses a leading title (Dr., Prof.).
    An organisation's name is kept whole ('Dr. Ambedkar University')."""
    name = clean(name)
    if set(re.findall(r"[a-z]+", name.lower())) & ORG_WORDS:
        return name
    return HONORIFIC.sub("", name).strip() or name


def split_name(full: str) -> dict:
    """'Ali A. Ghorbani' -> {family: Ghorbani, given: Ali A.}. Used for arXiv and
    OpenAlex, which give names in one string. A leading title (Dr., Prof.) is dropped."""
    full = drop_title(full)
    if "," in full:
        family, given = [x.strip() for x in full.split(",", 1)]
        return {"family": family, "given": given}
    parts = full.split()
    if len(parts) == 1:
        return {"family": parts[0], "given": ""}
    particles = {"van", "von", "de", "der", "da", "del", "di", "la", "le", "du", "dos", "ter", "den"}
    i = len(parts) - 1
    while i > 1 and parts[i - 1].lower() in particles:
        i -= 1
    return {"family": " ".join(parts[i:]), "given": " ".join(parts[:i])}


def _date_parts(d) -> tuple[int | None, int | None]:
    try:
        parts = d["date-parts"][0]
        y = int(parts[0]) if parts and parts[0] else None
        m = int(parts[1]) if len(parts) > 1 and parts[1] else None
        return y, m
    except (KeyError, IndexError, TypeError, ValueError):
        return None, None


def _people(lst) -> list[dict]:
    out = []
    for a in lst or []:
        if a.get("family"):
            given = clean(a.get("given", ""))      # a whole name in the family field may start with a title
            out.append({"family": clean(a["family"]) if given else drop_title(a["family"]), "given": given})
        elif a.get("name") or a.get("literal"):
            out.append({"literal": drop_title(a.get("name") or a.get("literal"))})
    return out


def empty_record() -> dict:
    return {k: None for k in ("kind", "title", "year", "month", "venue", "series", "publisher", "place", "volume",
                              "issue", "pages", "version", "institution", "isbn", "doi", "arxiv", "openalex",
                              "pmcid", "url", "source", "is_retracted", "oa_pdf", "oa_url", "oa_license",
                              "cited_by", "published_doi", "abstract")} | {"authors": [], "editors": []}


# --------------------------------------------------------------------------
# From each service
# --------------------------------------------------------------------------
def from_crossref(m: dict) -> dict:
    r = empty_record()
    r["source"] = "Crossref"
    r["kind"] = CROSSREF_KIND.get(m.get("type", ""), "other")
    r["title"] = clean(m.get("title"))
    sub = clean(m.get("subtitle"))
    if sub and sub.lower() not in r["title"].lower():
        r["title"] = f"{r['title']}: {sub}"
    r["authors"] = _people(m.get("author"))
    r["editors"] = _people(m.get("editor"))
    date = m.get("published-print") or m.get("issued") or m.get("published-online") or m.get("published")
    r["year"], r["month"] = _date_parts(date)
    titles = [clean(t) for t in (m.get("container-title") or []) if clean(t)]
    series = [t for t in titles if SERIES_RE.match(t)]
    others = [t for t in titles if t not in series]
    if r["kind"] == "book":
        r["series"] = titles[0] if titles else None
    else:
        r["venue"] = others[0] if others else (titles[0] if titles else None)
        r["series"] = series[0] if series and others else None
    if r["kind"] == "chapter" and r["venue"] and CONFERENCE_HINT.search(r["venue"]):
        r["kind"] = "conference"
    ev = m.get("event") or {}
    if r["kind"] == "conference" and not r["venue"]:
        r["venue"] = clean(ev.get("name"))
    r["place"] = clean(ev.get("location")) or clean(m.get("publisher-location")) or None
    r["publisher"] = clean(m.get("publisher")) or None
    r["volume"] = clean(m.get("volume")) or None
    r["issue"] = clean(m.get("issue")) or None
    r["pages"] = clean(m.get("page")) or clean(m.get("article-number")) or None
    isbn = m.get("ISBN") or []
    r["isbn"] = isbn[0] if isbn else None
    r["doi"] = norm_doi(m.get("DOI"))
    r["cited_by"] = m.get("is-referenced-by-count")
    if m.get("institution"):
        r["institution"] = clean(m["institution"][0].get("name"))
    for u in m.get("updated-by") or []:
        if (u.get("type") or "").lower() in ("retraction", "withdrawal", "removal"):
            r["is_retracted"] = True
    if r["kind"] == "preprint":
        rel = (m.get("relation") or {}).get("is-preprint-of") or []
        if rel and rel[0].get("id-type") == "doi":
            r["published_doi"] = norm_doi(rel[0]["id"])
    return r


def from_datacite(a: dict) -> dict:
    r = empty_record()
    r["source"] = "DataCite"
    kind = ((a.get("types") or {}).get("resourceTypeGeneral") or "")
    r["kind"] = DATACITE_KIND.get(kind, "other")
    titles = a.get("titles") or []
    r["title"] = clean(titles[0].get("title")) if titles else ""
    r["authors"] = [{"family": clean(c["familyName"]), "given": clean(c.get("givenName", ""))}
                    if c.get("familyName") else {"literal": drop_title(c.get("name"))} for c in a.get("creators") or []]
    r["year"] = int(a["publicationYear"]) if a.get("publicationYear") else None
    pub = a.get("publisher")
    r["publisher"] = clean(pub.get("name") if isinstance(pub, dict) else pub) or None
    r["venue"] = r["publisher"]
    r["version"] = clean(a.get("version")) or None
    r["doi"] = norm_doi(a.get("doi"))
    r["url"] = a.get("url")
    rights = a.get("rightsList") or []
    r["oa_license"] = rights[0].get("rightsIdentifier") if rights else None
    return r


def from_csl(c: dict) -> dict:
    """doi.org's CSL JSON: for DOIs neither Crossref nor DataCite registered."""
    r = empty_record()
    r["source"] = "doi.org"
    r["kind"] = CSL_KIND.get(c.get("type", ""), "other")
    r["title"] = clean(c.get("title"))
    r["authors"] = _people(c.get("author"))
    r["editors"] = _people(c.get("editor"))
    r["year"], r["month"] = _date_parts(c.get("issued") or {})
    r["venue"] = clean(c.get("container-title")) or None
    r["publisher"] = clean(c.get("publisher")) or None
    r["place"] = clean(c.get("publisher-place") or c.get("event-place")) or None
    r["volume"] = clean(c.get("volume")) or None
    r["issue"] = clean(c.get("issue")) or None
    r["pages"] = clean(c.get("page")) or None
    r["version"] = clean(c.get("version")) or None
    r["doi"] = norm_doi(c.get("DOI"))
    r["url"] = c.get("URL")
    return r


def from_arxiv_atom(xml_text: str) -> list[dict]:
    root = ET.fromstring(xml_text)
    out = []
    for e in root.findall("a:entry", ATOM):
        ident = (e.findtext("a:id", "", ATOM) or "").strip()
        if "/abs/" not in ident:
            continue
        r = empty_record()
        r["source"] = "arXiv"
        r["kind"] = "preprint"
        r["arxiv"] = norm_arxiv(ident)
        r["title"] = clean(e.findtext("a:title", "", ATOM))
        r["abstract"] = clean(e.findtext("a:summary", "", ATOM))
        r["authors"] = [split_name(a.findtext("a:name", "", ATOM)) for a in e.findall("a:author", ATOM)]
        published = (e.findtext("a:published", "", ATOM) or "")[:10]
        if published:
            r["year"], r["month"] = int(published[:4]), int(published[5:7])
        r["venue"] = "arXiv"
        r["url"] = f"https://arxiv.org/abs/{r['arxiv']}"
        r["oa_pdf"] = f"https://arxiv.org/pdf/{r['arxiv']}"
        r["oa_license"] = None
        prim = e.find("arxiv:primary_category", ATOM)
        r["series"] = prim.get("term") if prim is not None else None   # the primary class
        pub_doi = e.findtext("arxiv:doi", "", ATOM)
        r["published_doi"] = norm_doi(pub_doi) or None
        jref = e.findtext("arxiv:journal_ref", "", ATOM)
        r["institution"] = clean(jref) or None      # journal_ref, shown as a hint only
        out.append(r)
    return out


def from_openalex(w: dict) -> dict:
    """An OpenAlex work: for search results, and for works without a DOI."""
    r = empty_record()
    r["source"] = "OpenAlex"
    t = w.get("type") or ""
    r["kind"] = OPENALEX_KIND.get(t, "other")
    loc = w.get("primary_location") or {}
    src = loc.get("source") or {}
    stype = src.get("type") or ""
    if t == "article" and stype == "conference":
        r["kind"] = "conference"
    if t == "article" and stype == "repository" and r["kind"] == "journal":
        r["kind"] = "preprint"
    r["title"] = clean(w.get("title") or w.get("display_name"))
    r["authors"] = [split_name((a.get("author") or {}).get("display_name", "")) for a in w.get("authorships") or []
                    if (a.get("author") or {}).get("display_name")]
    r["year"] = w.get("publication_year")
    pd = w.get("publication_date") or ""
    r["month"] = int(pd[5:7]) if len(pd) >= 7 and pd[5:7].isdigit() else None
    r["venue"] = clean(src.get("display_name")) or None
    r["publisher"] = clean(src.get("host_organization_name")) or None
    b = w.get("biblio") or {}
    r["volume"], r["issue"] = b.get("volume"), b.get("issue")
    fp, lp = b.get("first_page"), b.get("last_page")
    r["pages"] = f"{fp}-{lp}" if fp and lp and fp != lp else (fp or None)
    r["doi"] = norm_doi(w.get("doi"))
    ids = w.get("ids") or {}
    r["openalex"] = (w.get("id") or "").rsplit("/", 1)[-1] or None
    r["pmcid"] = norm_pmcid(ids.get("pmcid"))
    if r["doi"].startswith("10.48550/arxiv."):
        r["arxiv"] = norm_arxiv(r["doi"].split("arxiv.", 1)[1])
        r["kind"] = "preprint"
    r["url"] = loc.get("landing_page_url")
    add_openalex(r, w)
    return r


def add_openalex(r: dict, w: dict) -> dict:
    """Add OpenAlex's facts to a record: ID, retraction flag, open copy, citations."""
    r["openalex"] = (w.get("id") or "").rsplit("/", 1)[-1] or r.get("openalex")
    if w.get("is_retracted") is not None:
        r["is_retracted"] = bool(w["is_retracted"])
    r["cited_by"] = w.get("cited_by_count", r.get("cited_by"))
    best = w.get("best_oa_location") or {}
    if best:
        r["oa_pdf"] = r.get("oa_pdf") or best.get("pdf_url")
        r["oa_url"] = best.get("landing_page_url") or (w.get("open_access") or {}).get("oa_url")
        r["oa_license"] = r.get("oa_license") or best.get("license")
    if not r.get("arxiv"):
        for loc in w.get("locations") or []:
            u = (loc.get("landing_page_url") or "") + " " + (loc.get("pdf_url") or "")
            m = re.search(r"arxiv\.org/(?:abs|pdf)/([\w./-]+)", u)
            if m:
                r["arxiv"] = norm_arxiv(m.group(1))
                break
    r["pmcid"] = r.get("pmcid") or norm_pmcid((w.get("ids") or {}).get("pmcid"))
    return r


def abstract_from_index(inv: dict | None) -> str:
    """OpenAlex keeps abstracts as {word: [positions]}."""
    if not inv:
        return ""
    pos = {}
    for word, places in inv.items():
        for p in places:
            pos[p] = word
    return " ".join(pos[i] for i in sorted(pos))


# --------------------------------------------------------------------------
# Keys and BibTeX
# --------------------------------------------------------------------------
HONORIFIC = re.compile(r"^(?:(?:dr|prof|professor|mr|mrs|ms|engr|eng)\b\.?\s+)+", re.I)
ORG_WORDS = {"agency", "association", "board", "center", "centre", "college", "committee", "consortium",
             "council", "department", "foundation", "group", "inc", "institute", "laboratory", "ltd",
             "ministry", "network", "office", "organisation", "organization", "project", "society", "team",
             "union", "university"}


def key_name(a: dict) -> str:
    """The name a key starts with: the family name. A name given as one string (a "literal",
    or a family name with no given name, as some registries record whole names) loses a
    leading title (Dr., Prof.); a person's name (two to four words, or "Family, Given") gives
    its family name, and an organisation's name is kept whole."""
    if a.get("family") and a.get("given"):
        return a["family"]
    name = HONORIFIC.sub("", a.get("family") or a.get("literal") or "").strip()
    if "," in name:
        return name.split(",")[0]
    words = name.split()
    if 2 <= len(words) <= 4 and not any(w.strip(".").lower() in ORG_WORDS for w in words):
        return words[-1]
    return name


def make_key(r: dict, taken: set[str]) -> str:
    """<first author's family name><year><first word of the title>, lower case
    ASCII: mirsky2018kitsune. A letter is added if the key is taken."""
    a = r["authors"][0] if r["authors"] else {}
    who = re.sub(r"[^a-z]", "", ascii_fold(key_name(a)).lower())[:20] or "anon"
    words = [re.sub(r"[^a-z0-9]", "", ascii_fold(w).lower()) for w in re.split(r"[\s:–—]+", r["title"] or "")]
    word = next((w for w in words if w and w not in STOP_WORDS), "untitled")[:20]
    base = f"{who}{r['year'] or 'nd'}{word}"
    key, n = base, 0
    while key in taken:
        key = base + "abcdefghijklmnopqrstuvwxyz"[n % 26] * (1 + n // 26)
        n += 1
    return key


LATEX_SPECIAL = {"&": r"\&", "%": r"\%", "$": r"\$", "#": r"\#", "_": r"\_", "~": r"\textasciitilde{}",
                 "^": r"\textasciicircum{}", "\\": r"\textbackslash{}", "{": "", "}": ""}


def bib_value(s: str) -> str:
    return "".join(LATEX_SPECIAL.get(ch, ch) for ch in clean(s))


def _keeps_case(word: str) -> bool:
    """A word whose capitals a style must not lower: an acronym (IoT, 5G, CNN),
    a name with inner capitals (BaIoT, CICIoT2023), or a hyphenated word with a
    one-letter capital part (U-Net)."""
    parts = [p for p in re.split(r"[-/]", word) if p]
    return any(re.search(r".[A-Z]", p) or re.fullmatch(r"[A-Z]{2,}\d*", p)
               or (len(parts) > 1 and re.fullmatch(r"[A-Z]", p)) for p in parts)


def bib_title(s: str) -> str:
    """Braces keep the case of acronyms and names with inner capitals: {IoT}."""
    out = []
    for tok in bib_value(s).split(" "):
        pieces = []
        for piece in re.split(r"([–—])", tok):          # N-BaIoT—Network-Based: two words
            core = re.match(r"^([\w\-./+]+)(.*)$", piece)
            if core and _keeps_case(core.group(1)):
                pieces.append("{" + core.group(1) + "}" + core.group(2))
            else:
                pieces.append(piece)
        out.append("".join(pieces))
    return " ".join(out)


def bib_names(people: list[dict]) -> str:
    out = []
    for p in people:
        if p.get("literal"):
            out.append("{" + bib_value(p["literal"]) + "}")
        else:
            given = bib_value(p.get("given", ""))
            out.append(f"{bib_value(p['family'])}, {given}" if given else bib_value(p["family"]))
    return " and ".join(out)


def bib_pages(p: str | None) -> str:
    return re.sub(r"\s*[-–—]+\s*", "--", p) if p else ""


def bibtex(r: dict, key: str) -> str:
    """One BibTeX entry, fields aligned, from a record."""
    k = r["kind"]
    fields: list[tuple[str, str]] = [("author", bib_names(r["authors"])), ("title", bib_title(r["title"]))]
    if k == "journal":
        typ = "article"
        fields += [("journal", bib_value(r["venue"] or "")), ("volume", r["volume"] or ""),
                   ("number", r["issue"] or ""), ("pages", bib_pages(r["pages"]))]
    elif k in ("conference",):
        typ = "inproceedings"
        fields += [("booktitle", bib_value(r["venue"] or "")), ("series", bib_value(r["series"] or "")),
                   ("address", bib_value(r["place"] or "")), ("pages", bib_pages(r["pages"]))]
    elif k == "chapter":
        typ = "incollection"
        fields += [("booktitle", bib_value(r["venue"] or "")), ("editor", bib_names(r["editors"])),
                   ("series", bib_value(r["series"] or "")), ("publisher", bib_value(r["publisher"] or "")),
                   ("address", bib_value(r["place"] or "")), ("pages", bib_pages(r["pages"]))]
    elif k == "book":
        typ = "book"
        fields += [("series", bib_value(r["series"] or "")), ("publisher", bib_value(r["publisher"] or "")),
                   ("address", bib_value(r["place"] or "")), ("isbn", r["isbn"] or "")]
    elif k == "dataset":
        typ = "dataset"
        fields += [("publisher", bib_value(r["publisher"] or r["venue"] or "")),
                   ("version", bib_value(r["version"] or ""))]
    elif k == "report":
        typ = "techreport"
        fields += [("institution", bib_value(r["institution"] or r["publisher"] or "")),
                   ("number", r["issue"] or "")]
    elif k == "thesis":
        typ = "phdthesis"
        fields += [("school", bib_value(r["institution"] or r["publisher"] or ""))]
    elif k == "preprint" and r.get("arxiv"):
        typ = "misc"
        fields += [("eprint", r["arxiv"]), ("archiveprefix", "arXiv"), ("primaryclass", r["series"] or "")]
    else:
        typ = "misc"
        fields += [("howpublished", bib_value(r["venue"] or r["publisher"] or ""))]
    fields += [("year", str(r["year"] or "")),
               ("month", MONTHS[r["month"] - 1] if r.get("month") and k in ("journal", "preprint") else "")]
    if r.get("doi") and not r["doi"].startswith("10.48550/"):
        fields.append(("doi", r["doi"]))
    elif r.get("url") and not r.get("doi"):
        fields.append(("url", r["url"]))
    fields = [(f, v) for f, v in fields if v]
    width = max(len(f) for f, _ in fields)
    body = ",\n".join(f"  {f.ljust(width)} = {v}" if f == "month" else f"  {f.ljust(width)} = {{{v}}}"
                      for f, v in fields)
    return f"@{typ}{{{key},\n{body}\n}}\n"


# --------------------------------------------------------------------------
# Comparing a bib entry with its record (the audit)
# --------------------------------------------------------------------------
BIB_KIND = {"article": "journal", "inproceedings": "conference", "conference": "conference",
            "incollection": "chapter", "inbook": "chapter", "book": "book", "dataset": "dataset",
            "techreport": "report", "phdthesis": "thesis", "mastersthesis": "thesis"}


def compare(entry: dict, r: dict, plain=lambda s: s or "") -> list[tuple[str, str]]:
    """Differences between a bib entry (as bib.load gives it) and its record, as
    (level, message) with level 'FAIL' or 'WARN'. `plain` turns LaTeX into text."""
    out = []
    sim = similarity(plain(entry.get("title")), r["title"] or "")
    if sim < 0.8:
        out.append(("FAIL", f"title does not match the record: \u201c{r['title']}\u201d"))
    elif sim < 0.95:
        out.append(("WARN", f"title differs from the record: \u201c{r['title']}\u201d"))
    names = entry.get("names") or []
    if names and r["authors"]:
        a = r["authors"][0]
        fam_bib = norm_title(names[0].get("last") or names[0].get("corporate") or "")
        fam_rec = norm_title(a.get("family") or a.get("literal") or "")
        if fam_bib and fam_rec and fam_bib not in fam_rec and fam_rec not in fam_bib:
            out.append(("FAIL", f"first author differs: the record has {a.get('family') or a.get('literal')}"))
        if len(names) != len(r["authors"]) and len(r["authors"]) <= 30:
            out.append(("WARN", f"the bib lists {len(names)} authors, the record {len(r['authors'])}"))
    elif not names and r["authors"]:
        out.append(("WARN", "the bib entry has no authors; the record does"))
    try:
        y_bib = int(str(entry.get("year", ""))[:4])
    except ValueError:
        y_bib = None
    if y_bib and r["year"] and y_bib != r["year"]:
        level = "WARN" if abs(y_bib - r["year"]) == 1 else "FAIL"
        out.append((level, f"year: the bib says {y_bib}, the record {r['year']}"))
    venue_bib = plain(entry.get("journal") or entry.get("booktitle") or "")
    if venue_bib and r["venue"] and r["kind"] not in ("dataset", "book"):
        a, b = venue_words(venue_bib), venue_words(r["venue"])
        if a and b and len(a & b) / max(1, min(len(a), len(b))) < 0.5:
            out.append(("WARN", f"venue: the bib says \u201c{venue_bib}\u201d, the record \u201c{r['venue']}\u201d"))
    kind_bib = BIB_KIND.get(entry.get("type", ""), None)
    if kind_bib and r["kind"] in KINDS and kind_bib != r["kind"] and {kind_bib, r["kind"]} != {"chapter", "conference"}:
        out.append(("WARN", f"type: the bib has @{entry.get('type')}, the record is a {r['kind']}"))
    for fld, rk in (("volume", "volume"), ("number", "issue")):
        if entry.get(fld) and r.get(rk) and str(entry[fld]).strip() != str(r[rk]).strip() and r["kind"] == "journal":
            out.append(("WARN", f"{fld}: the bib says {entry[fld]}, the record {r[rk]}"))
    if entry.get("pages") and r.get("pages"):
        pb = re.sub(r"[^0-9]+", "-", plain(entry["pages"])).strip("-")
        pr = re.sub(r"[^0-9]+", "-", r["pages"]).strip("-")
        if pb and pr and pb != pr:
            out.append(("WARN", f"pages: the bib says {plain(entry['pages'])}, the record {r['pages']}"))
    if r.get("is_retracted"):
        out.append(("FAIL", "the work is RETRACTED: do not cite it as evidence"))
    return out
