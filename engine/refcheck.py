"""The reference check: every entry of the report's reference list and every citation in it (D58-D62).

Run it inside a workspace (the folder with thesis.yaml), with `py` on Windows:

  run [PATH] [--only KEY,KEY] [--refresh] [--offline] [--hidden]
                reads the report through Word (read-only), checks every entry's link,
                landing page and record, lists every cited sentence with the facts
                found in its source, and writes the report of the check
  report [PATH] writes the report again from the last run and the verdicts, with no
                Word and no network: after verdicts were added
  find KEY "PATTERN" ["PATTERN" ...] [--width 160] [--max 6]
                where a phrase, number or regular expression is in a cited source's
                text, with its page: for reading a claim against its source
  merge FILE [FILE ...]
                adds the verdicts in a file (a filled-in copy of the run's todo.yaml)
                to the workspace's verdicts

PATH defaults to the workspace's report (report/thesis.docx); a snapshot in
report/versions/ can be checked too (it is opened read-only).

  .cache/refcheck/<name>/                   the run: inventory.json, links.json, claims.json,
                                            worksheet.md (every claim with its evidence), todo.yaml
                                            (the claims without a verdict), text/ (pages it opened)
  log/checks/<date>-references-<name>.md   the report: every reference and citation, the correct ones too
  log/checks/verdicts.yaml                 the verdicts: one per cited sentence and source, and the links
                                            checked by hand; kept between runs while the sentence is the same

The check never changes the report, the bib or the drafts. Exit status: 0 nothing
needs attention, 1 something does (listed in the report), 2 the check could not run.
"""
from __future__ import annotations

import argparse
import collections
import datetime as dt
import hashlib
import json
import re
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import claims as claimsmod  # noqa: E402
import papers  # noqa: E402
from links import norm  # noqa: E402

TODAY = dt.date.today().isoformat()
VERDICTS = ("supported", "partly", "not supported", "not checkable")
SEVERITIES = ("fix", "minor", "info")
LINK_STATUSES = ("ok", "warn", "fail")
RANK = {"fail": 0, "warn": 1, "manual": 2, "info": 3, "ok": 4}
VERDICT_RANK = {"not supported": 0, "partly": 1, "TO VERIFY": 2, "not checkable": 3, "supported": 4}
SHOWN = {"ok": "ok", "info": "note", "warn": "WARN", "manual": "BY HAND", "fail": "FAIL"}
# Notes that need no reading in the report's notes section.
QUIET = ("locator", "access date", "source text", "arXiv: comment", "arXiv: licence", "entry text = bib")
CITE_NUM = re.compile(r"\[\d+(?:\s*[-–]\s*\d+)?\]")
QUOTED = re.compile(r"[“\"]([^”\"]{3,80})[”\"]")
VERDICTS_HEAD = """\
# Verdicts of the reference check (engine/refcheck.py, decision D61).
#
# claims: one per cited sentence and source, under its fingerprint (the bib key and a
#   hash of the sentence without its citation numbers). A verdict carries over to
#   later checks while the sentence and the source stay the same.
#     verdict:  supported | partly | not supported | not checkable
#     where:    where the source says it: page, section, table or figure
#     evidence: what the source says, in a short paraphrase (quote only a few words)
#     note:     what is wrong, or what to change (for partly, not supported or a note)
#     severity: fix | minor | info (info: worth knowing, nothing to change)
#     sentence: the sentence, for reading this file
# links: one per entry a person checked in a browser (a robot check or a refusal):
#     status: ok | warn | fail;  how: who checked it, how and when;  detail: what they saw
#
# The kit reads this file and never changes a verdict; `refcheck.py merge FILE` adds new ones.
"""


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------
def yaml_mod():
    import yaml
    return yaml


def load_yaml(p: Path) -> dict:
    if not p.exists():
        return {}
    return yaml_mod().safe_load(p.read_text(encoding="utf-8")) or {}


def load_verdicts(p: Path) -> dict:
    d = load_yaml(p)
    return {"claims": dict(d.get("claims") or {}), "links": dict(d.get("links") or {})}


def save_verdicts(p: Path, d: dict) -> None:
    p.parent.mkdir(parents=True, exist_ok=True)
    body = yaml_mod().safe_dump({"claims": d.get("claims") or {}, "links": d.get("links") or {}},
                                sort_keys=False, allow_unicode=True, width=10000)
    p.write_text(VERDICTS_HEAD + "\n" + body, encoding="utf-8", newline="\n")


def fingerprint(key: str, sentence: str) -> str:
    """The bib key and a hash of the sentence without its citation numbers, which
    change whenever the list is renumbered."""
    s = norm(CITE_NUM.sub("[]", sentence))
    return f"{key}#{hashlib.sha1(s.encode('utf-8')).hexdigest()[:10]}"


def pages(n: int) -> str:
    """A source text's length in pages; one page means a text with no page breaks
    (a web page, or a full text such as Europe PMC's), so no page can be given."""
    return "no page breaks" if n <= 1 else f"{n} pages"


def md(s) -> str:
    """Text that is safe in a Markdown table cell."""
    return str(s or "").replace("|", "\\|").replace("\n", " ")


def rel(proj, p: Path | str) -> str:
    try:
        return Path(p).resolve().relative_to(proj.root.resolve()).as_posix()
    except ValueError:
        return str(p)


def run_dir_for(proj, path: Path) -> Path:
    return proj.paths["cache"] / "refcheck" / re.sub(r"[^\w.-]+", "_", Path(path).stem)


def report_file_for(proj, path: Path) -> Path:
    return proj.paths["checks"] / f"{TODAY}-references-{re.sub(r'[^\w.-]+', '_', Path(path).stem)}.md"


def snippet(text: str, pos: int, length: int, width: int = 110) -> str:
    a, b = max(0, pos - width), min(len(text), pos + length + width)
    s = re.sub(r"[\s\u200b\u00ad]+", " ", text[a:b]).strip()
    return ("…" if a else "") + s + ("…" if b < len(text) else "")


# --------------------------------------------------------------------------
# Source text
# --------------------------------------------------------------------------
def source_text(proj, key: str, run_dir: Path | None) -> tuple[str, str]:
    """(where the text comes from, the text): the workspace's text of the source's
    PDF (with its pages), else the page the check opened for its entry."""
    p = proj.paths["papers_text"] / f"{key}.txt"
    if p.exists():
        return rel(proj, p), p.read_text(encoding="utf-8", errors="replace")
    dirs = [run_dir] if run_dir else []
    dirs += sorted((proj.paths["cache"] / "refcheck").glob("*")) if (proj.paths["cache"] / "refcheck").exists() else []
    for d in dirs:
        q = d / "text" / f"{key}.txt"
        if q.exists():
            return f"{rel(proj, q)} (the page the check opened)", q.read_text(encoding="utf-8", errors="replace")
    return "", ""


IN_CITATION = re.compile(r"\[[\d,\s–-]*$")


def best_place(text: str, positions: list[int], words: set[str], reach: int = 200) -> int:
    """Of the places a number is in a source, the one whose surroundings share most
    words with the sentence; a number inside a citation list ("[30,31,32,33]") or a
    reference ("[7]") comes last."""
    def score(p: int) -> tuple[int, int]:
        cited = bool(IN_CITATION.search(text[max(0, p - 30):p]))
        near = set(re.findall(r"[a-z]{4,}", text[max(0, p - reach):p + reach].lower()))
        return (0 if cited else 1, len(words & near))
    return max(positions[:200], key=lambda p: (score(p), -p))


def facts_in(sentence: str, text: str, note: list[dict] | None, key: str) -> list[dict]:
    """The numbers and quoted phrases of a sentence, and where each is in the source:
    its page and the words around it, or the note's fact that has it."""
    s = CITE_NUM.sub(" ", sentence)
    out = []
    idx = claimsmod.value_index(text) if text else {}
    words = {w for w in re.findall(r"[a-z]{4,}", s.lower())}
    seen = set()
    for n in claimsmod.drop_references(s, claimsmod.numbers(s)):
        if n.raw in seen:
            continue
        seen.add(n.raw)
        pos, rounded = claimsmod.lookup(n, idx) if idx else ([], "")
        f = {"fact": n.raw, "page": None, "snippet": "", "rounded": rounded, "note": ""}
        if pos:
            at = best_place(text, pos, words)
            f["page"] = papers.page_of(text, at)
            f["snippet"] = snippet(text, at, len(n.raw))
        for nf in note or []:
            if claimsmod.lookup(n, claimsmod.value_index(nf["fact"]))[0]:
                f["note"] = f"{key}:{nf['id']}" + (f" ({nf['where']})" if nf.get("where") else "")
                break
        out.append(f)
    flat = " ".join(text.split()) if text else ""
    for q in QUOTED.findall(s):
        f = {"fact": f"\u201c{q}\u201d", "page": None, "snippet": "", "rounded": "", "note": ""}
        m = re.search(re.escape(" ".join(q.split())), flat, re.I) if flat else None
        if m:
            # the page: count the form feeds in the original text up to the same words
            m2 = re.search(r"\s+".join(map(re.escape, q.split())), text, re.I)
            f["page"] = papers.page_of(text, m2.start()) if m2 else None
            f["snippet"] = snippet(flat, m.start(), len(m.group(0)))
        out.append(f)
    return out


# --------------------------------------------------------------------------
# Claims: every (sentence, cited source)
# --------------------------------------------------------------------------
def make_claims(proj, inv: dict, run_dir: Path, verdicts: dict) -> list[dict]:
    number = {r["key"]: r["number"] for r in inv["references"] if r["key"]}
    src = claimsmod.Sources(proj.paths["papers_text"], proj.paths["notes"])
    texts: dict[str, tuple[str, str]] = {}
    out: dict[str, dict] = {}
    for c in inv["citations"]:
        if not c["key"]:
            continue                       # a citation to no bib entry: the consistency checks report it
        fp = fingerprint(c["key"], c["sentence"])
        if fp in out:                      # the same source cited again in the same sentence
            out[fp]["ids"].append(c["id"])
            continue
        if c["key"] not in texts:
            texts[c["key"]] = source_text(proj, c["key"], run_dir)
        origin, text = texts[c["key"]]
        note = src.facts(c["key"])
        out[fp] = {"fingerprint": fp, "ids": [c["id"]], "key": c["key"], "number": number.get(c["key"], "?"),
                   "chapter": c["chapter"], "chapter_title": c["chapter_title"], "section": c["section"],
                   "kind": c["kind"], "sentence": c["sentence"], "co_cited": c["co_cited"],
                   "source": origin, "source_pages": (text.count("\f") + 1) if text else 0,
                   "has_note": note is not None, "facts": facts_in(c["sentence"], text, note, c["key"]),
                   "verdict": verdicts["claims"].get(fp) or None}
    return list(out.values())


def write_worksheet(path: Path, claims: list[dict]) -> None:
    L = ["# Claim worksheet", "",
         "One block per cited sentence and source. The facts are the sentence's numbers and quoted phrases; "
         "each shows where the same value is in the source's text (its page), or in the source's note. "
         "A fact not found is a reason to look, not a verdict: read the sentence against the source "
         "(`refcheck.py find KEY \"WORDS\"`) and record the verdict.", ""]
    for c in claims:
        v = c["verdict"] or {}
        kind = {"table": " (table row)", "caption": " (caption)"}.get(c["kind"], "")
        L += [f"## {c['fingerprint']}", "",
              f"{c['number']} `{c['key']}`, {c['section']}{kind}, {', '.join(c['ids'])}", "",
              f"> {c['sentence']}", "",
              f"- Source text: {c['source'] or 'none in the workspace'}"
              + (f" ({pages(c['source_pages'])})" if c["source"] else "")
              + ("; it has a note" if c["has_note"] else "")]
        if c["co_cited"]:
            L.append(f"- Cited together with: {', '.join(c['co_cited'])}")
        for f in c["facts"]:
            where = []
            if f["snippet"]:
                where.append(f"p. {f['page']}: {f['snippet']}" if f["page"] else f["snippet"])
            if f["note"]:
                where.append(f"note {f['note']}")
            L.append(f"- `{f['fact']}`" + (f" (the source has {f['rounded']})" if f["rounded"] else "") + ": "
                     + ("; ".join(where) if where else "not found in the source's text or note"))
        L += [f"- Verdict: {v.get('verdict', 'TO VERIFY')}" + (f" ({v['where']})" if v.get("where") else ""), ""]
    path.write_text("\n".join(L), encoding="utf-8", newline="\n")


def write_todo(path: Path, claims: list[dict]) -> int:
    todo = {c["fingerprint"]: {"sentence": c["sentence"], "source": f"{c['number']} {c['key']}",
                               "verdict": None, "where": None, "evidence": None, "note": None, "severity": None}
            for c in claims if not c["verdict"]}
    head = ("# Claims without a verdict. Fill in verdict, where and evidence (a note and a severity when the\n"
            "# claim is not fully supported), then: py engine/refcheck.py merge THIS_FILE\n"
            "# Entries left without a verdict are skipped. See log/checks/verdicts.yaml for the fields.\n\n")
    path.write_text(head + yaml_mod().safe_dump({"claims": todo}, sort_keys=False, allow_unicode=True, width=10000),
                    encoding="utf-8", newline="\n")
    return len(todo)


# --------------------------------------------------------------------------
# Consistency of the citations themselves
# --------------------------------------------------------------------------
def consistency(inv: dict, link_results: list[dict]) -> list[dict]:
    refs, cites = inv["references"], inv["citations"]
    out = []

    def add(check, bad, detail_bad, detail_ok, level="fail"):
        out.append({"check": check, "status": level if bad else "ok", "detail": detail_bad if bad else detail_ok})

    no_key = [r for r in refs if not r["key"]]
    add("every entry is a bib entry", no_key,
        "; ".join(f"{r['number']} (bookmark {r['bookmark'] or 'none'})" for r in no_key),
        f"all {len(refs)} entries carry the bookmark of a key in the bib")
    typed, managed = inv.get("typed") or [], inv.get("managers") or 0
    if typed or managed:
        add("every citation can be followed", [1],
            (f"{len(typed)} typed by hand ({', '.join(typed[:6])})" if typed else "")
            + (" and " if typed and managed else "")
            + (f"{managed} made by a reference manager" if managed else "")
            + ": their sentences are not in this check. Run `word.py references`, `lit.py match --add` and `word.py "
              "link` first, then check again", "")
    cited = {c["bookmark"].lower() for c in cites}
    uncited = [r for r in refs if r["bookmark"].lower() not in cited]
    add("every entry is cited", uncited, ", ".join(f"{r['number']} {r['key'] or r['bookmark']}" for r in uncited)
        + " (if they should go: `word.py sync-refs`)", f"all {len(refs)} entries are cited")
    by_bm = {r["bookmark"].lower(): r for r in refs if r["bookmark"]}
    lost = [c for c in cites if c["bookmark"].lower() not in by_bm]
    add("every citation points to an entry", lost,
        "; ".join(f"{c['id']} ({c['section']}) points to {c['bookmark']}" for c in lost),
        f"all {len(cites)} citations point to an entry of the list")
    wrong = [c for c in cites if c["bookmark"].lower() in by_bm and c["shown"] != by_bm[c["bookmark"].lower()]["number"]]
    add("every citation shows its entry's number", wrong,
        "; ".join(f"{c['id']} shows {c['shown']} for {by_bm[c['bookmark'].lower()]['number']}" for c in wrong[:10])
        + " (update the fields: `word.py update`)", "every citation shows its entry's current number")
    numeric = cites and all(re.fullmatch(r"\[\d+\]", c["shown"] or "") for c in cites)
    if numeric:
        first: list[str] = []
        for c in cites:
            b = c["bookmark"].lower()
            if b in by_bm and b not in first:
                first.append(b)
        off = [(i, by_bm[b]) for i, b in enumerate(first, 1) if by_bm[b]["n"] != i]
        add("entries numbered by first citation", off,
            "; ".join(f"{r['key'] or r['bookmark']} is cited {i}th but is entry {r['number']}" for i, r in off[:10])
            + " (`word.py sync-refs`)", f"entries 1 to {len(first)} follow the order of first citation")
        bad = [g for g in inv["groups"] if None not in g["numbers"] and g["numbers"] != sorted(g["numbers"])]
        add("citation groups in ascending order", bad, "; ".join(f"{g['section']}: {', '.join(g['shown'])}" for g in bad)
            + " (`word.py sort-cites`)", f"all {len(inv['groups'])} groups are ascending", level="warn")
    dups = []
    seen: dict[tuple, str] = {}
    for r in link_results:
        tags = [("doi", r.get("doi"))] if r.get("doi") else []
        t = re.sub(r"[^a-z0-9]", "", (r.get("title") or "").lower())
        if t:
            tags.append(("title", t, str(r.get("year"))))
        for tag in tags:
            if tag in seen:
                dups.append(f"{seen[tag]} and {r['number']} {r['key']} (same {tag[0]})")
            else:
                seen[tag] = f"{r['number']} {r['key']}"
    add("no source listed twice", dups, "; ".join(dups), "no two entries share a DOI, or a title and a year",
        level="warn")
    return out


# --------------------------------------------------------------------------
# The report
# --------------------------------------------------------------------------
def apply_manual(link_results: list[dict], manual: dict) -> None:
    """A person's result (verdicts.yaml, links:) replaces the checks a script could not make.
    When the person found the entry right on its own page (a venue's forum, say) and
    the only record a registry holds is the preprint, the record's differences in
    venue, type and year are the preprint's, and become notes."""
    for r in link_results:
        m = manual.get(r["key"])
        if not m:
            continue
        st = m.get("status", "ok")
        preprint = any(x.get("kind") == "preprint" for x in r.get("records", []))
        for c in r["checks"]:
            if c["status"] == "manual":
                c["status"] = st
                c["detail"] = f"checked by hand ({m.get('how', 'in a browser')}): {m.get('detail', '')}".rstrip(": ")
            elif c["check"] == "lands on the right page" and c["status"] == "info" and st == "ok":
                c["status"] = "ok"
                c["detail"] = c["detail"].split(" (")[0] + "; the right page, checked by hand"
            elif (c["check"] == "record" and c["status"] == "warn" and st == "ok" and preprint
                  and c["detail"].startswith(("venue:", "type:", "year:"))):
                c["status"] = "info"
                c["detail"] += " (the registry holds the preprint; the venue was checked by hand on its page)"


def overall(checks: list[dict]) -> str:
    """An entry's result: its worst check, where a note counts as ok."""
    w = min((c["status"] for c in checks), key=lambda s: RANK[s], default="ok")
    return "ok" if w == "info" else w


def column(checks: list[dict], test) -> str:
    sel = [c for c in checks if test(c["check"])]
    return SHOWN[overall(sel)] if sel else "–"


def write_report(proj, inv: dict, link_results: list[dict], claims: list[dict], verdicts: dict, out: Path) -> dict:
    apply_manual(link_results, verdicts["links"])
    for r in link_results:
        r["status"] = overall(r["checks"])
    cons = consistency(inv, link_results)
    for c in claims:
        c["verdict"] = verdicts["claims"].get(c["fingerprint"]) or c.get("verdict") or {}
        c["v"] = c["verdict"].get("verdict") or "TO VERIFY"
    meta = inv["meta"]
    n_checks = collections.Counter(ch["status"] for r in link_results for ch in r["checks"])
    n_refs = collections.Counter(r["status"] for r in link_results)
    n_v = collections.Counter(c["v"] for c in claims)
    used = {c["fingerprint"] for c in claims}
    unused = [k for k in verdicts["claims"] if k not in used]
    report_file = rel(proj, meta["file"])

    L = [f"# Reference check of {report_file}, {TODAY}", "",
         f"- **Report:** `{report_file}`, SHA-256 `{meta['sha256'][:16]}…`, read through Word (read-only) on "
         f"{meta['read'].replace('T', ' ')[:16]}. Nothing in it, in the bib or in the drafts was changed.",
         f"- **Made by:** agentic-thesis-kit {meta['kit']} (`engine/refcheck.py`); citation style "
         f"{meta['citation_style'].upper()}; verdicts in `{rel(proj, proj.paths['verdicts'])}`.",
         "- **Results:** *ok* checked and right; *note* worth knowing, nothing wrong; *WARN* looks wrong, check it; "
         "*FAIL* wrong or missing; *BY HAND* a script cannot check it (the site refused an automated reader or "
         "showed a robot check), so a person opens it.", ""]

    L += ["## 1. Summary", "", "| What | Count |", "|---|---|",
          f"| Entries in the reference list | {len(inv['references'])} |",
          f"| Citations in the text | {len(inv['citations'])} |",
          f"| Claims (a sentence and one source it cites) | {len(claims)} |",
          f"| Checks of the entries | {sum(n_checks.values())}: "
          + ", ".join(f"{n_checks[s]} {SHOWN[s]}" for s in RANK if n_checks[s]) + " |",
          "| Entries by result (a note counts as ok) | "
          + (", ".join(f"{n_refs[s]} {SHOWN[s]}" for s in RANK if n_refs[s]) or "none") + " |",
          "| Claims by verdict | " + (", ".join(f"{n_v[v]} {v}" for v in VERDICT_RANK if n_v[v]) or "none") + " |",
          "| Consistency | " + ", ".join(f"{c['check']}: {SHOWN[c['status']]}" for c in cons) + " |", ""]

    att = []
    for r in link_results:
        for ch in r["checks"]:
            if ch["status"] in ("fail", "warn", "manual"):
                att.append((RANK[ch["status"]], f"**{r['number']} `{r['key']}`**: {ch['check']}: "
                                                f"{SHOWN[ch['status']]}. {ch['detail']}"))
    for c in cons:
        if c["status"] in ("fail", "warn"):
            att.append((RANK[c["status"]], f"**Consistency**: {c['check']}: {SHOWN[c['status']]}. {c['detail']}"))
    for c in claims:
        v, sev = c["verdict"], c["verdict"].get("severity")
        if c["v"] == "supported" and sev not in ("fix", "minor"):
            continue
        if c["v"] in ("supported", "not checkable") and sev == "info":
            continue
        rank = {"not supported": 0, "partly": 1, "TO VERIFY": 2}.get(c["v"], 2)
        line = (f"**{c['number']} `{c['key']}`**, {', '.join(c['ids'])} ({c['section']}): *{c['v']}*"
                + (f" ({sev})" if sev else "") + f". \u201c{c['sentence'][:240]}"
                + ("…" if len(c["sentence"]) > 240 else "") + "\u201d")
        if v:
            line += f" Source, {v.get('where') or '?'}: {v.get('evidence') or ''}"
            if v.get("note"):
                line += f" **Note:** {v['note']}"
        else:
            line += " Not read against its source yet (see the worksheet)."
        att.append((rank, line))
    att.sort(key=lambda x: x[0])
    L += ["## 2. What needs attention", ""]
    if att:
        L += ["Worst first. Nothing has been changed: each fix is the students' decision.", ""]
        L += [f"{i}. {t}" for i, (_, t) in enumerate(att, 1)]
    else:
        L.append("Nothing: every link opens and lands right, every entry matches its record, "
                 "and every claim was read against its source and is supported.")
    L.append("")

    L += ["## 3. Consistency of the citations", "", "| Check | Result | Detail |", "|---|---|---|"]
    L += [f"| {c['check']} | {SHOWN[c['status']]} | {md(c['detail'])} |" for c in cons]
    L.append("")

    L += ["## 4. Notes that need no change", "",
          "Worth knowing: newer versions, moved pages, licences, and notes on claims marked *info*.", ""]
    notes = 0
    for c in claims:
        v = c["verdict"]
        if v.get("severity") == "info" and v.get("note"):
            L.append(f"- **{c['number']} `{c['key']}`**, {', '.join(c['ids'])}: {v['note']}")
            notes += 1
    for r in link_results:
        for ch in r["checks"]:
            if ch["status"] == "info" and not ch["check"].startswith(QUIET):
                L.append(f"- {r['number']} `{r['key']}`: {ch['check']}: {ch['detail']}")
                notes += 1
    lic = [(r["number"], ch["detail"]) for r in link_results for ch in r["checks"] if ch["check"] == "arXiv: licence"]
    if lic:
        L.append("- arXiv licences (they matter for a figure adapted from a paper): "
                 + "; ".join(f"{n} {d}" for n, d in lic) + ".")
        notes += 1
    if not notes:
        L.append("None.")
    L.append("")

    L += ["## 5. Every reference", "",
          "| # | Key | Kind | Opens | Lands right | Record | Result |", "|---|---|---|---|---|---|---|"]
    for r in link_results:
        ch = r["checks"]
        L.append(f"| {r['number']} | `{r['key']}` | {r['kind'] or r['type']} "
                 f"| {column(ch, lambda n: n.startswith(('opens', 'DOI resolves')))} "
                 f"| {column(ch, lambda n: n == 'lands on the right page')} "
                 f"| {column(ch, lambda n: n in ('record', 'entry text = bib', 'bib entry') or n.startswith(('arXiv', 'GitHub')))} "
                 f"| **{SHOWN[r['status']]}** |")
    L.append("")
    for r in link_results:
        L += [f"<details><summary>{r['number']} {md(r['key'])}: {SHOWN[r['status']]}</summary>", "",
              f"> {r['text']}", "", "| Check | Result | Detail |", "|---|---|---|"]
        L += [f"| {md(c['check'])} | {SHOWN[c['status']]} | {md(c['detail'])} |" for c in r["checks"]]
        L += ["", "</details>", ""]

    L += ["## 6. Every citation and what its source says", "",
          "One item per cited sentence and source, in the order of the report. Citation IDs (c001, ...) count "
          "the citation fields from the start. *Where* is a page of the source's PDF (its text in the "
          "workspace), a section, or the page the check opened.", ""]
    chap = None
    for c in claims:
        if c["chapter"] != chap:
            chap = c["chapter"]
            L += [f"### {chap}: {c['chapter_title']}" if chap != "front" else "### Front matter", ""]
        v = c["verdict"]
        kind = {"table": " (table row)", "caption": " (caption)"}.get(c["kind"], "")
        L.append(f"- **{', '.join(c['ids'])}**, {c['section']}{kind}, {c['number']} `{c['key']}`: **{c['v']}**"
                 + (f" ({v['severity']})" if v.get("severity") else ""))
        L.append(f"  - Text: \u201c{c['sentence']}\u201d")
        if v:
            L.append(f"  - Source, {v.get('where') or '?'}: {v.get('evidence') or ''}")
            if v.get("note"):
                L.append(f"  - Note: {v['note']}")
        else:
            L.append(f"  - Source text: {c['source'] or 'none in the workspace'}; not read against it yet")
    if unused:
        L += ["", f"{len(unused)} verdict(s) in the verdicts file belong to sentences no longer in this report "
                  "(changed or removed). They stay in the file."]
    counts = collections.Counter()
    for r in link_results:
        for ch in r["checks"]:
            if ch["status"] in ("fail", "warn", "manual"):
                counts[ch["status"]] += 1
    counts["consistency"] = sum(1 for c in cons if c["status"] in ("fail", "warn"))
    counts["to verify"] = n_v["TO VERIFY"]
    counts["not fully supported"] = n_v["not supported"] + n_v["partly"]
    result = ("PASS" if not att else f"ATTENTION: {len(att)} item(s): "
              + ", ".join(f"{n} {k if k not in SHOWN else SHOWN[k]}" for k, n in counts.items() if n))
    L += ["", f"RESULT: {result}", ""]
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join(L), encoding="utf-8", newline="\n")
    return {"result": result, "attention": len(att), "refs": dict(n_refs), "verdicts": dict(n_v)}


# --------------------------------------------------------------------------
# Commands
# --------------------------------------------------------------------------
def open_workspace(a):
    import workspace
    proj = workspace.load(Path(a.workspace) if a.workspace else None)
    path = workspace.file_arg(a.path, proj.root).resolve() if getattr(a, "path", None) else proj.paths["report"]
    return proj, path


def finish(proj, path: Path, inv: dict, link_results: list[dict], run: Path) -> int:
    verdicts = load_verdicts(proj.paths["verdicts"])
    claims = make_claims(proj, inv, run, verdicts)
    (run / "claims.json").write_text(json.dumps(claims, indent=1, ensure_ascii=False), encoding="utf-8")
    write_worksheet(run / "worksheet.md", claims)
    todo = write_todo(run / "todo.yaml", claims)
    out = report_file_for(proj, path)
    s = write_report(proj, inv, link_results, claims, verdicts, out)
    print(f"claims: {len(claims)}, {len(claims) - todo} with a verdict, {todo} to read against their source")
    print(f"worksheet: {rel(proj, run / 'worksheet.md')}" + (f"; to fill in: {rel(proj, run / 'todo.yaml')}" if todo else ""))
    print(f"report: {rel(proj, out)}")
    print(f"RESULT: {s['result']}")
    return 0 if s["result"] == "PASS" else 1


def cmd_run(a) -> int:
    import inventory
    import links
    import lit
    import scholar
    proj, path = open_workspace(a)
    if not path.exists():
        print(f"no such file: {path}")
        return 2
    run = run_dir_for(proj, path)
    run.mkdir(parents=True, exist_ok=True)
    print(f"[1/3] reading {rel(proj, path)} through Word (read-only)")
    try:
        inv = inventory.read(proj, path, visible=not a.hidden)
    except RuntimeError as e:
        print(f"the report cannot be checked: {e}")
        return 2
    (run / "inventory.json").write_text(json.dumps(inv, indent=1, ensure_ascii=False), encoding="utf-8")
    print(f"      {len(inv['references'])} entries, {len(inv['citations'])} citations")
    client = scholar.Client(proj.paths["cache"] / "scholar", refresh=a.refresh, offline=a.offline)
    lit_ = lit.Lit(proj.root, proj.paths, client, out=lambda *x: None)
    only = set(filter(None, (a.only or "").split(","))) or None
    print("[2/3] checking each entry's link, landing page and record" + (f" (only {', '.join(sorted(only))})" if only else ""))
    res = links.check_all(proj, inv, lit_, run, only=only, out=print)
    lf = run / "links.json"
    if only and lf.exists():           # keep the other entries' results, in the list's order
        old = {x["key"]: x for x in json.loads(lf.read_text(encoding="utf-8"))}
        new = {x["key"]: x for x in res}
        res = [new.get(r["key"]) or old[r["key"]] for r in inv["references"] if r["key"] in new or r["key"] in old]
    lf.write_text(json.dumps(res, indent=1, ensure_ascii=False), encoding="utf-8")
    print(client.budget_line())
    print("[3/3] the claims and the report")
    return finish(proj, path, inv, res, run)


def cmd_report(a) -> int:
    proj, path = open_workspace(a)
    run = run_dir_for(proj, path)
    inv_f, links_f = run / "inventory.json", run / "links.json"
    if not inv_f.exists() or not links_f.exists():
        print(f"no run for {rel(proj, path)} yet: `refcheck.py run` first")
        return 2
    inv = json.loads(inv_f.read_text(encoding="utf-8"))
    import workspace
    if path.exists() and workspace.sha256(path) != inv["meta"]["sha256"]:
        print(f"note: {rel(proj, path)} changed since the last run; `refcheck.py run` checks it again")
    return finish(proj, path, inv, json.loads(links_f.read_text(encoding="utf-8")), run)


def cmd_find(a) -> int:
    import workspace
    proj = workspace.load(Path(a.workspace) if a.workspace else None)
    if a.key not in proj.bib():
        print(f"{a.key} is not in {rel(proj, proj.paths['bib'])}")
        return 2
    origin, text = source_text(proj, a.key, None)
    if not text:
        print(f"{a.key}: no text in the workspace (get it with `lit.py fetch {a.key}` or `lit.py text`, "
              "or run the check, which keeps the page it opens)")
        return 1
    print(f"{a.key}: {origin} ({pages(text.count(chr(12)) + 1)})")
    found = 0
    for pat in a.patterns:
        n = 0
        for m in re.finditer(pat, text, flags=re.I):
            page = papers.page_of(text, m.start())
            print(f"  [{pat}]" + (f" p. {page}" if page else "") + f": {snippet(text, m.start(), len(m.group(0)), a.width)}")
            n += 1
            if n >= a.max:
                break
        if not n:
            print(f"  [{pat}] not found")
        found += n
    return 0 if found else 1


def check_verdict(fp: str, v: dict) -> list[str]:
    bad = []
    if v.get("verdict") not in VERDICTS:
        bad.append(f"verdict must be one of: {', '.join(VERDICTS)}")
    if v.get("verdict") != "not checkable" and not v.get("where"):
        bad.append("where is empty: say where the source says it (page, section, table)")
    if v.get("verdict") in ("supported", "partly") and not v.get("evidence"):
        bad.append("evidence is empty: say briefly what the source says")
    if v.get("verdict") in ("partly", "not supported") and not v.get("note"):
        bad.append("note is empty: say what is wrong or what to change")
    if v.get("severity") not in (None, "", *SEVERITIES):
        bad.append(f"severity must be one of: {', '.join(SEVERITIES)}")
    if "#" not in fp:
        bad.append("not a fingerprint (KEY#hash)")
    return bad


def cmd_merge(a) -> int:
    import workspace
    proj = workspace.load(Path(a.workspace) if a.workspace else None)
    vf = proj.paths["verdicts"]
    have = load_verdicts(vf)
    added = replaced = skipped = 0
    problems = []
    for f in a.files:
        p = workspace.file_arg(f, proj.root)
        d = load_yaml(p)
        for fp, v in (d.get("claims") or {}).items():
            v = dict(v or {})
            if not v.get("verdict"):
                skipped += 1
                continue
            bad = check_verdict(fp, v)
            if bad:
                problems.append(f"{fp}: " + "; ".join(bad))
                continue
            keep = {k: v[k] for k in ("verdict", "where", "evidence", "note", "severity", "sentence") if v.get(k)}
            keep["checked"] = str(v.get("checked") or TODAY)
            replaced += fp in have["claims"]
            added += fp not in have["claims"]
            have["claims"][fp] = keep
        for key, v in (d.get("links") or {}).items():
            v = dict(v or {})
            if v.get("status") not in LINK_STATUSES or not v.get("how"):
                problems.append(f"links {key}: status must be one of {', '.join(LINK_STATUSES)}, and how is needed")
                continue
            have["links"][key] = {k: v[k] for k in ("status", "how", "detail") if v.get(k)}
            added += 1
    if added or replaced:
        save_verdicts(vf, have)
    print(f"{rel(proj, vf)}: {added} added, {replaced} replaced, {skipped} left without a verdict")
    for p in problems:
        print(f"  !! not added: {p}")
    print("then: py engine/refcheck.py report   (writes the report again with them)")
    return 1 if problems else 0


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--workspace", help="the workspace (default: the one around the current folder)")
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("run", help="check the report's references and citations")
    s.add_argument("path", nargs="?", help="the report or a snapshot (default: report/thesis.docx)")
    s.add_argument("--only", help="check only these bib keys again (comma-separated); keep the others' results")
    s.add_argument("--refresh", action="store_true", help="ask every service again instead of using the cache")
    s.add_argument("--offline", action="store_true", help="use only cached answers")
    s.add_argument("--hidden", action="store_true", help="do not show the Word window")
    s.set_defaults(fn=cmd_run)
    s = sub.add_parser("report", help="write the report again from the last run and the verdicts")
    s.add_argument("path", nargs="?")
    s.set_defaults(fn=cmd_report)
    s = sub.add_parser("find", help="where a phrase or number is in a cited source, with its page")
    s.add_argument("key")
    s.add_argument("patterns", nargs="+", help="regular expressions, matched without case")
    s.add_argument("--width", type=int, default=160)
    s.add_argument("--max", type=int, default=6)
    s.set_defaults(fn=cmd_find)
    s = sub.add_parser("merge", help="add verdicts from filled-in files to log/checks/verdicts.yaml")
    s.add_argument("files", nargs="+")
    s.set_defaults(fn=cmd_merge)
    a = ap.parse_args(argv)
    sys.stdout.reconfigure(encoding="utf-8")
    try:
        return a.fn(a)
    except FileNotFoundError as e:
        print(f"!! {e}")
        return 2


if __name__ == "__main__":
    sys.exit(main())
