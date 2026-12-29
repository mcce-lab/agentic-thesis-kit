"""The kit's own commands: check the machine, list packs, start a workspace, show its status.

    py engine/kit.py doctor [--install] [--word]
    py engine/kit.py packs
    py engine/kit.py init DIR --pack PACK [--template ID] [--part A|B] [--entry ENTRY]
                              [--member NAME ...] [--supervisor NAME] [--title TEXT]
    py engine/kit.py status [--workspace DIR]
    py engine/kit.py progress [--week YYYY-Www] [--write] [--workspace DIR]
    py engine/kit.py update [--dry-run] [--brief] [--set-version] [--workspace DIR]

`doctor` and `packs` need only the Python standard library, so they run before
anything is installed. `init` never overwrites a file: it creates what is
missing and lists what it kept. `progress` prints one week's facts, each with
its evidence (D42). `update` adds what a newer kit makes to an older workspace,
never overwriting (D44). No command here opens Word except
`doctor --word`, which starts its own Word instance and quits it.
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import importlib
import json
import os
import platform
import shutil
import stat
import subprocess
import sys
from pathlib import Path

ENGINE = Path(__file__).resolve().parent
KIT = ENGINE.parent
PACKS = KIT / "packs"
REQUIREMENTS = ENGINE / "requirements.txt"
REQUIREMENTS_FIGURES = ENGINE / "requirements-figures.txt"

# (import name, pip name, what it is for)
PACKAGES = [
    ("win32com.client", "pywin32", "drives Word through COM"),
    ("psutil", "psutil", "quits only the kit's own Word instance"),
    ("yaml", "PyYAML", "reads thesis.yaml and the pack"),
    ("bibtexparser", "bibtexparser", "reads references.bib; version 2"),
    ("pylatexenc", "pylatexenc", "LaTeX accents in .bib fields"),
    ("pymupdf", "PyMuPDF", "PDF pages to images, text from papers"),
]
# Optional (D55): only the students' figure scripts need them.
FIGURE_PACKAGES = [
    ("matplotlib", "matplotlib", "plots, in the figure scripts"),
    ("numpy", "numpy", "numbers for the plots"),
]
ENTRIES = {
    "nothing": "I have nothing yet",
    "idea": "I have an idea",
    "sources": "I have my sources",
    "report": "I only need to write the report",
    "fix": "I have a report to fix",
}
STAGE_FOR_ENTRY = {"nothing": "ideate", "idea": "proposal", "sources": "literature", "report": "write",
                   "fix": "report"}


def kit_version() -> str:
    try:
        return json.loads((KIT / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))["version"]
    except (OSError, KeyError, ValueError):
        return "unknown"


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


# --------------------------------------------------------------------------
# doctor
# --------------------------------------------------------------------------
def word_version() -> str | None:
    """Word's version from the registry (no Word started), or None."""
    if os.name != "nt":
        return None
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CurVer") as k:
            return winreg.QueryValue(k, None)  # e.g. "Word.Application.16"
    except OSError:
        return None


def try_word() -> str:
    """Start our own Word instance, read its version, quit it."""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    try:
        w = win32com.client.DispatchEx("Word.Application")
        try:
            return f"Word {w.Version} (build {w.Build}) started and quit"
        finally:
            w.Quit(0)
    finally:
        pythoncom.CoUninitialize()


def cmd_doctor(a) -> int:
    rows: list[tuple[str, bool, str]] = []
    rows.append(("Windows", os.name == "nt", platform.platform()))
    ok_py = sys.version_info >= (3, 11)
    rows.append(("Python 3.11 or later", ok_py, f"{sys.version.split()[0]} at {sys.executable}"))
    if sys.flags.isolated or sys.flags.no_user_site:
        rows.append(("user site-packages visible", False,
                     "run the engine with plain `py`, not `py -I` (packages installed with --user are hidden)"))
    missing = []
    for mod, pip_name, why in PACKAGES:
        try:
            m = importlib.import_module(mod)
            ver = getattr(m, "__version__", "") or getattr(m, "VersionBanner", "") or ""
            if mod == "bibtexparser" and not hasattr(m, "parse_file"):
                rows.append((pip_name, False, f"version 1 installed; the kit needs version 2 ({why})"))
                missing.append(pip_name)
                continue
            rows.append((pip_name, True, f"{ver} ({why})".strip()))
        except ImportError:
            rows.append((pip_name, False, f"not installed ({why})"))
            missing.append(pip_name)
    optional = []
    for mod, pip_name, why in FIGURE_PACKAGES:
        try:
            m = importlib.import_module(mod)
            rows.append((f"{pip_name} (optional)", True, f"{getattr(m, '__version__', '')} ({why})"))
        except ImportError:
            rows.append((f"{pip_name} (optional)", False, f"not installed ({why}); only for figures"))
            optional.append(pip_name)
    wv = word_version()
    rows.append(("Microsoft Word (desktop)", wv is not None, wv or "not found in the registry"))
    if a.word and wv and "pywin32" not in missing:
        try:
            rows.append(("Word starts through COM", True, try_word()))
        except Exception as e:  # noqa: BLE001
            rows.append(("Word starts through COM", False, f"{type(e).__name__}: {e}"))
    git = shutil.which("git")
    rows.append(("Git (recommended)", git is not None, git or "not found: install Git for Windows to version the workspace"))

    sys.stdout.reconfigure(encoding="utf-8")
    width = max(len(r[0]) for r in rows)
    for name, ok, detail in rows:
        mark = "ok" if ok else "--" if "(optional)" in name else "!!"
        print(f"  [{mark}] {name:<{width}}  {detail}")
    problems = [r for r in rows if not r[1] and not r[0].startswith("Git") and "(optional)" not in r[0]]
    if optional and a.figures and a.install:
        cmd = [sys.executable, "-m", "pip", "install", "--user", "-r", str(REQUIREMENTS_FIGURES)]
        print(f"\ninstalling the figure packages for this user: {' '.join(optional)}\n  " + " ".join(cmd))
        code = subprocess.call(cmd)
        if code:
            print(f"pip failed (exit {code})")
            return 1
    elif optional:
        print(f"\noptional, for figures only: {' '.join(optional)}; to install them for this user after the "
              f"students agree: `doctor --install --figures`")

    if missing and a.install:
        print(f"\ninstalling for this user: {' '.join(missing)}")
        cmd = [sys.executable, "-m", "pip", "install", "--user", "-r", str(REQUIREMENTS)]
        print("  " + " ".join(cmd))
        code = subprocess.call(cmd)
        if code:
            print(f"pip failed (exit {code})")
            return 1
        if "pywin32" in missing:
            print("pywin32 was just installed: start a new terminal (or session) before using Word.")
        print("run `doctor` again to confirm")
        return 0
    if missing:
        print(f"\nmissing packages: {' '.join(missing)}")
        print(f"to install them for this user: py -m pip install --user -r \"{REQUIREMENTS}\"")
        print("(or run `doctor --install` after the student agrees)")
    print("\nDOCTOR: " + ("OK" if not problems else f"{len(problems)} problem(s)"))
    return 0 if not problems else 1


# --------------------------------------------------------------------------
# packs
# --------------------------------------------------------------------------
def read_yaml(path: Path) -> dict:
    import yaml
    return yaml.safe_load(path.read_text(encoding="utf-8")) or {}


def cmd_packs(a) -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    for d in sorted(PACKS.iterdir()):
        if not (d / "pack.yaml").exists():
            continue
        p = read_yaml(d / "pack.yaml")
        print(f"{p.get('id', d.name)}: {p.get('name', '')}, {p.get('university', '')}")
        default = (p.get("templates") or {}).get("default")
        for t in (p.get("templates") or {}).get("available", []):
            print(f"    template {t['id']}{' (default)' if t['id'] == default else ''}: {t.get('note', '')}")
    return 0


# --------------------------------------------------------------------------
# init
# --------------------------------------------------------------------------
class Writer:
    """Creates files and folders, never overwriting; records what it did."""

    def __init__(self, root: Path):
        self.root = root
        self.made: list[str] = []
        self.kept: list[str] = []

    def rel(self, p: Path) -> str:
        return p.relative_to(self.root).as_posix()

    def folder(self, rel: str) -> Path:
        p = self.root / rel
        if p.exists():
            self.kept.append(rel + "/")
        else:
            p.mkdir(parents=True)
            self.made.append(rel + "/")
        return p

    def text(self, rel: str, content: str) -> Path:
        p = self.root / rel
        if p.exists():
            self.kept.append(rel)
            return p
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(content, encoding="utf-8", newline="\n")
        self.made.append(rel)
        return p

    def copy(self, rel: str, source: Path, want_sha: str, read_only: bool) -> Path:
        p = self.root / rel
        if p.exists():
            self.kept.append(rel)
            return p
        data = source.read_bytes()
        if hashlib.sha256(data).hexdigest() != want_sha:
            raise SystemExit(f"the pack's template {source} does not match its profile's SHA-256; not copying it")
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_bytes(data)
        if read_only:
            os.chmod(p, stat.S_IREAD)
        self.made.append(rel + (" (read-only)" if read_only else ""))
        return p


def thesis_yaml(a, pack: dict, template: str, today: str) -> str:
    q = json.dumps  # a JSON string is a valid YAML scalar, whatever the name holds
    members = "\n".join(f"  - name: {q(m, ensure_ascii=False)}" for m in a.member) if a.member else "  []"
    part = a.part or "A"
    return f"""# The thesis workspace. The kit's skills read this file; change it with care.
kit_version: {kit_version()}       # the kit version that made this workspace
created: {today}
pack: {pack['id']}               # {pack.get('name', '')}
template: {template}       # packs/{pack['id']}/templates/{template}/ in the kit
citation_style: {pack.get('citation_style', 'ieee')}
language: {pack.get('language', 'en')}
title: {q(a.title or "", ensure_ascii=False)}
team:
{members}
supervisor: {q(a.supervisor or "", ensure_ascii=False)}
part: {part}                       # the course part now under way
entry: {a.entry}                  # where the students started: {ENTRIES[a.entry]}
stage: {STAGE_FOR_ENTRY[a.entry]}                 # ideate | proposal | literature | write | report
platform: windows

# Report settings (the supervisor and project layers). Defaults shown.
report:
  keep_tables_whole: true        # a table's caption and rows stay on one page
  figure_width: 0.95             # share of the text width for a figure without its own width
  table_design: null             # null: the template's sample table look
  # A supervisor or project choice, for example:
  # table_design:
  #   style: Grid Table 4 - Accent 1          # a Word built-in table style
  #   options: {{ApplyStyleHeadingRows: true, ApplyStyleFirstColumn: false, ApplyStyleRowBands: true}}
"""


def agents_md(pack: dict, template: str, pack_dir: Path) -> str:
    return f"""# Thesis workspace: brief for agents

This folder is a thesis workspace made with agentic-thesis-kit {kit_version()}.
Program: {pack.get('name', pack['id'])}, {pack.get('university', '')}.
Report template: `{template}` from the kit's `{pack['id']}` pack.
`thesis.yaml` records the choices and the current stage.

## Where things are

| Path | What it holds |
|---|---|
| `thesis.yaml` | pack, template, team, part, stage, report settings |
| `rules/supervisor.md` | the supervisor's rules: ID, rule, the skills it applies to, how it is checked, the record it came from, its status |
| `rules/project.md` | the students' own rules, in the same columns |
| `ideas/` | topic candidates (`candidates.md`: each scored against the pack's topic checks, and the students' choice) and one-page summaries of the shortlist (`ideas/README.md`) |
| `sources/references.bib` | every source the thesis cites, each checked against its registered record |
| `sources/report-references.yaml` | the reference list of a report the students brought, each entry with the record and bib key found for it |
| `sources/catalogue.csv` | every source considered: included, candidate or excluded, with the reason |
| `sources/searches.md` | every literature search: date, words, filters, results |
| `sources/papers/` | legal open-access PDFs of the sources, one folder per subject |
| `notes/` | notes per source: exact numbers and where they are in the PDF (`notes/README.md`); the gap list `gaps.md`; the survey `survey.md` |
| `drafts/` | chapter drafts in Markdown, in the kit's marker format (`drafts/README.md`), and the proposal `proposal.md` (never placed in the report) |
| `drafts/edits/` | the agreed edits to chapters already in the report, one YAML file per round (`/thesis:revise`) |
| `drafts/figures/` | the figures, each with its sidecar `NAME.fig.yaml`: its kind, description, and what it was made from |
| `code/` | the students' code; `code/figures/`, one script per figure and the plotting style `thesis.mplstyle` |
| `data/` | the data, kept out of git; `data/datasets.yaml` lists each dataset's source, licence, files' SHA-256 and whether it holds personal data |
| `experiments/` | the experiment plan `plan.md`, written before the runs, and `runs/`, one read-only folder per run (`experiments/README.md`) |
| `report/thesis.docx` | the report, in the university's Word template |
| `report/template/` | a read-only copy of the template; never change it |
| `report/versions/` | read-only snapshots of the report, listed in `report/VERSIONS.md` |
| `report/web/` | only while a copy of the report is out in Word for the web: the copy, and `out.yaml`, which says when it went out. Until it is back, the kit does not change the report (`/thesis:report`) |
| `log/CHANGELOG.md` | what changed, and when |
| `log/meetings/` | one record per exchange with the supervisor (meeting, email, message, comments, what was sent), and the files the supervisor sent back, read-only (`log/meetings/README.md`) |
| `log/questions.md` | questions for the supervisor: open, asked, answered or dropped |
| `log/progress/` | one progress summary per week, every item with its evidence |
| `log/checks/` | the state of a report when it came in (`<date>-intake-<name>.md`), the before-and-after table of each round of edits (`<date>-edits-<name>.md`), what changed between two versions (`<date>-compare-...md`), what came back from Word for the web (`<date>-web-back-<name>.md`), the reference checks of the report (`<date>-references-<name>.md`: every entry's link and record, every cited sentence) and the verdicts on the cited sentences, kept between checks (`verdicts.yaml`) |
| `.cache/` | text from PDFs, test copies, check reports (not versioned) |

## Rules

1. **The template never changes.** Never open `report/template/` or a snapshot for editing. The kit checks the template's SHA-256 before and after every run.
2. **The report changes only through the kit's Word engine**, which works through Word itself. Never edit a `.docx` file's internals, and never use a library that rewrites `.docx` files.
3. **No invented sources or numbers.** Every citation is a key in `sources/references.bib` whose source was found and checked against its registered record (the kit's `lit.py add` writes the entry). Every number in the text comes from a source note or a recorded run: a result carries its run, `0.94 [RUN: E1/pca f1 mean]`, and result tables come from `experiments.py table`. A result that does not exist yet is `[AUTHORS: ...]`, never a guess. Flag anything not verified. Only legal open-access copies are downloaded.
4. **Rules come in layers:** the template (the pack's profile and guide), the program (the pack's `rules.md`), the supervisor (`rules/supervisor.md`), the project (`rules/project.md`). A later layer narrows an earlier one. Before working, a skill reads the active rules meant for it: `supervisor.py rules --for SKILL`. If a supervisor or project rule would change the template, stop and ask the students.
5. **Chapters in the report belong to Word.** Once a chapter is in the report, change it there: with `/thesis:revise` (edits found, checked and applied in place) or by hand in Word, not by placing a draft again. The students' original files are never changed.
6. **The students send every message.** The kit drafts messages to the supervisor; it never sends one.
7. **Write plainly:** clear English, short sentences, defined terms, exact numbers. No tricks against AI detectors.
8. **Log every change** in `log/CHANGELOG.md` with its date.

## The kit

- In Claude Code: `/thesis:status` (where things stand), `/thesis:ideate` (topic candidates, checked, for the first supervisor meeting), `/thesis:proposal` (the proposal and its first sources), `/thesis:literature` (find, check, file and note sources), `/thesis:audit` (check sources and claims, and the report's references and links), `/thesis:write` (a chapter from sources), `/thesis:report` (place, check, snapshot, PDF), `/thesis:revise` (a report the students already have, and the supervisor's notes on it: its state, live citations and captions, edits in place, what changed), `/thesis:supervisor` (what the supervisor said or sent: records, rules, questions; what to send next), `/thesis:progress` (the week's summary, with evidence), `/thesis:experiments` (the plan, datasets, recorded runs and result tables), `/thesis:figures` (figures made by scripts or drawn, each with its record), `/thesis:doctor` (Word, Python, packages).
- The pack used here, when this workspace was made: `{pack_dir}` (its `rules.md`, and its template's `guide.md` and `profile.yaml`).
"""


CLAUDE_MD = """@AGENTS.md

## Claude Code notes

- The thesis skills (`/thesis:...`) know the engine's commands; use them for report work.
- Use subagents for wide reading (many papers, many files) so the main context stays small.
"""

BIB = """% The thesis bibliography. One entry per source, each checked against the
% source itself (DOI, arXiv ID or URL) before it is cited. No invented entries.
"""

DRAFTS_README = """# Chapter drafts

One Markdown file per chapter, for example `ch1_introduction.md`. The kit places a
draft into the Word report with `/thesis:report`. The format:

```markdown
# Chapter 1: Introduction

<!--
Notes for the authors. Everything up to the line "-->" is skipped.
-->

The text of the chapter starts here. A citation: [@mirsky2018kitsune].
Two citations: [@mirsky2018kitsune], [@meidan2018nbaiot].
A cross-reference to a section: Section [XREF: 1.2]. To a chapter: Chapter [XREF: 2].

## 1.1 A Section Title

A paragraph. As [XREF: Figure 1-1] shows, ...

- A bullet item.

[FIGURE 1-1: file=drafts/figures/overview.png | caption=What the figure shows. | width=0.8]

### 1.1.1 A Subsection

[TABLE 1-1: caption=What the table lists | widths=30,70]
| Column one | Column two |
|---|---|
| a cell | another cell [@meidan2018nbaiot] |
[/TABLE]

[XREF: Table 1-1] lists ...

## Abbreviations used

- IDS: Intrusion Detection System

## Changes

- 2026-01-15: first draft.
```

- `##`, `###` and `####` are section headings at levels 2, 3 and 4. Word numbers them; the numbers in the draft only name them for cross-references.
- Every citation key must be in `sources/references.bib`. Never type a citation number.
- Never type a figure, table, section or chapter number in the text: use `[XREF: ...]`.
- `width=` is a share of the text width; `widths=` are column shares in percent. Both are optional.
- The text ends at `## Abbreviations used`, `## Changes`, `## Notes`, `## Carried forward`,
  `## Promises this chapter makes` or `## References`. The abbreviations are merged into the
  report's list.

`proposal.md` is the thesis proposal (`/thesis:proposal`), in the same format. It is never
placed in the report. Its research questions are labelled RQ1, RQ2, ..., and its
`## References` list is made from the bib by `ideas.py refs drafts/proposal.md --write`.
"""

IDEAS_README = """# Ideas

Topic candidates and their summaries, made with `/thesis:ideate` (the kit's `ideas.py`).

`candidates.md` starts with the domain or interest and the students' choice, holds one
section per candidate, and ends with `## Ranking`. A candidate:

```markdown
## C1. Lightweight intrusion detection on a home gateway

- **Problem:** what goes wrong, and for whom, in one or two sentences.
- **Method:** the method, and why it fits the problem.
- **Data:** the dataset, simulator or hardware, cited: [@garcia2020iot23].
- **Baseline:** what the result is compared with, cited: [@mirsky2018kitsune].
- **Gap:** what recent papers leave open, with its scope, cited.
- **Feasibility:** hardware, data, skills and time.
- **Novelty searches:** `the words of each search`, as lit.py search ran it: what it
  found, and its limits.

| Check | Score | Evidence |
|---|---|---|
| each of the pack's topic checks | met, unclear or not met | the evidence |
```

Each other file, `<title>.md`, is the one-page summary of a shortlisted candidate, for the
first supervisor meeting: the pack's sections, the most cited recent papers on the topic,
and a reference list made by `ideas.py refs FILE --write`.

- Every paper named is in `sources/catalogue.csv` (added with `lit.py add ID --candidate`),
  and every search named is in `sources/searches.md`.
- The kit never says a topic is novel: it says what its searches found, and their limits.
- The students choose the topic; `ideas.py choose C1` records it. `ideas.py check` checks
  everything here and never edits it.
"""

NOTES_README = """# Notes

One note per source, named after its bib key: `notes/mirsky2018kitsune.md`.
Start one with `/thesis:literature` or `lit.py note KEY`. The format:

```markdown
# Kitsune (mirsky2018kitsune)

Y. Mirsky et al., "Kitsune: ...," in Proc. NDSS, 2018.
Page numbers below are the arXiv copy's (1802.09089).

| ID | Fact | Where |
|---|---|---|
| K1 | One fact, with the source's exact numbers: about 1,000 packets per second. | Section V-E, p. 12 |
| K2 | ... | Table 3, p. 9 |

Use for: which chapter and claim. Limits: the data, setting, size and year it holds for.
```

- One fact per row. Keep the source's exact numbers and units; quote exact words in quotation marks.
- Every fact says where it is: section, table or figure, and page. The kit checks each number
  against the source's text.
- IDs never change once a draft or the gap list cites them.

`gaps.md` is the gap list. Each gap is a `##` section that states the gap with its scope
("among the N studies reviewed, none measured X on Y") and cites the facts it rests on as
`key:ID`, for example `mirsky2018kitsune:K4`.
"""

CODE_README = """# Code

The students' code for the experiments (D46). Every run is recorded with this folder's
git commit, so commit before a run that counts: `experiments.py run` notes uncommitted
changes. `figures/` holds one script per figure and `thesis.mplstyle`, the plotting
style made from the pack by `figures.py style` (D51, D52); `figures/drawn/` holds the
editable sources of diagrams drawn by hand.
"""

VERSIONS_MD = """# Report versions

Read-only snapshots of `report/thesis.docx`, made by the kit.

| Version | Date | File | SHA-256 | Note |
|---|---|---|---|---|
"""

GITIGNORE = """# The kit's caches: text from PDFs, test copies, check reports
.cache/

# Data stays out of git (D46): only its register, with each file's SHA-256, is versioned
data/*
!data/datasets.yaml

# Word lock files left while a document is open
~$*

# OS files
Thumbs.db
desktop.ini
.DS_Store
"""


def supervisor_files() -> list[tuple[str, str]]:
    """The supervisor layer's files a workspace starts with (D38-D40)."""
    sys.path.insert(0, str(ENGINE))
    import supervisor
    return [("rules/supervisor.md", supervisor.rules_file_text("S")),
            ("rules/project.md", supervisor.rules_file_text("J")),
            ("log/questions.md", supervisor.QUESTIONS_MD),
            ("log/meetings/README.md", supervisor.MEETINGS_README)]


def experiment_files() -> list[tuple[str, str]]:
    """The experiments' and figures' files a workspace starts with (D46-D48)."""
    sys.path.insert(0, str(ENGINE))
    import experiments
    root = Path(".")
    return [(p.as_posix(), text) for p, text in experiments.make_files(root, {})] + [("code/README.md", CODE_README)]


def cmd_init(a) -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.path.insert(0, str(ENGINE))
    import workspace
    root = Path(a.dir).resolve()
    root.mkdir(parents=True, exist_ok=True)
    if (root / "thesis.yaml").exists():
        print(f"{root / 'thesis.yaml'} exists: this folder is already a workspace. Nothing changed.")
        return 1
    for parent in root.parents:
        if (parent / "thesis.yaml").exists():
            print(f"{parent} above is already a workspace; make the new one somewhere else. Nothing changed.")
            return 1
    pack, pdir = workspace.load_pack(a.pack)
    template = a.template or (pack.get("templates") or {}).get("default")
    prof = workspace.load_profile(pdir, template)
    today = dt.date.today().isoformat()
    w = Writer(root)
    for f in ("ideas", "sources/papers", "notes", "drafts/figures", "drafts/edits", "report/template", "report/versions",
              "rules", "log/meetings", "log/progress", "log/checks", "code/figures", "data", "experiments/runs",
              ".cache"):
        w.folder(f)
    w.copy("report/template/template.docx", prof.template_file, prof.sha256, read_only=True)
    w.copy("report/thesis.docx", prof.template_file, prof.sha256, read_only=False)
    w.text("report/VERSIONS.md", VERSIONS_MD)
    w.text("AGENTS.md", agents_md(pack, template, pdir))
    w.text("CLAUDE.md", CLAUDE_MD)
    for rel, content in supervisor_files() + experiment_files():
        w.text(rel, content)
    w.text("sources/references.bib", BIB)
    w.text("drafts/README.md", DRAFTS_README)
    w.text("notes/README.md", NOTES_README)
    w.text("ideas/README.md", IDEAS_README)
    w.text("log/CHANGELOG.md", f"# Changelog\n\n## {today}\n\n- Workspace created with agentic-thesis-kit "
                               f"{kit_version()} (pack {pack['id']}, template {template}).\n")
    w.text(".gitignore", GITIGNORE)
    w.text("thesis.yaml", thesis_yaml(a, pack, template, today))  # last: its presence marks a finished init
    print(f"workspace: {root}")
    for m in w.made:
        print(f"  made  {m}")
    for k in w.kept:
        print(f"  kept  {k} (already there)")
    print(f"template copy checked: sha256 {prof.sha256[:12]}...")
    return 0


# --------------------------------------------------------------------------
# status
# --------------------------------------------------------------------------
def cmd_status(a) -> int:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.path.insert(0, str(ENGINE))
    import workspace
    proj = workspace.load(Path(a.workspace) if a.workspace else None)
    cfg, paths = proj.config, proj.paths
    print(f"workspace: {proj.root}")
    print(f"pack {cfg['pack']}, template {cfg['template']}, part {cfg.get('part', '?')}, "
          f"stage {cfg.get('stage', '?')}")
    if str(cfg.get("kit_version")) != kit_version():
        print(f"  note: made with kit {cfg.get('kit_version')}, this kit is {kit_version()}; "
              "`kit.py update --dry-run` lists what the newer kit would add (D44)")
    # the template
    for label, p in (("pack template", proj.profile.template_file), ("workspace template copy", paths["template"])):
        if not p.exists():
            print(f"  !! {label} missing: {p}")
        elif sha256(p) != proj.profile.sha256:
            print(f"  !! {label} CHANGED (SHA-256 differs from the profile): restore it before anything else")
        else:
            print(f"  ok {label} unchanged")
    # sources
    n_bib = 0
    if paths["bib"].exists():
        n_bib = sum(1 for ln in paths["bib"].read_text(encoding="utf-8").splitlines() if ln.lstrip().startswith("@"))
    n_pdf = len(list(paths["papers"].rglob("*.pdf"))) if paths["papers"].exists() else 0
    print(f"sources: {n_bib} bib entries, {n_pdf} PDFs")
    if paths["catalogue"].exists():
        import catalogue
        c = catalogue.Catalogue(paths["catalogue"]).count()
        print(f"catalogue: {c['included']} included, {c['candidate']} candidates, {c['excluded']} excluded")
    notes = sorted(p for p in paths["notes"].glob("*.md") if p.stem.lower() not in ("readme", "gaps", "survey")) \
        if paths["notes"].exists() else []
    gaps = paths["notes"] / "gaps.md"
    print(f"notes: {len(notes)}" + (", gap list: notes/gaps.md" if gaps.exists() else ", no gap list yet"))
    # ideas and the proposal
    import ideas
    ws = ideas.Workspace(proj.root, paths, proj.pack)
    for line in ws.status_lines():
        print(line)
    # the supervisor layer and progress
    import supervisor
    sw = supervisor.Workspace(proj.root, paths, cfg, proj.pack, out=lambda *_: None)
    for line in supervisor_status(sw):
        print(line)
    for line in results_status(sw):
        print(line)
    # drafts
    drafts = sorted(p for p in paths["drafts"].glob("*.md") if p.name.lower() != "readme.md") \
        if paths["drafts"].exists() else []
    print(f"drafts: {', '.join(p.name for p in drafts) or 'none'}")
    # report
    rep = paths["report"]
    if rep.exists():
        when = dt.datetime.fromtimestamp(rep.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
        print(f"report: {rep.name}, last saved {when}")
        if sha256(rep) == proj.profile.sha256:
            print("  note: it is still the empty template" + (
                "; take the students' report in with the `revise` skill (word.py intake FILE)"
                if cfg.get("entry") == "fix" else ""))
        out = workspace.web_copy(proj)
        if out:
            print(f"  note: a copy is out in Word for the web since {out.get('date')} (from {out.get('base')}); the "
                  "report is not changed here until it is back (word.py web-back FILE)")
        intakes = sorted(paths["checks"].glob("*-intake-*.md")) if paths["checks"].exists() else []
        if intakes:
            print(f"last intake: {intakes[-1].name} (what the report needed when it was read, in order)")
        rounds = sorted(paths["checks"].glob("*-edits-*.md")) if paths["checks"].exists() else []
        if rounds:
            print(f"rounds of edits: {len(rounds)}, last: {rounds[-1].name}")
    locks = list(rep.parent.glob("~$*")) if rep.parent.exists() else []
    if locks:
        print(f"  note: lock file {locks[0].name}: the report may be open in Word")
    log = paths["versions_log"]
    if log.exists():
        rows = [ln for ln in log.read_text(encoding="utf-8").splitlines() if ln.startswith("| v")]
        last = ""
        if rows:
            cells = [c.strip() for c in rows[-1].strip().strip("|").split("|")]
            # Version | Date | File | SHA-256 | Note
            last = f", last: {cells[0]} of {cells[1]}" + (f" ({cells[4]})" if len(cells) > 4 and cells[4] else "")
        print(f"snapshots: {len(rows)}{last}")
    check_dir = paths["cache"] / "checks"
    for kind in ("audit", "xrefs"):
        found = sorted(check_dir.glob(f"{kind}_*.txt"), key=lambda p: p.stat().st_mtime) if check_dir.exists() else []
        if found:
            res = next((ln.strip() for ln in reversed(found[-1].read_text(encoding="utf-8").splitlines())
                        if "RESULT" in ln), "?")
            print(f"last {kind}: {found[-1].name}: {res}")
    for line in reference_check_status(proj.root, paths):
        print(line)
    return 0


def reference_check_status(root: Path, paths: dict) -> list[str]:
    """The last reference check (refcheck.py): its result, and whether the report it
    checked changed since."""
    import re
    checks = paths.get("checks")
    found = sorted(checks.glob("*-references-*.md")) if checks and checks.exists() else []
    if not found:
        return []
    last = found[-1]
    text = last.read_text(encoding="utf-8")
    res = next((ln.strip() for ln in reversed(text.splitlines()) if ln.startswith("RESULT")), "?")
    out = [f"last reference check: {last.name}: {res}"]
    m = re.search(r"\*\*Report:\*\* `([^`]+)`, SHA-256 `([0-9a-f]+)", text)
    if m:
        import workspace
        checked = root / m.group(1)
        if checked.exists() and not workspace.sha256(checked).startswith(m.group(2)):
            out.append(f"  note: {m.group(1)} changed since that check; run it again before the report is sent "
                       "(the audit skill, check 6)")
    return out


def supervisor_status(sw) -> list[str]:
    out = []
    recs = sw.records()
    if recs:
        last = max(recs, key=lambda r: (r.date or dt.date.min, r.name))
        out.append(f"supervisor: {len(recs)} record{'s' if len(recs) != 1 else ''}, last {last.date} "
                   f"({last.get('Channel') or '?'}): {last.title}")
    else:
        out.append("supervisor: no records yet (log/meetings/)")
    rules = sw.all_rules()
    active = [r for r in rules if r.active]
    people = sum(1 for r in active if "people" in r.checks)
    out.append(f"rules: {len(active)} active ({people} checked by people), {len(rules) - len(active)} replaced "
               "or withdrawn")
    for f in (sw.supervisor, sw.project):
        if f.path.exists() and not f.is_current():
            out.append(f"  note: {sw.rel(f.path)} has the old columns; `kit.py update` adds the new ones")
    notes = sw.settings_notes(active)
    for n in notes:
        out.append(f"  !! {n}")
    qs, acts = sw.open_items()
    out.append(f"questions: {len(qs)} open or asked; actions not done: {len(acts)}")
    if not sw.questions.path.exists():
        out.append("  note: no log/questions.md; `kit.py update` adds it")
    prog = sw.progress_files()
    out.append(f"progress: {len(prog)} weekly summar{'y' if len(prog) == 1 else 'ies'}"
               + (f", last {prog[-1].stem}" if prog else ""))
    return out


def results_status(sw) -> list[str]:
    """The experiments and figures, for status (D47-D51)."""
    import experiments
    import figures
    out = []
    ex = experiments.Experiments(sw)
    plan, runs = ex.plan(), ex.runs()
    if not ex.plan_path.exists():
        out.append("experiments: no plan file; `kit.py update` adds experiments/plan.md")
    else:
        counted = sum(r.counted for r in runs)
        failed = sum(r.status != "ok" for r in runs)
        excluded = sum(bool(r.excluded) for r in runs)
        out.append(f"experiments: {len(plan)} planned, {len(runs)} run(s): {counted} counted, {failed} failed or "
                   f"stopped, {excluded} excluded; {len(ex.datasets())} dataset(s) registered")
        waiting = [e.eid for e in plan if not [r for r in runs if r.experiment == e.eid and r.counted]]
        if waiting:
            out.append(f"  planned with no counted run yet: {', '.join(waiting)}")
    fg = figures.Figures(sw)
    pics = fg.pictures()
    stale = [p.name for p in pics if (s := fg.read_sidecar(p)) is not None and fg.stale(p, s)]
    bare = [p.name for p in pics if fg.read_sidecar(p) is None]
    out.append(f"figures: {len(pics)} in {sw.rel(fg.dir)}" + (f"; stale: {', '.join(stale)}" if stale else "")
               + (f"; no sidecar: {', '.join(bare)}" if bare else ""))
    return out


def cmd_checklist(a) -> int:
    """What the template asks of a chapter, point by point, to go through it with."""
    import workspace
    profile = workspace.load(Path(a.path)).profile
    chapters = {str(c["number"]): (f"Chapter {c['number']}, {c['title']}", c) for c in profile.get("chapters", [])}
    front = {k: (v["title"], v) for k, v in (profile.get("front_matter") or {}).items()}
    which = str(a.chapter).lower()
    if which == "all":
        wanted = [*chapters.values(), *front.values()]
    elif which in chapters or which in front:
        wanted = [(chapters | front)[which]]
    else:
        print(f"nothing called {a.chapter!r}; there are {', '.join([*chapters, *front])}, or all")
        return 1
    for title, c in wanted:
        print(f"{title}: what the template {profile.id} asks")
        for n, ask in enumerate(c.get("asks") or ["(the profile lists nothing)"], 1):
            print(f"  [ ] {n}. {ask}")
        if c.get("sections"):
            print(f"  Its sections in the template: {'; '.join(c['sections'])}")
        print()
    print("Answer each point yes, no, or not applicable, with the place in the text that shows it.")
    return 0


def open_supervisor(a):
    sys.stdout.reconfigure(encoding="utf-8")
    sys.path.insert(0, str(ENGINE))
    import supervisor
    return supervisor.open_workspace(Path(a.workspace) if a.workspace else None)


def cmd_progress(a) -> int:
    try:
        sw = open_supervisor(a)
        return sw.progress(a.week, a.write)
    except (ValueError, FileNotFoundError) as e:
        print(f"!! {e}")
        return 2


def cmd_update(a) -> int:
    """Bring a workspace made by an older kit up to date (D44): add what is missing,
    add the rules' new columns keeping every row, and nothing else."""
    sw = open_supervisor(a)
    import supervisor
    import workspace
    root, cfg = sw.root, sw.config
    plan: list[tuple[str, object]] = []          # (what it does, how)
    for rel in ("ideas", "drafts/edits", "log/meetings", "log/progress", "log/checks", "rules", "code/figures", "data",
                "experiments/runs"):
        if not (root / rel).exists():
            plan.append((f"make {rel}/", lambda rel=rel: (root / rel).mkdir(parents=True, exist_ok=True)))
    texts = supervisor_files() + experiment_files() + [("ideas/README.md", IDEAS_README), ("notes/README.md", NOTES_README),
                                  ("drafts/README.md", DRAFTS_README)]
    for rel, content in texts:
        if not (root / rel).exists():
            def make(rel=rel, content=content):
                (root / rel).parent.mkdir(parents=True, exist_ok=True)
                (root / rel).write_text(content, encoding="utf-8", newline="\n")
            plan.append((f"add {rel}", make))
    gi = root / ".gitignore"
    if not gi.exists() or "data/*" not in gi.read_text(encoding="utf-8"):
        def ignore_data():
            old = gi.read_text(encoding="utf-8") if gi.exists() else ""
            gi.write_text(old.rstrip("\n") + ("\n\n" if old.strip() else "")
                          + "# Data stays out of git (D46): only its register is versioned\ndata/*\n"
                            "!data/datasets.yaml\n", encoding="utf-8", newline="\n")
        plan.append(("keep data/ out of git in .gitignore (all but data/datasets.yaml)", ignore_data))
    for f in (sw.supervisor, sw.project):
        if f.path.exists() and not f.is_current():
            n = len(f.read())
            plan.append((f"add the columns Applies to, Check and Status to {sw.rel(f.path)}, keeping its {n} "
                         f"row{'s' if n != 1 else ''} (Applies to: all; Check: people; Status: active)",
                         lambda f=f: f.write(f.read())))
    if a.brief:
        pack, pdir = workspace.load_pack(cfg["pack"], root)

        def brief():
            old = root / "AGENTS.md"
            if old.exists():
                bak = root / ".cache" / f"AGENTS.md.{dt.date.today().isoformat()}.bak"
                bak.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(old, bak)
            old.write_text(agents_md(pack, cfg["template"], pdir), encoding="utf-8", newline="\n")
        plan.append(("rewrite AGENTS.md from this kit (the old one is saved in .cache/)", brief))
    if a.set_version and str(cfg.get("kit_version")) != kit_version():
        def setv():
            y = root / "thesis.yaml"
            text = y.read_text(encoding="utf-8")
            import re
            text = re.sub(r"(?m)^kit_version:\s*\S+", f"kit_version: {kit_version()}", text, count=1)
            y.write_text(text, encoding="utf-8", newline="\n")
        plan.append((f"set kit_version to {kit_version()} in thesis.yaml (was {cfg.get('kit_version')})", setv))
    print(f"workspace: {root} (made with kit {cfg.get('kit_version')}, this kit is {kit_version()})")
    brief_file = root / "AGENTS.md"
    if not a.brief and brief_file.exists() and "/thesis:revise" not in brief_file.read_text(encoding="utf-8"):
        print("  note: AGENTS.md (the brief for agents) predates this kit's skills; `--brief` rewrites it "
              "(the old one is saved in .cache/)")
    if not plan:
        print("nothing to add: the workspace has everything this kit makes")
        return 0
    for what, fn in plan:
        if a.dry_run:
            print(f"  would {what}")
        else:
            fn()
            print(f"  {what}")
    if not a.dry_run:
        sw.log(f"Workspace updated with kit {kit_version()} (kit.py update): " + "; ".join(w for w, _ in plan) + ".")
    return 0


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("doctor", help="check Windows, Python, packages, Word and Git")
    s.add_argument("--install", action="store_true", help="install missing packages for this user (ask first)")
    s.add_argument("--word", action="store_true", help="also start and quit a Word instance of our own")
    s.add_argument("--figures", action="store_true",
                   help="with --install, also install the optional figure packages (matplotlib, numpy)")
    s.set_defaults(fn=cmd_doctor)
    sub.add_parser("packs", help="list the kit's packs and templates").set_defaults(fn=cmd_packs)
    s = sub.add_parser("init", help="create a thesis workspace (never overwrites)")
    s.add_argument("dir")
    s.add_argument("--pack", required=True)
    s.add_argument("--template")
    s.add_argument("--part", choices=["A", "B"])
    s.add_argument("--entry", choices=list(ENTRIES), default="nothing")
    s.add_argument("--member", action="append", default=[], help="a team member's name (repeat)")
    s.add_argument("--supervisor", help="the supervisor's name (optional; stays in the workspace)")
    s.add_argument("--title", help="the working title, if there is one")
    s.set_defaults(fn=cmd_init)
    s = sub.add_parser("status", help="where the workspace stands")
    s.add_argument("--workspace")
    s.set_defaults(fn=cmd_status)
    s = sub.add_parser("checklist", help="what the template asks of a chapter, point by point")
    s.add_argument("--chapter", required=True, metavar="N|abstract|abbreviations|appendices|all")
    s.add_argument("--path", default=".", help="the workspace (default: here)")
    s.set_defaults(fn=cmd_checklist)
    s = sub.add_parser("progress", help="one week's facts, each with its evidence (D42)")
    s.add_argument("--week", help="like 2026-W49 (default: this week)")
    s.add_argument("--write", action="store_true", help="make log/progress/WEEK.md's skeleton (never overwrites)")
    s.add_argument("--workspace")
    s.set_defaults(fn=cmd_progress)
    s = sub.add_parser("update", help="add what this kit makes to an older workspace (never overwrites)")
    s.add_argument("--dry-run", action="store_true", help="only list what it would do")
    s.add_argument("--brief", action="store_true", help="also rewrite AGENTS.md (the old one goes to .cache/)")
    s.add_argument("--set-version", action="store_true", help="also set kit_version in thesis.yaml")
    s.add_argument("--workspace")
    s.set_defaults(fn=cmd_update)
    a = ap.parse_args()
    return a.fn(a)


if __name__ == "__main__":
    sys.exit(main())
