"""Find and load a student's workspace, its pack and its template profile.

Everything the engine needs to know about a university (style names, caption
formats, chapter titles, the template's hash) comes from the pack's profile,
never from code. Everything about one thesis (paths, the citation style, the
report settings) comes from the workspace's `thesis.yaml`.

    proj = workspace.load()                       # the workspace around the current folder
    proj = workspace.load(Path("C:/thesis"))      # a given workspace
    proj = workspace.for_pack("liu-mcce")         # no workspace: the self-test

Built-in Word styles are named "builtin:<name>" in a profile and found by
Word's built-in style constant (WdBuiltinStyle), so the engine works in any
Word display language. The template's own styles are found by name.
"""
from __future__ import annotations

import hashlib
import json
import tempfile
from dataclasses import dataclass, field
from pathlib import Path

import yaml

ENGINE = Path(__file__).resolve().parent
KIT = ENGINE.parent
KIT_PACKS = KIT / "packs"
WORKSPACE_FILE = "thesis.yaml"

# Word's built-in style constants (WdBuiltinStyle). Heading n is -(n+1); TOC n is -(n+19).
BUILTIN_STYLES = {"Normal": -1, "Caption": -35, "Table of Figures": -36, "Title": -63, "Subtitle": -75,
                  "Bibliography": -266}
BUILTIN_STYLES.update({f"Heading {n}": -(n + 1) for n in range(1, 10)})
BUILTIN_STYLES.update({f"TOC {n}": -(n + 19) for n in range(1, 10)})

# Paths inside a workspace, relative to its root. thesis.yaml may override any of them.
DEFAULT_PATHS = {
    "report": "report/thesis.docx",
    "template": "report/template/template.docx",
    "snapshots": "report/versions",
    "versions_log": "report/VERSIONS.md",
    "bib": "sources/references.bib",
    "papers": "sources/papers",
    "papers_text": ".cache/papers_text",
    "catalogue": "sources/catalogue.csv",
    "searches": "sources/searches.md",
    "report_references": "sources/report-references.yaml",
    "notes": "notes",
    "ideas": "ideas",
    "drafts": "drafts",
    "figures": "drafts/figures",
    "code": "code",
    "figure_code": "code/figures",
    "data": "data",
    "datasets": "data/datasets.yaml",
    "experiments": "experiments",
    "plan": "experiments/plan.md",
    "runs": "experiments/runs",
    "rules": "rules",
    "log": "log",
    "meetings": "log/meetings",
    "questions": "log/questions.md",
    "progress": "log/progress",
    "checks": "log/checks",
    "verdicts": "log/checks/verdicts.yaml",
    "cache": ".cache",
}
# Report settings a workspace may set (the project and supervisor layers, design.md section 6).
DEFAULT_REPORT = {
    "keep_tables_whole": True,   # caption keeps with its table, rows never break, rows keep together
    "table_design": None,        # None: the template's sample table look; or {style: NAME, options: {...}}
    "figure_width": 0.95,        # share of the text width for a figure without its own width
    "figure_palette": None,      # None: the kit's colour-blind-safe palette; or a list of colours (D52)
}


def kit_version() -> str:
    try:
        return json.loads((KIT / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))["version"]
    except (OSError, KeyError, ValueError):
        return "unknown"


def sha256(path: Path | str) -> str:
    """Hash a file. Python opens files with full sharing on Windows, so this also
    works while Word has the file open (PowerShell's Get-FileHash does not)."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1 << 20), b""):
            h.update(block)
    return h.hexdigest()


def base_name(style_name: str) -> str:
    """'Title,1st_page_Title' -> 'Title' (Word shows a style's aliases after a comma)."""
    return style_name.split(",")[0].strip()


class ProfileError(RuntimeError):
    """The workspace, pack or profile is missing something the engine needs."""


# --------------------------------------------------------------------------
# The template profile
# --------------------------------------------------------------------------
@dataclass
class Profile:
    data: dict
    folder: Path

    @property
    def id(self) -> str:
        return self.data["id"]

    @property
    def template_file(self) -> Path:
        return self.folder / self.data.get("file", "template.docx")

    @property
    def sha256(self) -> str:
        return self.data["sha256"]

    def get(self, dotted: str, default=None):
        cur = self.data
        for part in dotted.split("."):
            if not isinstance(cur, dict) or part not in cur:
                return default
            cur = cur[part]
        return cur

    def need(self, dotted: str):
        v = self.get(dotted)
        if v is None:
            raise ProfileError(f"profile {self.id} has no '{dotted}'")
        return v

    # A style reference as Word accepts it when setting a style: the built-in
    # constant (an int) or the template style's name.
    @staticmethod
    def ref(spec: str):
        if spec.startswith("builtin:"):
            name = spec[len("builtin:"):].strip()
            if name not in BUILTIN_STYLES:
                raise ProfileError(f"unknown built-in style {name!r}")
            return BUILTIN_STYLES[name]
        return spec

    def style_ref(self, role: str):
        """`role` is a key under `styles:` (body, figure, ...) or 'headings.N' (1-based)."""
        return self.ref(self._spec(role))

    def _spec(self, role: str) -> str:
        if "." in role:
            group, n = role.split(".")
            return self.need(f"styles.{group}")[int(n) - 1]
        return self.need(f"styles.{role}")

    def resolve(self, doc) -> "Styles":
        """The display name (base name, no aliases) of every style the profile names,
        as this Word shows it. Built-in styles are looked up by their constants."""
        cache: dict[str, str] = {}

        def name(spec: str) -> str:
            if spec not in cache:
                r = self.ref(spec)
                cache[spec] = base_name(doc.Styles(r).NameLocal) if isinstance(r, int) else spec
            return cache[spec]

        st = self.need("styles")
        return Styles(
            normal=name(st["normal"]), body=name(st["body"]), bullet=name(st["bullet"]),
            headings=[name(s) for s in st["headings"]],
            appendix_headings=[name(s) for s in st.get("appendix_headings", [])],
            unnumbered_title=name(st["unnumbered_title"]), figure=name(st["figure"]),
            figure_caption=name(st["figure_caption"]), table_caption=name(st["table_caption"]),
            appendix_table_caption=name(st["appendix_table_caption"]) if st.get("appendix_table_caption") else None,
            table_header=name(st["table_header"]), table_cell=name(st["table_cell"]),
            reference=name(st["reference"]),
            title_page={name(s) for s in st.get("title_page", [])},
            generated={name(s) for s in st.get("generated", [])},
            justified={name(s) for s in st.get("justified", [])},
            never={name(k): v for k, v in (st.get("never") or {}).items()},
        )


@dataclass
class Styles:
    """Style display names for one open document (see Profile.resolve)."""
    normal: str
    body: str
    bullet: str
    headings: list[str]
    appendix_headings: list[str]
    unnumbered_title: str
    figure: str
    figure_caption: str
    table_caption: str
    appendix_table_caption: str | None
    table_header: str
    table_cell: str
    reference: str
    title_page: set[str] = field(default_factory=set)
    generated: set[str] = field(default_factory=set)
    justified: set[str] = field(default_factory=set)
    never: dict[str, str] = field(default_factory=dict)

    @property
    def captions(self) -> set[str]:
        return {s for s in (self.figure_caption, self.table_caption, self.appendix_table_caption) if s}

    def heading_level(self, style: str) -> int | None:
        """1-4 for chapter headings; appendix headings count from 1 as well."""
        if style in self.headings:
            return self.headings.index(style) + 1
        if style in self.appendix_headings:
            return self.appendix_headings.index(style) + 1
        return None

    @property
    def allowed(self) -> set[str]:
        """Styles new text may use anywhere outside the title page."""
        out = {self.body, self.bullet, self.unnumbered_title, self.figure, self.figure_caption,
               self.table_caption, self.table_header, self.table_cell, self.reference}
        out |= set(self.headings) | set(self.appendix_headings)
        if self.appendix_table_caption:
            out.add(self.appendix_table_caption)
        return out


# --------------------------------------------------------------------------
# Packs and workspaces
# --------------------------------------------------------------------------
def _read_yaml(path: Path) -> dict:
    try:
        data = yaml.safe_load(path.read_text(encoding="utf-8"))
    except FileNotFoundError as e:
        raise ProfileError(f"missing file: {path}") from e
    if not isinstance(data, dict):
        raise ProfileError(f"{path} is not a YAML mapping")
    return data


def pack_folder(pack_id: str, workspace_root: Path | None = None) -> Path:
    """A pack in the workspace's own packs/ folder wins over the kit's."""
    candidates = ([workspace_root / "packs" / pack_id] if workspace_root else []) + [KIT_PACKS / pack_id]
    for c in candidates:
        if (c / "pack.yaml").exists():
            return c
    raise ProfileError(f"pack {pack_id!r} not found (looked in: {', '.join(str(c) for c in candidates)})")


def load_pack(pack_id: str, workspace_root: Path | None = None) -> tuple[dict, Path]:
    folder = pack_folder(pack_id, workspace_root)
    return _read_yaml(folder / "pack.yaml"), folder


def load_profile(pack_folder_: Path, template_id: str) -> Profile:
    folder = pack_folder_ / "templates" / template_id
    prof = Profile(_read_yaml(folder / "profile.yaml"), folder)
    if prof.id != template_id:
        raise ProfileError(f"{folder / 'profile.yaml'} has id {prof.id!r}, expected {template_id!r}")
    return prof


def find_root(start: Path | None = None) -> Path:
    """The nearest folder at or above `start` that holds thesis.yaml."""
    here = (start or Path.cwd()).resolve()
    for d in [here, *here.parents]:
        if (d / WORKSPACE_FILE).exists():
            return d
    raise ProfileError(f"no {WORKSPACE_FILE} in {here} or above: run this inside a thesis workspace "
                       "(the `start` skill creates one)")


def file_arg(path: Path | str, root: Path) -> Path:
    """A file or folder named on the command line. A relative path is read from the current
    folder; if nothing is there, from the workspace's root, so that `drafts/ch1.md` works
    from any folder inside the workspace (an agent's shell can be left in `notes/`)."""
    p = Path(path)
    if p.is_absolute() or p.exists():
        return p
    alt = Path(root) / p
    return alt if alt.exists() else p


@dataclass
class Project:
    """One workspace (or, for the self-test, a pack with no workspace)."""
    root: Path | None
    config: dict
    pack: dict
    pack_dir: Path
    profile: Profile
    paths: dict[str, Path]
    report: dict
    _styles: dict = field(default_factory=dict, repr=False)
    _bib: dict | None = field(default=None, repr=False)

    def styles(self, doc) -> Styles:
        """The profile's styles resolved in this document (cached per document)."""
        key = doc.FullName
        if key not in self._styles:
            self._styles[key] = self.profile.resolve(doc)
        return self._styles[key]

    def bib(self) -> dict:
        """The workspace's bibliography, {key: entry} (read once)."""
        if self._bib is None:
            import bib as bibmod
            self._bib = bibmod.load(self.paths["bib"])
        return self._bib

    @property
    def citation_style(self) -> str:
        return self.config.get("citation_style") or self.pack.get("citation_style") or "ieee"

    @property
    def test_dir(self) -> Path:
        return self.paths["cache"] / "word-tests"

    def protected(self) -> list[Path]:
        """Files and folders that must never be opened for editing or saved over."""
        out = [self.profile.template_file, self.paths["template"], self.paths["snapshots"]]
        return [p.resolve() for p in out]

    def is_protected(self, path: Path | str) -> bool:
        p = Path(path).resolve()
        for q in self.protected():
            if p == q or q in p.parents:
                return True
        return False


def web_folder(proj: Project) -> Path:
    """Where a copy for Word for the web is made: `web/`, next to the report (D70)."""
    return proj.paths["report"].parent / "web"


def web_record(proj: Project) -> Path:
    return web_folder(proj) / "out.yaml"


def web_copy(proj: Project) -> dict:
    """What `word.py web-out` noted about the copy that is out: its date, the snapshot it was
    made from and that file's SHA-256. {} when none is out."""
    f = web_record(proj)
    return _read_yaml(f) if f.exists() else {}


def load(root: Path | None = None) -> Project:
    root = find_root(root)
    config = _read_yaml(root / WORKSPACE_FILE)
    for key in ("pack", "template"):
        if not config.get(key):
            raise ProfileError(f"{root / WORKSPACE_FILE} has no '{key}'")
    pack, pdir = load_pack(config["pack"], root)
    profile = load_profile(pdir, config["template"])
    paths = {k: (root / v).resolve() for k, v in {**DEFAULT_PATHS, **(config.get("paths") or {})}.items()}
    report = {**DEFAULT_REPORT, **(config.get("report") or {})}
    return Project(root, config, pack, pdir, profile, paths, report)


def for_pack(pack_id: str, template_id: str | None = None, bib: Path | None = None) -> Project:
    """A project with no workspace, for the self-test: work files go to a temp folder
    and the reference "workspace template" is the pack's own file."""
    pack, pdir = load_pack(pack_id)
    template_id = template_id or (pack.get("templates") or {}).get("default")
    if not template_id:
        raise ProfileError(f"pack {pack_id} names no default template")
    profile = load_profile(pdir, template_id)
    cache = Path(tempfile.gettempdir()) / "agentic-thesis-kit" / f"selftest-{pack_id}-{template_id}"
    paths = {
        "report": cache / "thesis.docx",
        "template": profile.template_file.resolve(),
        "snapshots": cache / "versions",
        "versions_log": cache / "VERSIONS.md",
        "bib": (bib or ENGINE / "tests" / "selftest.bib").resolve(),
        "cache": cache,
        "drafts": cache, "figures": cache, "papers": cache, "papers_text": cache, "rules": cache, "log": cache,
        "report_references": cache / "report-references.yaml", "checks": cache / "checks",
        "catalogue": cache / "catalogue.csv", "searches": cache / "searches.md", "notes": cache,
    }
    config = {"pack": pack_id, "template": template_id, "citation_style": pack.get("citation_style", "ieee")}
    return Project(None, config, pack, pdir, profile, paths, dict(DEFAULT_REPORT))
