# Contributing to agentic-thesis-kit

Contributions are welcome: a pack for another program or university, bug fixes, tests, documentation, accessibility improvements, and support for other agents. You do not need a coding agent to contribute. Everyone taking part follows the [Code of Conduct](https://github.com/mcce-lab/.github/blob/main/CODE_OF_CONDUCT.md).

## Before you start

- Search the existing [issues](https://github.com/mcce-lab/agentic-thesis-kit/issues) and [pull requests](https://github.com/mcce-lab/agentic-thesis-kit/pulls) before opening a new one.
- Use the issue forms for bugs, feature requests and new packs. For a question about using the kit, open a blank issue with the skill, the command and what you expected.
- Discuss a new skill, a new pack or a change to a file format in an issue before building it. Small fixes and documentation improvements can go straight to a pull request.
- Report vulnerabilities privately, as the [security policy](https://github.com/mcce-lab/.github/blob/main/SECURITY.md) describes. Report conduct concerns privately, through the contact in the Code of Conduct.

## Keep it public and impersonal

This repository is public, and the kit never holds a student's data.

- Never add content from a real thesis: its topic, title, names, student IDs, supervisor or committee, sources, notes, drafts or logs. Examples and tests use the fictional [demo thesis](examples/demo-thesis/).
- Never paste a workspace, a report or a log from a real thesis into an issue or a pull request. Reproduce the problem on the demo thesis, or on a new workspace with made-up content.
- Code brought in from elsewhere is copied file by file and cleaned, never forked with its history, and only when its licence allows it.

The maintainer runs a leak check on every commit before it is merged. It reads a private list of terms that is not in the repository, so contributors do not run it.

## Set up locally

You need Windows, desktop Microsoft Word, Python 3.11 or later (with the `py` launcher), Git and Claude Code. Fork the repository, clone your fork, then:

```powershell
py -m pip install --user -r engine/requirements.txt
py -m pip install --user -r engine/requirements-figures.txt
```

The second line is only needed to work on figures. To try your clone as a plugin, add it as a local marketplace:

```powershell
claude plugin marketplace add .
claude plugin install thesis@agentic-thesis-kit
```

Run the engine with plain `py`, not `py -I`: isolated mode hides the user's site-packages, where pywin32 is installed. On Windows, the `python3` alias can be broken; use `py`.

## Project rules

Read [AGENTS.md](AGENTS.md) first: the same rules apply whether you write the change yourself or with an agent. In short:

- **University specifics go in a pack.** A style name, a chapter title, a caption format, a deliverable or a grading rule belongs in `packs/<pack>/`, never in a skill or in the engine.
- **Word changes only through Word.** The report engine changes documents through Word's object model. It never edits a `.docx` file's internals, and it never changes a template.
- **Skills follow the [Agent Skills](https://agentskills.io) format** (`SKILL.md` with `name` and `description`), so any agent can use them. Claude Code hooks are an optional layer.
- **Write plainly.** Clear English, short sentences, defined terms. A skill is a list of instructions a model follows, so every step must be checkable.
- **Log every change** in [CHANGELOG.md](CHANGELOG.md), under `[Unreleased]`, and record every settled design decision in [docs/decisions.md](docs/decisions.md) with its date and reason.

## Add a pack

A pack holds everything that belongs to one program or university. Follow the layout of [packs/liu-mcce/](packs/liu-mcce/) and its README:

- `pack.yaml`: the program, its parts, deliverables, grading and chapters, with the public source each fact was read from and when;
- `rules.md`: the template's and the program's rules, each with an ID and a source;
- `templates/<id>/`: the university's Word template, unchanged, with its `profile.yaml` (styles, captions, chapters, page setup and the file's SHA-256) and `guide.md`.

Include a template only if the university publishes it or allows it to be shared, and say where it comes from in the pack's README. Templates belong to their universities and are not covered by the kit's licence, as [NOTICE](NOTICE) says. The template must pass the engine's self-test:

```powershell
py engine/selftest.py --pack <pack> --template <id> --hidden
```

## Check your change

Run the checks that apply, and include their results in your pull request:

| Change | Checks |
|---|---|
| Any change | `py -m unittest discover -s engine/tests` |
| The plugin's layout, a skill's front matter or the hook | `claude plugin validate .` |
| The Word engine, a template profile or a pack's template | `py engine/selftest.py --hidden` (up to an hour; `--only 5,13` runs those groups; Word must be installed) |
| A skill's behaviour | the skill run on a new workspace, or on a copy of the demo thesis, with the engine checks it ends with |
| Documentation or community files only | accuracy, local links and syntax |

Add a focused unit test for a behaviour fix where you can; the tests need no network. Report a failed or skipped check with its reason and output. Do not describe a check as passing if it was not run.

## Submit a pull request

1. Create a focused branch from `main` in your fork.
2. Keep the change to one problem. Update the documentation and the changelog when behaviour changes.
3. Fill in the pull request template: the problem, the result, the linked issue and the checks. Use `Closes #123` only when the change resolves that issue.
4. Respond to review. The maintainer reviews the scope, correctness, privacy and compatibility with existing workspaces before merging. Review and release times vary.

Agent-assisted contributions follow the same review and testing expectations. You are responsible for understanding the change and for checking what an agent generated, including every claim, citation and number.

By contributing, you agree that your contributions are licensed under the repository's [Apache License 2.0](LICENSE). Only submit material you have the right to contribute.
