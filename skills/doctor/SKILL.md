---
name: doctor
description: Check that this computer can run the thesis kit (Windows, Python, the Python packages, desktop Microsoft Word, Git) and fix what is missing. Use when a kit command fails with an import or Word error, when a student sets up a new computer, or when asked whether everything is installed. Installs packages only after the student agrees.
---

# Check the machine

The kit's folder is `${CLAUDE_PLUGIN_ROOT}`. Run its scripts with `py` on Windows, never `py -I` (that hides packages installed for the user).

## 1. Run the check

```
py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" doctor
```

Add `--word` to also start Word once in the background and quit it (a few seconds; it never touches the student's open Word windows). Do this when a Word command has failed.

Each line is `[ok]` or `[!!]`. The last line is `DOCTOR: OK` or the number of problems (Git is only a recommendation and does not count).

## 2. Fix each problem

| Problem | What to do |
|---|---|
| A Python package is missing | Show the list and ask the student whether to install it for their user account. Only after a clear yes: `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" doctor --install`. If pywin32 was installed, Word commands need a new terminal or session. |
| matplotlib (optional) is missing | Only the `figures` skill's plots need it. Ask first; after a clear yes: `py "${CLAUDE_PLUGIN_ROOT}/engine/kit.py" doctor --install --figures`. Nothing else in the kit needs it. |
| bibtexparser is version 1 | The kit needs version 2. Ask, then `py -m pip install --user --upgrade "bibtexparser>=2"`. |
| Python is older than 3.11, or `py` is not found | Ask the student to install Python 3.11 or later from python.org (with the `py` launcher), then run the check again. |
| "user site-packages visible" fails | A command was run with `py -I`. Run the kit with plain `py`. |
| Word is not found | Placing text in the report needs desktop Microsoft Word on Windows (Microsoft 365 or Office 2016 or later). Word for the web does not count: it can edit a report between two runs of the kit (the `report` skill), not build one. Sources and drafts work without Word. |
| Word does not start through COM | Ask the student to open Word once by hand (to finish any first-run or licence prompt), close it, then run `doctor --word` again. |
| Not Windows | Only the report module needs Windows. Say so, and go on with the other work. |
| Git is missing | Recommend Git for Windows for version control of the workspace. Not required. |

Never install anything, change system settings or edit the registry without the student's clear yes. Never change a package's files by hand.

## 3. Report

Tell the student, in two or three sentences, what is ready and what is still missing, and which kit features the missing parts block.
