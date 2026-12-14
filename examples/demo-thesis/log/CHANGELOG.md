# Changelog

## 2026-12-06

- Record of the exchange of 2026-12-06 (meeting): `log/meetings/2026-12-06-first-meeting.md`.
- Question Q1 added (`log/questions.md`): Must the first detector be tested on both datasets in Part A, or is one enough?
- Rule S1 added (`rules/supervisor.md`), from 2026-12-06-first-meeting: Every number in the text comes with its source, and the source's note says where it is.
- Rule S2 added (`rules/supervisor.md`), from 2026-12-06-first-meeting: Figures are drawn for the thesis; none is copied from a paper.
- Rule S3 added (`rules/supervisor.md`), from 2026-12-06-first-meeting: Chapter 1 stays within eight pages.
- Record of the exchange of 2026-12-06 (sent): `log/meetings/2026-12-06-proposal-sent.md`.
- Question Q2 added (`log/questions.md`): Should the tables use a design other than the template's sample table?
- Question Q1 asked in 2026-12-06-proposal-sent.
- Question Q2 asked in 2026-12-06-proposal-sent.

## 2026-12-07

- Record of the exchange of 2026-12-07 (email): `log/meetings/2026-12-07-comments-on-the-proposal.md`.
- Rule S4 added (`rules/supervisor.md`), from 2026-12-07-comments-on-the-proposal: Part A trains and tests the first detector on one dataset; Part B measures it on both.
- Rule S5 added (`rules/supervisor.md`), from 2026-12-07-comments-on-the-proposal: Every table uses Word's Grid Table 4 - Accent 1 design, the same on every table.
- Rule S3 replaced by S6 (`rules/supervisor.md`), from 2026-12-07-comments-on-the-proposal: Chapter 1 stays within nine pages.
- Question Q1 answered in 2026-12-07-comments-on-the-proposal, rule S4.
- Question Q2 answered in 2026-12-07-comments-on-the-proposal, rule S5.
- Question Q3 added (`log/questions.md`): Does Part A's report need a draft of the abstract?
- thesis.yaml set for rule S5: report.table_design.style = Grid Table 4 - Accent 1.
- Dataset `synthetic-flows` registered (1 file(s), licence: none needed: synthetic, made for this demo).
- Experiment E1 planned: A small unsupervised detector against a byte-count threshold (`experiments/plan.md`).
- Experiment E2 planned: Throughput on the gateway board (`experiments/plan.md`).
- Run `2026-12-07-e1-threshold-s0-validation` recorded (E1, threshold, split validation, ok).
- Run `2026-12-07-e1-pca-k4-s0-validation` recorded (E1, pca, split validation, ok).
- Run `2026-12-07-e1-pca-k8-s0-validation` recorded (E1, pca, split validation, failed).
- Run `2026-12-07-e1-pca-k2-s0-validation` recorded (E1, pca, split validation, ok).
- Run `2026-12-07-e1-threshold-s0` recorded (E1, threshold, split test, ok).
- Run `2026-12-07-e1-pca-s0` recorded (E1, pca, split test, ok).
- Run `2026-12-07-e1-threshold-s1` recorded (E1, threshold, split test, ok).
- Run `2026-12-07-e1-pca-s1` recorded (E1, pca, split test, ok).
- Run `2026-12-07-e1-threshold-s2` recorded (E1, threshold, split test, ok).
- Run `2026-12-07-e1-pca-s2` recorded (E1, pca, split test, ok).
- Figure style written (`code/figures/thesis.mplstyle`, 5.48 in wide, text from 8 pt).
- Figure `drafts/figures/e1_results.svg` made by `code/figures/e1_results.py` (29 input file(s)).
- Figure `drafts/figures/detector_design.svg` made by `code/figures/detector_design.py` (0 input file(s)).
- Figure `drafts/figures/home_network_ids.svg` imported (diagram, drawn by the demo's fictional students).
- Figure `drafts/figures/e1_results.svg` made by `code/figures/e1_results.py` (29 input file(s)).
- Figure `drafts/figures/detector_design.svg` made by `code/figures/detector_design.py` (0 input file(s)).
- Figure `drafts/figures/home_network_ids.svg` imported (diagram, drawn by the demo's fictional students).

## 2026-12-14

- Reference check of `report/thesis.docx` with Chapter 1 placed (`refcheck.py run`): 5 entries, 14 citations. Every link opens, every DOI is registered and every entry matches its record. The 14 claims were read against their sources and notes and are all supported (`refcheck.py merge`). Report: `log/checks/2026-12-14-references-thesis.md`. RESULT: PASS.
