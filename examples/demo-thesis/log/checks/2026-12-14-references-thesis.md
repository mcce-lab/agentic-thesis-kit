# Reference check of report/thesis.docx, 2026-12-14

- **Report:** `report/thesis.docx`, SHA-256 `fb06e5534a0f222c…`, read through Word (read-only) on 2026-12-14 18:06. Nothing in it, in the bib or in the drafts was changed.
- **Made by:** agentic-thesis-kit 0.6.0 (`engine/refcheck.py`); citation style IEEE; verdicts in `log/checks/verdicts.yaml`.
- **Results:** *ok* checked and right; *note* worth knowing, nothing wrong; *WARN* looks wrong, check it; *FAIL* wrong or missing; *BY HAND* a script cannot check it (the site refused an automated reader or showed a robot check), so a person opens it.

## 1. Summary

| What | Count |
|---|---|
| Entries in the reference list | 5 |
| Citations in the text | 14 |
| Claims (a sentence and one source it cites) | 14 |
| Checks of the entries | 26: 1 note, 25 ok |
| Entries by result (a note counts as ok) | 5 ok |
| Claims by verdict | 14 supported |
| Consistency | every entry is a bib entry: ok, every entry is cited: ok, every citation points to an entry: ok, every citation shows its entry's number: ok, entries numbered by first citation: ok, citation groups in ascending order: ok, no source listed twice: ok |

## 2. What needs attention

Nothing: every link opens and lands right, every entry matches its record, and every claim was read against its source and is supported.

## 3. Consistency of the citations

| Check | Result | Detail |
|---|---|---|
| every entry is a bib entry | ok | all 5 entries carry the bookmark of a key in the bib |
| every entry is cited | ok | all 5 entries are cited |
| every citation points to an entry | ok | all 14 citations point to an entry of the list |
| every citation shows its entry's number | ok | every citation shows its entry's current number |
| entries numbered by first citation | ok | entries 1 to 5 follow the order of first citation |
| citation groups in ascending order | ok | all 1 groups are ascending |
| no source listed twice | ok | no two entries share a DOI, or a title and a year |

## 4. Notes that need no change

Worth knowing: newer versions, moved pages, licences, and notes on claims marked *info*.

- **[1] `antonakakis2017mirai`**, c002: "at the time" is the draft's own framing of "on record"; it does not change the claim

## 5. Every reference

| # | Key | Kind | Opens | Lands right | Record | Result |
|---|---|---|---|---|---|---|
| [1] | `antonakakis2017mirai` | conference | ok | ok | ok | **ok** |
| [2] | `meidan2018nbaiot` | journal | ok | – | ok | **ok** |
| [3] | `mirsky2018kitsune` | conference | ok | – | ok | **ok** |
| [4] | `garcia2020iot23` | dataset | ok | – | ok | **ok** |
| [5] | `neto2023ciciot2023` | journal | ok | – | ok | **ok** |

<details><summary>[1] antonakakis2017mirai: ok</summary>

> M. Antonakakis et al., “Understanding the Mirai Botnet,” in Proc. 26th USENIX Security Symposium, Vancouver, BC, Canada, 2017, pp. 1093–1110. [Online]. Available: https://www.usenix.org/conference/usenixsecurity17/technical-sessions/presentation/antonakakis

| Check | Result | Detail |
|---|---|---|
| entry text = bib | ok | the IEEE text the bib gives today |
| locator | ok | https://www.usenix.org/conference/usenixsecurity17/technical-sessions/presentation/antonakakis |
| opens: https://www.usenix.org/conference/usenixsecurity17/technical-sessions/presentation/antonakakis | ok | 200 (text/html) |
| lands on the right page | ok | page title “Understanding the Mirai Botnet” |
| record | ok | OpenAlex (by title): title, authors, year and venue match |
| source text | ok | 19 pages in papers_text/antonakakis2017mirai.txt (the claims are checked against it) |

</details>

<details><summary>[2] meidan2018nbaiot: ok</summary>

> Y. Meidan et al., “N-BaIoT—Network-Based Detection of IoT Botnet Attacks Using Deep Autoencoders,” IEEE Pervasive Computing, vol. 17, no. 3, pp. 12–22, Jul. 2018, doi: 10.1109/MPRV.2018.03367731.

| Check | Result | Detail |
|---|---|---|
| entry text = bib | ok | the IEEE text the bib gives today |
| locator | ok | doi:10.1109/mprv.2018.03367731 |
| DOI resolves: 10.1109/mprv.2018.03367731 | ok | registered; points to https://ieeexplore.ieee.org/document/8490192/ |
| record | ok | Crossref (by DOI): title, authors, year and venue match |
| source text | ok | 8 pages in papers_text/meidan2018nbaiot.txt (the claims are checked against it) |

</details>

<details><summary>[3] mirsky2018kitsune: ok</summary>

> Y. Mirsky, T. Doitshman, Y. Elovici, and A. Shabtai, “Kitsune: An Ensemble of Autoencoders for Online Network Intrusion Detection,” in Proc. Network and Distributed System Security Symposium (NDSS), San Diego, CA, USA, 2018, doi: 10.14722/ndss.2018.23204.

| Check | Result | Detail |
|---|---|---|
| entry text = bib | ok | the IEEE text the bib gives today |
| locator | ok | doi:10.14722/ndss.2018.23204 |
| DOI resolves: 10.14722/ndss.2018.23204 | ok | registered; points to https://www.ndss-symposium.org/wp-content/uploads/2018/02/ndss2018_03A-3_Mirsky_paper.pdf |
| record | ok | Crossref (by DOI): title, authors, year and venue match |
| source text | ok | 15 pages in papers_text/mirsky2018kitsune.txt (the claims are checked against it) |

</details>

<details><summary>[4] garcia2020iot23: ok</summary>

> S. Garcia, A. Parmisano, and M. J. Erquiaga, “IoT-23: A Labeled Dataset with Malicious and Benign IoT Network Traffic,” Zenodo, ver. 1.0.0, 2020. [Dataset]. doi: 10.5281/zenodo.4743746.

| Check | Result | Detail |
|---|---|---|
| entry text = bib | ok | the IEEE text the bib gives today |
| locator | ok | doi:10.5281/zenodo.4743746 |
| DOI resolves: 10.5281/zenodo.4743746 | ok | registered; points to https://zenodo.org/record/4743746 |
| record | ok | DataCite (by DOI): title, authors, year and venue match |
| source text | note | no text: its claims are checked against its note only |

</details>

<details><summary>[5] neto2023ciciot2023: ok</summary>

> E. C. P. Neto, S. Dadkhah, R. Ferreira, A. Zohourian, R. Lu, and A. A. Ghorbani, “CICIoT2023: A Real-Time Dataset and Benchmark for Large-Scale Attacks in IoT Environment,” Sensors, vol. 23, no. 13, Art. no. 5941, Jun. 2023, doi: 10.3390/s23135941.

| Check | Result | Detail |
|---|---|---|
| entry text = bib | ok | the IEEE text the bib gives today |
| locator | ok | doi:10.3390/s23135941 |
| DOI resolves: 10.3390/s23135941 | ok | registered; points to https://www.mdpi.com/1424-8220/23/13/5941 |
| record | ok | Crossref (by DOI): title, authors, year and venue match |
| source text | ok | no page breaks in papers_text/neto2023ciciot2023.txt (the claims are checked against it) |

</details>

## 6. Every citation and what its source says

One item per cited sentence and source, in the order of the report. Citation IDs (c001, ...) count the citation fields from the start. *Where* is a page of the source's PDF (its text in the workspace), a section, or the page the check opened.

### Chapter 1: INTRODUCTION

- **c001**, 1.1 BACKGROUND, [1] `antonakakis2017mirai`: **supported**
  - Text: “Made up mostly of embedded and IoT devices, it overwhelmed several high-profile targets with distributed denial-of-service (DDoS) attacks in late 2016 [1].”
  - Source, Abstract, p. 1093 (p. 2 of the PDF): the botnet, mostly embedded and IoT devices, hit several high-profile targets with massive DDoS attacks in late 2016
- **c002**, 1.1 BACKGROUND, [1] `antonakakis2017mirai`: **supported** (info)
  - Text: “Its first attack on the Krebs on Security website exceeded 600 Gbps, among the largest attacks on record at the time, and came from hundreds of thousands of IoT devices [1].”
  - Source, Section 1, p. 1093 (p. 2 of the PDF): the first attack on Krebs went past 600 Gbps, among the largest on record, with traffic from hundreds of thousands of weak IoT hosts
  - Note: "at the time" is the draft's own framing of "on record"; it does not change the claim
- **c003**, 1.1 BACKGROUND, [1] `antonakakis2017mirai`: **supported**
  - Text: “Devices were first compromised through a simple dictionary attack on their logins, yet the botnet grew from 200,000–300,000 infections in September 2016 to a peak of about 600,000 at the end of November 2016 [1].”
  - Source, Section 4.2, p. 1098 (p. 7 of the PDF): hosts were first taken over by a simple dictionary attack; the botnet held 200,000 to 300,000 infections in September 2016 and peaked at 600,000 at the end of November 2016
- **c004**, 1.2 EXISTING APPROACHES AND THEIR LIMITS, [2] `meidan2018nbaiot`: **supported**
  - Text: “N-BaIoT trains deep autoencoders on snapshots of each device’s network behaviour [2].”
  - Source, Abstract, p. 1: the method extracts behaviour snapshots of the network and uses deep autoencoders to detect anomalous traffic from compromised devices
- **c005**, 1.2 EXISTING APPROACHES AND THEIR LIMITS, [2] `meidan2018nbaiot`: **supported**
  - Text: “Its authors infected nine commercial IoT devices in a lab with two botnets, Mirai and BASHLITE, and detected every attack from every compromised device, with a mean false positive rate (FPR) of 0.007 and a mean detection time of 174 ms [2].”
  - Source, Abstract, p. 1; Section 4, p. 6: nine commercial IoT devices infected in the lab with Mirai and BASHLITE; every attack from every compromised device detected (TPR of 100%), mean FPR 0.007 and 174 ms mean detection time
- **c006**, 1.2 EXISTING APPROACHES AND THEIR LIMITS, [3] `mirsky2018kitsune`: **supported**
  - Text: “Kitsune takes a different route: a network intrusion detection system (NIDS) that learns without labels, online, from the traffic of the local network [3].”
  - Source, Abstract, p. 1; Section I, p. 2: Kitsune is an online, unsupervised NIDS that learns to detect attacks on the local network without supervision
- **c007**, 1.2 EXISTING APPROACHES AND THEIR LIMITS, [3] `mirsky2018kitsune`: **supported**
  - Text: “On a single core of a Raspberry Pi 3B, it processed about 1,000 packets per second with one autoencoder and about 5,400 with an ensemble of 35, and its authors conclude that a simple router with limited resources can run it [3].”
  - Source, Section V-E, pp. 12-13; Section I, p. 2: on a single core of the Raspberry Pi, about 1,000 packets per second with one autoencoder and about 5,400 with 35; the authors say it can run on a simple router
- **c008**, 1.2 EXISTING APPROACHES AND THEIR LIMITS, [2] `meidan2018nbaiot`: **supported**
  - Text: “They differ in scale and in how the traffic was made: N-BaIoT and IoT-23 capture real infections of IoT devices [2], [4], while CICIoT2023 runs 33 attacks in seven categories inside a topology of 105 devices, with every attack launched by a malicious IoT device against other IoT devices [5].”
  - Source, Abstract, p. 1: N-BaIoT's traffic comes from real IoT devices infected in a lab with two real botnets (the CICIoT2023 part of the sentence is cited to [5])
- **c009**, 1.2 EXISTING APPROACHES AND THEIR LIMITS, [4] `garcia2020iot23`: **supported**
  - Text: “They differ in scale and in how the traffic was made: N-BaIoT and IoT-23 capture real infections of IoT devices [2], [4], while CICIoT2023 runs 33 attacks in seven categories inside a topology of 105 devices, with every attack launched by a malicious IoT device against other IoT devices [5].”
  - Source, the dataset's record description (note I1, I3): IoT-23 holds traffic from real, labelled malware infections run on IoT devices, with benign captures (the CICIoT2023 part of the sentence is cited to [5])
- **c010**, 1.2 EXISTING APPROACHES AND THEIR LIMITS, [5] `neto2023ciciot2023`: **supported**
  - Text: “They differ in scale and in how the traffic was made: N-BaIoT and IoT-23 capture real infections of IoT devices [2], [4], while CICIoT2023 runs 33 attacks in seven categories inside a topology of 105 devices, with every attack launched by a malicious IoT device against other IoT devices [5].”
  - Source, Abstract; Section 3.2: 33 attacks in seven categories run in a topology of 105 IoT devices, each launched by malicious IoT devices against other IoT devices
- **c011**, 1.2 EXISTING APPROACHES AND THEIR LIMITS (table row), [2] `meidan2018nbaiot`: **supported**
  - Text: “Dataset: N-BaIoT [2] | Year: 2018 | Setting: Nine commercial IoT devices in a lab | Attacks: Mirai and BASHLITE botnets”
  - Source, Abstract, p. 1: the 2018 paper's lab setup infects nine commercial IoT devices with the Mirai and BASHLITE botnets
- **c012**, 1.2 EXISTING APPROACHES AND THEIR LIMITS (table row), [4] `garcia2020iot23`: **supported**
  - Text: “Dataset: IoT-23 [4] | Year: 2020 | Setting: 20 malware captures and 3 benign captures from IoT devices | Attacks: Real IoT malware infections”
  - Source, the dataset's record description (note I1, I2, I3): first published in January 2020, with 20 malware captures run on IoT devices and 3 benign captures, from real infections
- **c013**, 1.2 EXISTING APPROACHES AND THEIR LIMITS (table row), [5] `neto2023ciciot2023`: **supported**
  - Text: “Dataset: CICIoT2023 [5] | Year: 2023 | Setting: 105 devices, 67 of them involved in the attacks | Attacks: 33 attacks in 7 categories”
  - Source, Abstract; Section 3.2: the 2023 dataset uses 105 devices, 67 of them directly involved in the attacks, and 33 attacks in seven categories
- **c014**, 1.3 OBJECTIVE AND APPROACH, [3] `mirsky2018kitsune`: **supported**
  - Text: “The approach builds on the ensemble idea of Kitsune [3], evaluates on the public datasets of Table 1.1, and measures detection, false alarms and throughput on hardware of the class shown in Figure 1-1.”
  - Source, Abstract, p. 1: Kitsune's core algorithm, KitNET, is an ensemble of small autoencoders; the rest of the sentence describes the thesis's own approach

RESULT: PASS
