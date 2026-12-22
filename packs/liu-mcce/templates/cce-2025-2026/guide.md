# Guide to the CCE 2025–2026 template

What the LIU CCE thesis template says and does, part by part, for students and agents. Read it with the pack's [`rules.md`](../../rules.md), whose rule IDs (T1, T2, …) appear below.

- **Source:** `template.docx` in this folder, read in full through Word on 2026-12-06 (text, styles, page setup, fields).
- **If this guide and the template disagree, the template wins.** Fix the guide.
- **The template's text is guidance, not content.** Its instruction paragraphs and highlighted placeholders are replaced by the thesis text. Its structure, styles, numbering and page setup stay as they are (T2).

## 1. Page setup and parts (never change)

| Item | In the template |
|---|---|
| Paper | A4 |
| Margins | Left 1.5 in, right 1 in, bottom 1.25 in; top 1.35 in (0.6 in on the title-page section) |
| Section 1 | Title page and the "Approved By" table |
| Section 2 | Front matter: Dedication to List of Symbols and Abbreviations. Lower-case roman page numbers in the footer |
| Section 3 | Chapters, appendices and references. Arabic page numbers, starting at 1 |
| Page breaks | Each front-matter page and each chapter starts on a new page, through a page-break character already in the template. Keep them. |

Do not add, remove or change section breaks, footers or page-number formats.

## 2. Styles: which one for what (T3)

Use only these. Never format text by hand on top of them.

| What | Style | What the style gives |
|---|---|---|
| Paragraph text | **Body** | Times New Roman 12 pt, double line spacing, 6 pt before and after, first line indented 0.6 in, justified |
| Bullet list | **Body Bulleted** | Body text with bullets |
| Chapter title | **Heading 1** | 18 pt, bold, all capitals, centred, numbered "Chapter N." |
| Section N.1 | **Heading 2** | Bold, all capitals, numbered "N.1." |
| Section N.1.1 | **Heading 3** | Bold, numbered "N.1.1." |
| Section N.1.1.1 | **Heading 4** | Plain, numbered "N.1.1.1." |
| Front-matter titles and References | **Subtitle** | 14 pt, bold, capitals, centred, not numbered |
| Appendix title | **Heading 5** | Centred, numbered "Appendix B." |
| Appendix sections | **Heading 6**, 7, 8 | Numbered "A.1.", "A.1.1.", "A.1.1.1." |
| Figure (the picture's paragraph) | **Figure Style** | Centred, kept with its caption |
| Figure caption, below | **Caption** | Centred, single spacing |
| Table caption, above (chapters) | **Caption_table** | Centred, small capitals from the style; type the caption in normal case |
| Table caption, above (appendices) | **Table caption** | Centred, kept with the table |
| Table header cells | **table col head** | Bold, centred, single spacing |
| Table body cells | **table body** | Centred, single spacing |
| Reference entries | **references** | 1.5 line spacing, hanging indent, numbered "[n]" by the style itself |
| Title page | **Title**, **1st_page_Names**, **Normal centered**, **1st_page_Bachelor**, **1st_page_approval** | Already set on the title page; type over the placeholders only |

The sample text in Chapters 1 and 3 uses the styles "PhD Normal" and "Normal". Those are instruction paragraphs to be replaced; their replacements use **Body**.

**Traps found by testing the template in Word:**
- **After a heading, Word starts a Normal paragraph, not Body.** The next style of Heading 1–4 is Normal. Normal looks almost the same (justified, double-spaced) but has no first-line indent and no 6 pt spacing. Always set Body after a heading; the justify button alone cannot tell the two apart.
- **Never use the style "Figure caption".** It exists, but the template's figure captions use "Caption".
- **Caption_table does not keep with the table** (the appendix "Table caption" style does). A chapter table caption can end up alone at the bottom of a page. The kit sets Word's "Keep with next" on each chapter table caption and keeps table rows together, a workspace setting (`report.keep_tables_whole` in `thesis.yaml`), on by default.
- **The chapter sample table** has style "Table Normal" with borders set on the table; the "Approved By" table uses "Table Grid". New chapter tables are copies of the chapter sample table. Its rows have an exact height of one line, which cuts off longer cells, so the kit lets rows grow ("at least" that height).
- **The `references` style numbers itself** ("[%1]"). Word's own Bibliography tool writes its own numbers in a different style, so the two do not combine. The kit uses the template's way (section 5, References).
- **A fresh copy shows six "Error! Reference source not found." after updating fields.** They come from broken example cross-references in Chapter 1's instruction text, and disappear once that text is replaced.
- **Insert Caption's defaults may not include chapter numbers.** If you use References → Insert Caption rather than copying the template's caption, first set Numbering → Include chapter number, chapter starts with style Heading 1, separator hyphen for figures and period for tables.
- **Chapter 4's title paragraph starts with its page break.** The other chapters have the break at the end of the previous chapter's last paragraph.

## 3. Headings and their levels (T5, T6, T7)

- **Chapters use Heading 1, sections Heading 2, subsections Heading 3, sub-subsections Heading 4.** The level follows the place in the outline.
- **Never skip a level** (no Heading 3 directly under a Heading 1), and do not go below Heading 4 in chapters. The table of contents shows levels 1–4.
- **Never type a heading number.** "Chapter 1.", "1.1." and so on come from the style's numbering.
- **Write headings in title case,** with capitals for the principal words and lower case for prepositions, articles and conjunctions unless one is the first word. Heading 1 and 2 show in capitals by themselves; the table of contents shows the heading as typed. Never type a heading in capitals.
- **Never fake a heading** with bold Body text. Anything that should appear in the table of contents uses a Heading style.
- **Fixed titles:** Introduction; Problem Statement; Background; Related Work/Literature Review; Non-Technical Aspects (sections: Introduction, Economical/Financial, Project Management, Ethical and Social, Environmental and Sustainability, Standards); Project Specifications and System Design; Implementation and Results (sections: Implementation, Results and Evaluation); Conclusion and Future Work. The kit keeps these titles. The template itself says that the number of chapters, the chapter and section names and the number of levels depend on the report and its authors, always within the heading levels above: a report that already uses other titles may keep them if the supervisor agrees.
- **Appendices:** the template's "Appendix A" title is a Heading 1 set to appendix numbering, and "Appendix B" is a Heading 5; their sections use Heading 6–8.
- **Front-matter titles** (Dedication, Acknowledgements, Abstract, Table of Contents, List of Figures, List of Tables, List of Symbols and Abbreviations) and **References** use Subtitle. They are already in place; do not retype them.

## 4. Front matter, page by page

**Title page.** Replace the highlighted placeholders and remove nothing else: the title, the two name lines ("First_Name Middle_Initial. Last_Name, ID"), the location, the degree line and the semester (format "Spring 2021 - 2022").
- The grey line under the title is guidance: a good title is short and descriptive and shows the most distinct features of the work. Delete that line once the title is written.
- `word.py title-page` fills the placeholders and lists the open ones. A title or a degree of two lines pushes the last row of the "Approved By" table onto the next page: shorten the title, or start the table on a page of its own if the supervisor agrees (`--approval-own-page`).
- If the two students are from two disciplines, both degree lines are shown (the template's Chapter 1 shows an example). Otherwise there is one.
- **"Approved By" table:** a master thesis keeps the supervisor row and the two committee member rows. The template says to delete the last two rows only for a senior project.

**Dedication and Acknowledgements:** written in Part B (P6).

**Abstract (T14):** written last, in Part B, as one block of text:
- about 200–250 words, fitting on one side of a page;
- five parts: the topic and the problem, the method, a very short summary of the main results, the main conclusions, and keywords;
- no references, acronyms, abbreviations or subject-specific jargon;
- "Keywords:" then up to 5 keywords separated by semicolons.

**Table of Contents, List of Figures, List of Tables:** fields that Word builds from the Heading styles and the captions. Never type in them. Update them with select all, then F9 (T11). The table of contents field also lists the appendix headings and Subtitle titles.

**List of Symbols and Abbreviations (T13):** every symbol, abbreviation and acronym used in the thesis, sorted alphanumerically. The kit writes one Body paragraph per entry, "ABBR: Meaning".

## 5. Chapters: what the template asks for in each

`kit.py checklist --chapter N` prints the same points one by one, to go through a chapter with.

**Chapter 1, Introduction.** Tell the reader what the project is about without assuming special knowledge, and make them want to read on. It normally includes:
- the history of the domain and the work already done in it;
- the problem statement, with the disadvantages of existing solutions that led to the objective;
- the objective and an overview of the idea and why it matters;
- the thesis outline.
For a research project, it also states the research objectives, defines the key concepts, and outlines the background and the research approach. **The opening paragraph gives an overview of the chapter, with cross-references to its sections** (T16; the template's example: "This chapter outlines the background (section 1.1) and context (section 1.2)…", where each number is a cross-reference field).

**Chapter 2, Problem Statement.** Short. Chapter 1 answered "why are we looking at this domain?"; this chapter answers "what specific problem will we solve?".

**Chapter 3, Background.** The theory and technical knowledge needed to follow the thesis, written for engineers in computer and communications who know the field in general but not the specifics.

**Chapter 4, Related Work / Literature Review.** A critical appraisal, not a summary:
- ask "so what?" of each section and statement;
- organise it by subject, one section per subject, in a logical order;
- describe here, or in the analysis, the methods the results will later be compared with;
- for each subject, introduce it briefly, state the arguments from the references, give a critical appraisal (the most important part), and cite the references;
- compare the thesis's work with closely related work on (1) the problem, (2) the approach, (3) the results and possibly (4) the methodology, weighing advantages and disadvantages objectively.

**Chapter 5, Non-Technical Aspects.** Every master thesis must cover these aspects. The template calls its six sections "recommended": they can form this chapter, or be embedded in the other chapters. The kit keeps the chapter:
- **5.1 Introduction.**
- **5.2 Economical/Financial:** a cost-benefit analysis that justifies the project, a bill of materials (parts, components, tools) with estimated costs, the estimated labour effort in hours or days, and the benefits, both tangible (savings, reductions) and intangible (stress, comfort, satisfaction).
- **5.3 Project Management:** scope, stakeholders, risks, schedule and milestones, using suitable tools and artifacts.
- **5.4 Ethical and Social:** integrity, honesty, prudence, fairness, respect, conflict of interest, social responsibility, equity, confidentiality, informed consent and the common good, each where it applies; what deploying the project could do to the community it is meant for; and the project's intent compared with its impact.
- **5.5 Environmental and Sustainability:** the effect on the community's environment and on sustainability: less waste and pollution, saving and renewing energy, natural resources, and the community's health, safety and welfare.
- **5.6 Standards:** assess the solution against the relevant engineering standards and the constraints that apply (for example from ISO, ASTM, ANSI, NIST or IEC). Standards can cover materials, lab and safety procedures, design methods, manufacturing, and testing and evaluation.

**Chapter 6, Project Specifications and System Design.**
- Specifications say what the system must do (use cases). The design gives the top-level picture of how it does it, and the constraints that guide decisions.
- Describe it from several viewpoints. For software: the business model, the user interface, dynamic behaviour, data flow, data types, algorithms, and the static architecture (modules).
- Start from the requirements, then the static architecture and modules, then the other viewpoints. Leave out code details.
- Use diagrams extensively (UML, entity-relationship, state charts).
- Justify the design: constraints, alternatives, and the reasons for each choice, related to the project's aims and to what the Background chapter said.
- Describe the final design, and also earlier states of it when there is a good reason to.
- A preliminary design in Part A; developed in more detail in Part B (P3, P4).

**Chapter 7, Implementation and Results** (Part B).
- **7.1 Implementation:** the system at a finer level, down to code, but only the pieces of code that are critical, of special interest, or non-standard. The complete source code goes in an appendix or is handed in separately. Name the unforeseen problems (existing software that is complex or badly documented, missing supporting software, aims that were too ambitious) and how far each was overcome.
- **7.2 Results and Evaluation:** how far the goals were reached, with facts, tables and plots that are commented on; compare new ideas with existing ones, and say why the comparison is sound; explain the reasoning behind each test and what it shows; summarise all critical tests; say how confident you are in what was produced and which tests would raise that confidence; evaluate strengths and weaknesses critically (ideas for improvement go to Future Work); and appraise the project as a whole, including the methodology and the programming language.

**Chapter 8, Conclusion and Future Work** (Part B). Short. A summary of the aims and a restatement of the main results, with the authors' opinions based on them and no new material. Honest and objective. End with what was not covered for lack of time or resources, and suggestions for further work that someone else could start from.

**Appendices.** Full code, long tables and other supporting material. The template says to caption appendix figures and tables by copying its own appendix samples. Those samples are **not reliable**: its Appendix A table caption looks up the Heading 5 appendix title and turns into "Table B.1." after F9, and its figure caption looks up Heading 1, which would show the wrong letter in Appendix B. Decide with the supervisor how to caption appendix figures and tables before copying them. The kit's engine does not place appendices.

**References (T12).** IEEE numeric style, one entry per source, as in the template's four samples. The kit uses the template's own way: each entry is a `references` paragraph holding the IEEE text generated from the workspace's BibTeX file, with a bookmark `ref_<bibkey>`; each citation in the text is a cross-reference to that bookmark's paragraph number ("Paragraph number (no context)", field `REF ref_<key> \n \h`). A sync step orders the list by first citation and drops uncited entries, then F9 renumbers every citation.

## 6. Figures and tables, step by step

**Figures (T8, T10)**
1. Insert the picture inline with text, centred, and set its paragraph to Figure Style.
2. Below it, add the caption. Recommended method: copy an existing figure caption from the template, paste it below the figure, edit its text, select it and press F9. The number updates by itself, as "Figure 1‑1." with chapter number, hyphen and figure number.
3. End the caption with a period.
4. Cite it in the text: References → Cross-reference → Reference type "Figure" → Insert reference to "Only label and number" → choose the caption → Insert.
5. Explain it in the text, and cite its source.

**Tables (T9, T10)**
1. Put the caption **above** the table. Recommended method: copy the template's table caption, paste it above the table, edit its text, select it and press F9. It shows as "TABLE 1.1." with chapter number, period and table number. The capitals come from the style, so type the caption in sentence case.
2. Build the table by copying the template's chapter sample table. Use table col head for the header row and table body for the cells.
3. Cite it in the text with References → Cross-reference → Reference type "Table" → "Only label and number".
4. Explain it in the text, and cite its source if it is not the authors' own.

**Where the template's instructions disagree with its samples, follow the samples.** The "second method" in the template's instructions mentions a period separator for figures and Roman numerals for tables, but its own captions use "Figure 1‑1." and "TABLE 1.1.". Copying the sample captions reproduces the samples.

**Long captions:** to keep only the first part of a caption in the List of Figures or Tables, insert a style separator (Ctrl+Alt+Enter) after the part to keep, with hidden characters shown. Then select all and press F9.

## 7. Before saving, every time

- Select all (Ctrl+A), then update fields (F9). Update the table of contents and the lists of figures and tables when Word asks, choosing "Update entire table".
- No "Error! Reference source not found." anywhere, except the six from the template's own Chapter 1 example text while that text is unchanged.
- Every paragraph after a heading is Body, not Normal.
- Every paragraph of text is justified, through its style.
- No new text is highlighted; highlighting marks the template's placeholders only (T15).
