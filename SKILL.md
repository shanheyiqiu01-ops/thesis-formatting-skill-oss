---
name: thesis-formatting-skill
description: Create, draft, revise, format, and verify Chinese academic Word manuscripts and technical reports. Use for theses, journal or conference papers, paper templates, DOCX cleanup, equation-heavy manuscripts, chapter-based numbering, evidence-bounded result writing, real OMML math, standard three-line tables, Word SEQ/REF cross-references, pagination QA, or final artifact handoff.
---

# Chinese Academic Paper and Word Production

## Core workflow

1. Use a supported local DOCX editor or library for creation and editing; follow its render-and-verify workflow.
2. Treat an official university, conference, or journal template as authoritative. Otherwise use the generic conventions in `references/format-spec.md` or an author-approved template. This release includes no institutional template.
3. Read `references/format-spec.md`. For a new manuscript or major revision, also read `references/paper-production-workflow.md`. For manuscript structure, acronym definitions, citation punctuation, versioned revision, or a missing bibliography, read `references/manuscript-structure-and-revision-policy.md`.
4. Establish the evidence boundary before drafting: identify source code, configuration, tables/CSV, figures, verified literature, allowed claims, prohibited claims, and whether rerunning experiments is authorized.
5. Build the chapter outline and map every main claim to a formula, table, figure, source, or explicit limitation. Do not start with long prose when the evidence chain is not closed.
6. Create or revise the DOCX using named Word styles, real OMML equations, standard three-line tables, and real `SEQ`/bookmark/`REF` fields. Read `references/word-math-and-tables.md` before handling equations or tables.
7. Update fields in Microsoft Word, repaginate, and record the actual Word page count. Do not force a page target by converting equations to text, shrinking the body below the governing template, or using unsafe margins.
8. Run structural QA:

```powershell
python scripts/audit_academic_docx.py "<document.docx>" --strict
```

9. Render the final DOCX to PDF/PNGs and inspect every page. If the required renderer is unavailable, perform available pagination and structural OOXML audits and disclose that visual PNG QA was not completed.
10. Keep temporary PDFs, page images and staging files separate from delivery. Preserve user files and unrelated Git changes.

## Localized revision and bibliography guardrails

- Treat an existing academic DOCX as a protected artifact. Make only requested changes; preserve body text, OMML, figures, tables, styles, pagination settings, and unrelated fields.
- Create a dated sibling version such as `paper-2026-01-01.docx` when the user asks to distinguish revisions. Do not overwrite the prior dated draft.
- For a Chinese manuscript draft, write technical terms normally in Chinese in the abstract. Do not append parenthetical English full terms or abbreviations unless the user or the governing template explicitly requires them. Introduce every non-universal abbreviation at its first main-text occurrence as `中文全称（English full term，ABBREVIATION）`, then use the abbreviation consistently.
- End the introduction with an explicit paper-organization paragraph that states what each remaining numbered section does.
- Format numeric literature citations as superscripts. For adjacent multiple citations, use `[1][2][3]` without commas unless the official template requires another form.
- When deleting separators between citation fields, remove only the separator runs. Preserve each citation field, bookmark, hyperlink, and superscript formatting.
- **Never generate, reconstruct, recover, or import bibliography entries merely because the reference section is empty or entries were deleted.** Preserve the `参考文献` heading and leave the bibliography area blank for the author unless the user explicitly requests bibliography recovery and supplies or approves the source records.
- Do not invent references, infer missing metadata, search old chats for deleted entries, or flatten live citation fields to static text without explicit user approval.
- If citation fields point to missing bibliography bookmarks, report the broken relationship and ask whether to keep citations untouched, remove them, or rebuild them from an author-approved list.
- Follow the complete rules and paper skeleton in `references/manuscript-structure-and-revision-policy.md`.

## Non-negotiable mathematics

- Insert every mathematical variable or expression in prose, captions, and table cells as a Word OMML object. Examples include `x_i`, `y_t`, `z_0`, `rho`, `mu`, subscripts, superscripts, inequalities, and vectors.
- Use inline `<m:oMath>` inside prose and table cells; use `<m:oMathPara>` or a display paragraph for standalone equations.
- Do not leave LaTeX commands, underscore notation, or equation screenshots in the delivered DOCX.
- Keep ordinary technical acronyms as text when they function as names, such as PCA, MATLAB, IEEE, and FFT. When an acronym is used as a mathematical quantity in an equation or constraint, insert it as OMML.
- Keep SI units upright and outside the variable object where practical. The micro prefix in `μW`, `μH`, and similar units is not a mathematical variable.
- Use MathML transformed with Microsoft Office `MML2OMML.XSL`, or equivalent deterministic OOXML construction. Use `scripts/omml_helpers.py` for reusable conversion helpers.

## Non-negotiable tables

- Use standard uncolored three-line tables for academic parameter and result tables.
- Keep only a top rule, a header-separating rule, and a bottom rule. Remove vertical borders, internal horizontal grids, cell shading, gradients, and decorative colors.
- Use explicit column widths and table geometry. Repeat the header row, vertically center cells, and allow rows to expand; never use a fixed row height that can clip text.
- Insert variables in headers and cells as OMML, not as plain underscore text.
- Prefer 10.5 pt table text unless an official template specifies otherwise. Reduce typography only after fixing widths, wrapping, redundant columns, and placement.

## Numbering and cross-references

- Number figures, tables, and equations by chapter: `图2-1`, `表3-2`, `(4-3)`.
- Generate numbers with Word `SEQ` fields. Reset the first item of a chapter with `\r 1`; continue with `\n`.
- Enclose each number in a unique bookmark such as `fig_2_1`, `tab_3_2`, `eq_4_3`, or `ref_1`.
- Insert every in-text citation to a figure, table, equation, or bibliography entry using `REF <bookmark> \h`. Never type a cross-reference number manually.
- Update all fields before delivery by opening the DOCX in Word, selecting all, and pressing `F9`.

## Evidence-bounded paper writing

- Separate verified facts, model assumptions, design settings, simulation outputs, estimates, and unknowns.
- State comparator, metric, operating condition, and evidence source for each claimed improvement.
- Do not use “global optimum”, “statistically significant”, “hardware verified”, or “universally superior” without direct supporting evidence.
- Call a theoretical capacity expression a capacity bound or proxy when it is not an implemented throughput measurement.
- Call an analytic ripple or error formula a proxy when no circuit/time-domain/experimental waveform verifies the physical quantity.
- Preserve one six-part explanation after every result figure: axes/object, calculation basis, main trend, method comparison, supported conclusion, and applicability boundary.

## Figure typography and discussion-body boundary

- Treat figure-internal text, the figure-caption paragraph, and the subsequent discussion as three different typography layers.
- Figure legends, axis labels, tick labels, and annotations may use a smaller font than the manuscript body, subject to the governing template and final-size legibility.
- Apply the figure-caption style only to the single caption line attached to the figure, such as `图4-3 示例方法的误差曲线`.
- Every explanatory paragraph after the caption is normal manuscript prose. A paragraph beginning with `图4-3横轴为……`, `由图4-3可见……`, or similar wording must use the governing body-text style, body font size, body line spacing, and body indentation.
- Never copy the figure legend, axis-label, or caption font size into the surrounding discussion merely because the paragraph refers to the figure.
- A figure/table/equation cross-reference displayed inside body prose is part of the body sentence. Its visible field result (for example `图4-3`) must use the body font size, even though the referenced caption itself is smaller.
- An official template controls the exact point sizes, but the semantic boundary remains: caption typography stops at the caption; body analysis resumes immediately afterward.
- During QA, inspect the first non-empty paragraph after every figure caption. Flag any explanatory paragraph that still uses a caption style, a figure-internal font size, or direct formatting smaller than the governing body style.

## Pagination and layout decisions

Apply fixes in this order:

1. Correct misplaced tables, captions, and keep-with-next settings.
2. Remove duplicated explanation and redundant columns.
3. Adjust figure size modestly while preserving legibility.
4. Tighten caption, equation, table, and reference spacing within the governing template.
5. Report a remaining page-count deviation honestly if further compression would violate the template or readability.

Never solve pagination by reverting OMML to text, using colored spreadsheet tables, distorting figures, or silently changing the required body style.

## Submission preflight
- Verify the current official venue template, page count rules and figure specifications independently. Do not reuse outdated requirements.
- Inventory captions, actual source files and units; use data-derived plots and check crop, vector content and native raster pixel dimensions instead of treating upsampling as extra information.
- Separate physical experiments, analytical calculations and simulation claims; report comparisons at equivalent budgets and conditions. Distinguish validation of a model from validation of an entire deployed method.
- Preserve source-to-result traceability, version identifiers and independent denominator/metric checks. Verify the current manuscript and supplementary material, caption numbering, data and figure identities against one another. Flag discrepancies instead of silently reconciling them.
- Keep edits concise and local; do not add verbosity or unsupported claims simply to improve style. Use a claim/evidence/limitation matrix with versioned source identifiers. A reviewer should be able to trace quantitative statements to the appropriate source version and operating conditions.
- Audit and preview a copy before any edit; use `python scripts/compare_docx.py original.docx revised.docx` to detect potential unintended changes to selected content; report structural and visual validation separately. Never publish manuscripts or data as part of an audit.

## Output and handoff

- Deliver only the requested final artifact unless previews are explicitly requested.
- Keep the submission manuscript separate from internal explanatory reports and source figures.
- Before moving a project, compare source and destination, copy to a staging location, verify relative paths and SHA-256 hashes, run available validation, switch directories only after verification, and delete the old tree only when the user explicitly requested migration.
- Never overwrite or reset unrelated user changes in a dirty worktree.
