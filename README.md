# thesis-formatting-skill

**Version 2.0.0 (V2) — public edition; version-label and bilingual introduction update.**

**Academic Word audit + evidence-aware authoring skill for researchers.**

thesis-formatting-skill combines a Codex-compatible skill with a local Python CLI. It detects common structural problems in academic DOCX files: editable Office Math (OMML), residual LaTeX/plain-text math candidates, three-line tables, broken SEQ/REF fields and duplicate bookmarks, and likely caption/body font mismatches. It also provides a before/after integrity check and a research-writing checklist designed to keep claims within available evidence. It does not send documents to a server.

## 中文项目简介

**面向科研人员的 Word 论文排版、结构审计与证据约束 Skill。**

本项目提供与 Codex 等支持 Skills 的 AI 工具兼容的科研工作流，以及在本地运行的 Python 命令行工具。它能检查可编辑 OMML 公式、残留数学标记、三线表、图表自动编号与交叉引用、书签及容易出错的字体边界，并通过修改前后对比保护文稿内容。配合投稿前证据与主张核查、图源和版本管理等工作流程，可帮助科研人员减少文档结构错误。审计脚本以只读方式运行，不上传文档；不保证数学正确性、实验有效性或期刊录用。

[完整中文使用说明](README.zh-CN.md)

## One-command Codex installation

From your project directory (requires Node.js/npm):

```bash
npx skills add shanheyiqiu01-ops/thesis-formatting-skill-oss --skill thesis-formatting-skill --project --agent codex
```

Review the selected skill and installation scope. The command installs into the project's `.agents/skills/thesis-formatting-skill`; it does not replace your global copy. Install the Python dependencies from the skill's `requirements.txt` before running its scripts. Then start a new Codex session and invoke `$thesis-formatting-skill` explicitly. The project-scoped installation, synthetic demo and seven Python tests have been verified in an isolated environment; automatic agent triggering has not yet been evaluated end-to-end.

## Quick start

Python 3.10+ is required. The structural audit and integrity comparison work without Word. Optional MathML-to-OMML conversion requires a compatible, locally installed stylesheet; Microsoft Office's XSL is not distributed here.

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
python -m pip install -r requirements.txt
python -B scripts/audit_academic_docx.py manuscript.docx --json
python -B scripts/audit_academic_docx.py manuscript.docx --strict
python -B scripts/compare_docx.py manuscript.docx revised.docx
```

Use `--strict --allow-no-math` for a document that intentionally has no equations. Strict defaults are intended for an equation-heavy, chapter-numbered Chinese academic manuscript; official institution or journal requirements always override them. The scripts are read-only. Exit code 0 means no selected errors, 1 means findings/errors, and 2 means invalid arguments or an unavailable input (the compare CLI uses 2 for an unreadable package). JSON reports may contain local paths and excerpts: keep them private unless redacted.

### Agent skill

Use the repository as a skill folder according to your agent's current installation instructions (for Codex, a local skill directory named `thesis-formatting-skill` can contain this `SKILL.md`, `scripts/`, `references/`, and `agents/`). Then ask:

> Use $thesis-formatting-skill to audit a copy of this manuscript. Preserve the original, follow the official format rules, identify structural findings, and do not alter research claims or regenerate missing citations.

The skill can guide Word edits when an editor is available. The CLI audits rather than automatically rewriting a document. No particular agent subscription or API key is required to run the local scripts.

### Synthetic demo and tests

```bash
python -B examples/make_demo.py demo.docx
python -B scripts/audit_academic_docx.py demo.docx --strict
python -B -m unittest discover -s tests -v
```

Generate examples locally to avoid shipping authentic manuscripts or third-party templates. The optional Office conversion check is:

```bash
python -B scripts/omml_helpers.py --self-test
```

## What is checked

- Document XML: Math objects; heuristic residual markup and math candidates.
- Field instructions, including split field runs and simple fields; REF targets and duplicate bookmark names.
- Three-line table borders, shading, header repeat, and grid.
- Caption/body style boundaries and visible figure-reference font sizes (heuristic).
- Before/after integrity: ordered visible text nodes, semantic math XML, field instructions, bookmarks, and media/embedding payload hashes (a strict comparison; can flag benign transformations).
- Separate workflow guidance for research evidence mapping, versioned revisions, and final layout checks.

## What is not checked

thesis-formatting-skill cannot prove mathematical correctness, validate experimental results, guarantee journal acceptance, resolve every inherited style, prove citation accuracy, or certify page layout. The structural checks use selected DOCX parts and heuristics. The integrity comparison is not a comprehensive semantic or visual equivalence proof; comments, notes, revisions and layout deserve independent review. Open and repaginate the final copy in Word (or a compatible renderer), inspect figures, tables, citations and equations page-by-page, and disclose unavailable checks. Do not run on untrusted oversized documents without appropriate isolation.

## Contributions

Report reproducible issues using synthetic fixtures only; never include manuscripts, credentials, personal data or institutional templates. Include OS, Python version, command, expected/actual behavior. Changes should add a regression test where applicable. See [CONTRIBUTING](CONTRIBUTING.md).

## Project history

This project continues the existing academic Word workflow developed in July 2026. Earlier internal iterations were not assigned verified formal version numbers. See [CHANGELOG](CHANGELOG.md) for dated milestones. Only generic components are included in the independent public edition.

## License

[MIT](LICENSE). Third-party dependencies remain under their respective licenses; no Microsoft stylesheet or authentic institutional template is bundled.
