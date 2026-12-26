# thesis-formatting-skill 学术论文 Word 审计与排版 Skill

**v2.0.0（V2）：公开版版本命名与双语首页更新。**

thesis-formatting-skill 由可在支持 Skills 的 AI 工具中使用的论文工作流，以及本地 Python 命令行工具组成。目标是帮助科研人员保护公式、图表、交叉引用和文稿内容，减少投稿前结构错误。不是一键论文写作器，也不保证科学正确性或期刊录用。

## Codex 一键安装

在目标项目目录运行（需要 Node.js/npm）：

```bash
npx skills add shanheyiqiu01-ops/thesis-formatting-skill-oss --skill thesis-formatting-skill --project --agent codex
```

确认安装范围和所选 Skill；该命令会安装至项目的 `.agents/skills/thesis-formatting-skill`，不会覆盖全局版本。运行脚本前按 Skill 内的 `requirements.txt` 安装 Python 依赖，再开启新的 Codex 会话，输入 `$thesis-formatting-skill` 调用。项目级安装、合成示例与7项 Python 单元测试已在独立环境验证；Agent 自动触发尚未做端到端评测。

## 安装与使用

Python 3.10+；结构审计和前后对比不依赖 Word。

```bash
python -m pip install -r requirements.txt
python -B scripts/audit_academic_docx.py paper.docx --json
python -B scripts/audit_academic_docx.py paper.docx --strict
python -B scripts/compare_docx.py paper.docx revised.docx
```

本工具默认为只读，不上传文件。JSON 可能含本机路径和文档片段，分享前请脱敏。`--strict` 针对含公式、三线表和章节式编号的中文学术文档；无公式稿件可加 `--allow-no-math`。以正式模板为准，不强行统一所有期刊。

## 适用的科研流程

- 结构审计：OMML 可编辑公式、残留 LaTeX、普通文本数学变量候选、三线表、SEQ/REF 自动编号、书签。
- 图表正文保护：图题与后续正文分析字体边界、正文交叉引用字号异常提示。
- 文稿变更保护：对比修改前后文本、数学、字段、书签、媒体和嵌入文件摘要，不修改原稿。
- 证据审计工作流：主张对应真实公式、数据、图表或明确限制；结果和结论不得超过验证边界。
- 投稿前验收：保留原始版本，识别实际期刊要求、检查图源和分辨率、渲染逐页验证。

将此仓库按所用 AI 客户端的 Skill 安装规范放入其技能目录，保留 `SKILL.md`、`scripts/`、`references/` 和 `agents/`，例如技能文件夹名用 `thesis-formatting-skill`。调用示例：

> 使用 $thesis-formatting-skill 在不覆盖原稿的前提下检查此论文，按正式模板报告问题，不改科学主张，不恢复未经授权的参考文献。

## 自测

```bash
python -B examples/make_demo.py demo.docx
python -B scripts/audit_academic_docx.py demo.docx --strict
python -B -m unittest discover -s tests -v
```

如本地有 Microsoft Office 的兼容 MathML 转 OMML 样式表，可运行 `python -B scripts/omml_helpers.py --self-test`。本仓库不分发 Microsoft XSL。结构审计无法替代 Word 实际分页、复杂格式继承验证或学术内容、引文真实性验证。代码对比在某些等价重排时会产生提示，并不是完整的文义等价证明。

只提交合成、公开获授权的复现样例，严禁将真实论文、实验数据、院校模板、密钥或个人信息放入 Issue/PR。

## 项目历史与许可

本项目延续 2026 年 7 月形成并迭代的学术 Word 工作流。此前内部迭代未发现正式版本号，详见 [CHANGELOG](CHANGELOG.md)。独立公开版只包含通用功能。采用 [MIT](LICENSE)；第三方依赖各自适用其许可证，不随包分发 Microsoft 样式表或真实机构模板。
