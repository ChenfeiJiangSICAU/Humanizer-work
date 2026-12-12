# 仓库维护指南

本文档说明如何修改 `humanizer-work` 仓库，避免破坏多平台 Skill 加载与包结构校验。

## 目录分工

- `SKILL.md`：唯一核心 Skill 文件，包含可移植 YAML frontmatter、工作流程与 20 条去 AI 味模式，总行数**不得超过 400 行**。
- `references/`：按需加载的详细排版与结构规范：
  - `format-gaokao-bw.md`：唯一书面正式工作文档排版规范（高考极简纯黑白风，覆盖工作汇报与实验报告，含 XeLaTeX 与 Word 双格式要求）。
  - `ppt-copy-and-structure.md`：PPT 类（仅约束去 AI 味文案与页面信息结构，不限定视觉配色）。
- `templates/`：可复用的高考极简纯黑白宏包（`work_report_gaokao.sty`、`lab_report_gaokao.sty`）、示范源码（`sample_*.tex`）与可移植双格式构建质检脚本 `build_docs.py`。
- `examples/`：经确认的双格式基准成品（`work-report-gaokao-bw.{pdf,docx}`、`lab-report-gaokao-bw.{pdf,docx}`）。
- `README.md`：中文使用说明、路由对照、模式总表与版本记录。
- `.claude-plugin/plugin.json` & `.claude-plugin/marketplace.json`：插件清单，保持 `skills` 指向 `["./"]`。
- `agents/openai.yaml`：OpenAI/Codex 兼容元信息。
- `scripts/validate-package.py`：零依赖仓库校验脚本。

## 修改约定

1. **编号连续与表格同步**：`SKILL.md` 中的模式标题使用 `### <n>. ` 从 `1` 连续编号。新增、删除或调整顺序时，必须同步更新 `README.md` 中 `## <N> 条中文工作文档去 AI 味模式` 标题和模式汇总表格。
2. **版本一致**：`SKILL.md` 的 `metadata.version`、`README.md` 首条版本记录（`- **x.y.z**`）、`.claude-plugin/plugin.json` 中的 `version` 三处必须一致；不要在 `SKILL.md` frontmatter 中添加顶层 `version`、`compatibility` 或 `allowed-tools` 字段。
3. **相对链接有效**：`SKILL.md` 内引用的所有 `references/*.md`、`templates/*.sty` 与 `examples/*.{pdf,docx}` 相对路径必须存在且非空；修改模板后须运行 `python templates/build_docs.py` 重新生成基准成品。
4. **保持文案干净**：Skill 自身文档与示例同样遵守去 AI 味原则，保留明确技术标识符、路径、命令与数据。
5. **提交前校验**：每次改动后必须执行：
   ```bash
   python scripts/validate-package.py
   ```
