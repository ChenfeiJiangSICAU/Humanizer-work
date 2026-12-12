# 正式书面工作文档排版规范（高考极简纯黑白风）

本规范是 `humanizer-work` 的**唯一正式书面工作文档排版标准**，覆盖两类书面工作文档：
- **工作汇报等一般正式书面文档**（工作汇报、周报/月报/季报/年终总结、项目复盘、调研报告、立项申请、请示、正式会议纪要）
- **实验报告与评测类文档**（实验报告、算法与系统评测、基准测试、消融实验、离线实验记录）

对应可复用模板与基准成品：
- 宏包与示范源码：[../templates/work_report_gaokao.sty](../templates/work_report_gaokao.sty)、[../templates/lab_report_gaokao.sty](../templates/lab_report_gaokao.sty)、[../templates/build_docs.py](../templates/build_docs.py)
- 基准样例（工作汇报）：[../examples/work-report-gaokao-bw.pdf](../examples/work-report-gaokao-bw.pdf) / [../examples/work-report-gaokao-bw.docx](../examples/work-report-gaokao-bw.docx)
- 基准样例（实验报告）：[../examples/lab-report-gaokao-bw.pdf](../examples/lab-report-gaokao-bw.pdf) / [../examples/lab-report-gaokao-bw.docx](../examples/lab-report-gaokao-bw.docx)

---

## 1. 共通核心视觉规范（高考极简纯黑白 DNA）

### 1.1 绝对纯黑白零装饰原则
- **仅允许纯黑与纯白**：全篇正文、标题、表线、公式、图表及页脚只使用 `#000000` 与 `#FFFFFF`。
- **严禁多余装饰**：不加彩色文字或彩色标记，不使用灰底色块、阴影边框卡片、左右双栏装饰线、页眉横线和页脚横线。
- **图表多系列区分**：多系列折线图或柱状图只用纯黑实线（实心圆点）与纯黑虚线（白底黑框空心方形点）配合数值标注区分，不用颜色编码。

### 1.2 页面、字体与行距参数

| 项目 | 统一规格 | 说明 |
| :--- | :--- | :--- |
| 纸张尺寸 | A4（`210 mm × 297 mm`） | 与标准高考试卷同幅面 |
| 四边距 | 上 `2.2 cm`、下 `2.2 cm`、左 `2.2 cm`、右 `2.2 cm` | 版心宽度 `16.6 cm`（Word 为 `9411 DXA`） |
| 中文字体 | 正文宋体（`SimSun`）；标题与标签黑体（`SimHei`） | 带圈序号映射至中文字体（`U+2460–U+2473`） |
| 西文与数字 | `Times New Roman` | Word 中每个 Run 显式写全 `ascii/hAnsi/eastAsia/cs` |
| 数学公式 | LaTeX `TeX Gyre Termes Math`；Word 原生 OMML（`Cambria Math`） | 居中排版，右对齐括号编号 `(1)`、`(2)` |
| 基准字号与行距 | 五号 `10.5 pt`，行距 `1.36`，段后 `2 pt` | 正文首行缩进 `2` 字符（`2em` / `21 pt`），两端对齐 |
| 标点规范 | 全角中文标点（`punct=quanjiao`） | 禁止半角标点混入中文句末或括号 |
| 页眉与页脚 | 页眉留白；页脚居中 `工作汇报 / 实验报告　第 X 页（共 Y 页）` | 页脚字体 `9 pt` 宋体，Word 使用动态 `PAGE` 与 `NUMPAGES` 域 |

### 1.3 结构层级与官方参考答案式锚点
1. **居中三行抬头**：
   - 第 1 行：三号/15–16 pt 黑体加粗（部门/项目组与文档编号，中间留全角间距）；
   - 第 2 行：二号/20–22 pt 黑体加粗（文档主标题，间距 `5–6 pt`）；
   - 第 3 行：五号 `10.5 pt` 宋体居中元信息行（如 `本汇报共 X 页，汇报人：……，YYYY 年 MM 月 DD 日。`）。
2. **大节标题（`一、`、`二、`、`三、`、`四、`）**：
   - 顶格排布，小四 `12 pt` 黑体加粗；后面可接全角冒号与一句宋体导语（交代本节数据口径或主旨）；
   - 强制防孤行（LaTeX 用 `\needspace{4\baselineskip}\nopagebreak[4]`，Word 设 `keep_with_next = True`）。
3. **子项与方头括号锚点**：
   - 子项：`1.`、`2.`、…… 首行缩进 `2` 字符、序号加粗；
   - 归因、排查与结论拆解沿用高考参考答案锚点样式：使用黑体方头括号 `【现象】`、`【根因】`、`【措施】`、`【最优窗口判定】`、`【长窗口回落原因】`、`【实验局限】`、`【落地建议】`，不加粗冗余正文。

---

## 2. 两类书面工作文档的细分差异

| 维度 | 工作汇报等一般正式文档 | 实验报告与评测类文档 |
| :--- | :--- | :--- |
| 复用宏包 | [../templates/work_report_gaokao.sty](../templates/work_report_gaokao.sty) | [../templates/lab_report_gaokao.sty](../templates/lab_report_gaokao.sty) |
| 开篇引导块 | 顶格黑体 `核心结论：` 接 `2–4` 句纯黑宋体总结 | 顶格黑体 `实验说明：` 配 `1. 2. 3.` 编号列明环境、数据集、核心结论 |
| 表格样式 | **极简纯白全框细实线表**：所有内外框线 `0.5 pt` 纯黑（`sz="4"`），纯白底，表头黑体居中，数值右对齐 | **标准学术纯白三线表**：顶底线 `1.2–1.5 pt`、表头底线 `0.6–0.75 pt`，零竖线零数据行线零灰底；表题居上居中 |
| 重点行强调 | 整行字体加粗，不填底色 | 最优/推荐配置整行字体加粗，不填底色 |
| 数学公式与图表 | 以指标表格和回滚清单为主，一般不需公式块 | 居中带编号公式；PDF 用原生纯黑白 `TikZ` 图，Word 用 `300 DPI` 纯黑白 `matplotlib` 图；图题居下居中 |
| 页脚标注 | `工作汇报　第 X 页（共 Y 页）` | `实验报告　第 X 页（共 Y 页）` |
| 文末落款 | 右对齐两行：部门/团队名称 + 完整中文日期 | 正文收束于落地建议或实验局限即可，无需公文落款 |

---

## 3. 双格式（XeLaTeX & Word）工程落地与质检细则

### 3.1 XeLaTeX PDF 编译规范
- 必须使用 `xelatex -interaction=nonstopmode -halt-on-error` **连续编译两遍**，保证 `lastpage` 引用完整解析。
- `.tex` 源码声明：`\documentclass[zihao=5, a4paper, fontset=windows, punct=quanjiao]{ctexart}`。
- 文本中不得直接写缺字 Unicode 符号（例如不要在 `Times New Roman` 正文中裸写 `→`，数学箭头与符号统一写在 `$\to$`、`$\times$`、`$\le$`、`$-$` 数学模式中）。
- **零告警校验**：扫描 `.log` 确认 `Overfull \hbox`、`Missing character:`、`Undefined` 全部为 `0`；打开 PDF 确认无 `??` 且所有像素满足 `R == G == B`。

### 3.2 Word（`.docx`）落地规范（`python-docx`）
- **字体防回退**：所有文本 Run 与页脚动态域 Run 均显式写入 `w:rFonts`（`ascii="Times New Roman"`, `hAnsi="Times New Roman"`, `eastAsia="SimSun"` 或 `"SimHei"`），颜色设为 `000000`。
- **表格宽度与分页**：`tblLayout` 设为 `fixed`，显式写 `tblGrid` 与每个单元格 `tcW`（DXA 总宽 `9411`），跨页表头设 `w:tblHeader`、每行设 `w:cantSplit`。
- **公式居中与编号对齐**：采用三列无边框隐形表格（左右列各 `1100 DXA`，中间列 `7211 DXA` 放原生 OMML `<m:oMathPara>`，三列均设 `w:vAlign="center"`），确保公式居中且 `(1)`、`(2)` 垂直居中右对齐。
- **ZIP 包整洁**：导出 `.docx` 后移除以 `/` 结尾的目录条目，防止云端协作工具拒收；有本机 Word 时使用 COM 更新 `PAGE`/`NUMPAGES` 域并导出 PDF 核对页数与纯黑白像素。

---

## 4. 交付前快速自检清单

- [ ] **去 AI 味**：全文已过 20 条检查，无虚空对比、大厂黑话、强行三段式、无意义加粗或聊天残留。
- [ ] **纯黑白**：PDF 与 Word（含内嵌图表）100% 仅 `#000000` 与 `#FFFFFF`，无灰底块、无彩色点缀、无页眉页脚线。
- [ ] **内容口径**：工作汇报具备核心结论、对照表、真实问题（`【现象】/【根因】/【措施】`）与定量回滚条件；实验报告具备环境、样本、公式/评价口径、三线表/趋势图及实验局限。
- [ ] **编译核验**：运行 `python templates/build_docs.py`（或对应文档编译流程）0 告警、无溢出行、动态页码完整。
