# 更适合哈理工宝宝体质的 Word 报告 Skill

[下载最新 Release](https://github.com/2258009564/project-to-template-report/releases/latest) · [查看所有版本](https://github.com/2258009564/project-to-template-report/releases) · [保姆级入门教程](https://blog.alisa22580.com/posts/dsh-word-report-tutorial/)

**把模板和材料丢给 AI，说一句话，从写正文、做图表到套格式、查版式一步到位。**

写实验报告、课程设计最折磨人的，从来不只是内容本身——老师的封面不能动，字体字号得严丝合缝，目录要能自动更新，表格图片不能跨页撕裂；好不容易调完一次，下次开新对话又得把姓名、学号和格式要求从头交代一遍。

`project-to-template-report` 把整套流程打包成了可复用的 Skill：

> **读懂模板 → 整理材料 → 撰写正文 → 独立审稿（朴素学生口吻）→ 静检并批量写入 Word → 拼版与逐页视觉验收**

- **实测参考**：一句话发起，一次完成约 **15 页** Word 报告，用时约 **20 分钟**，消耗 Plus 五小时额度约 **8%**（实际耗时与消耗视模板复杂度、模型及本机环境而定）。
- **不止哈理工能用**：任何学校的实验报告、课程设计模板都能直接套用，按模板实际样式自适应。

---

## 怎么用？两分钟上手

> **前提**：使用支持本地文件读写与命令执行的 AI 助手（如 Codex、DeepSeek Harness 等），并在 **Windows + Microsoft Word** 环境下运行内置排版脚本。

### 第一步：安装 Skill（三选一）

**方式一：最省事，直接复制这句话发给你的 AI 助手**

```text
请读取 https://github.com/2258009564/project-to-template-report ，按你支持的方式安装并使用这个 Skill，帮我完成这份报告。
```

**方式二：命令行一行全局安装**（需 Node.js 22.20+，由 [Skills CLI](https://github.com/vercel-labs/skills) 提供）

```sh
npx skills add 2258009564/project-to-template-report -g
```

**方式三：手动导入** — 从 [Release](https://github.com/2258009564/project-to-template-report/releases/latest) 下载 ZIP 解压后导入，或 `git clone` 到本地后让助手读取 `SKILL.md`。

### 第二步：把模板和材料交给它，随口提需求

装好以后，把老师的模板和你的实验代码、数据、截图放进同一个文件夹，直接发一句大白话就行：

> 根据我的 Word 制作 Skill，帮我完成以下报告。

需求可以非常随意——交代清楚材料在哪、文件怎么命名，或者只给一份带格式要求的模板，它都会自己拆解任务并推进：

![简短需求示例：指定命名方式和材料目录，调用本地 Word 技能](docs/images/request-brief.png)

![模板需求示例：提供封面和格式参考，要求调用本地 Word 技能完成任务](docs/images/request-template.png)

---

## 一次生成，报告长这样

以下三份均为**一次性生成的真实成果**（已隐去姓名、学号、班级及教师等隐私信息，保留原始排版）：

### 1. 算法设计与分析实验报告
严格沿用老师给的表格模板，封面、实验说明、算法描述与代码完整落位：

![算法实验报告成果：封面、实验内容及代码，个人信息已遮盖](docs/images/showcase-algorithms.png)

### 2. 软件体系结构与设计模式报告
封面、可更新目录、多级标题与数据表格统一套用原模板样式：

![软件体系结构报告成果：封面、目录、正文和表格，个人信息已遮盖](docs/images/showcase-architecture.png)

### 3. 系统分析与设计课程报告
正文分析、方案对比表与系统架构图一并生成并排版，图文紧扣对应章节：

![系统分析与设计报告成果：正文、对比表和架构图，个人信息已遮盖](docs/images/showcase-course-design.png)

---

## 它能帮你省掉哪些麻烦？

| 以前自己改 Word 的痛点 | 交给这个 Skill 之后 |
| --- | --- |
| **一改内容，老师模板就乱套；封面下划线还参差不齐** | 先读取模板**真实生效的字号、缩进、行距与分节**，在副本上写入；原封不动保住封面、页眉页脚与保护区，不私造模板里没有的加粗小标题；中文封面字段改用**居中无边框封面信息表**（标签分散对齐 + 统一 `0.75pt` 黑色底框线），告别空格硬凑出来的歪斜下划线。 |
| **多个实验合并成一份大报告，反复调分页改到崩溃** | 内置**多实验一键低 Token 流水线**（`run_report_pipeline.ps1` + `build_multi_lab_report.ps1`）：按模板克隆各实验表头与版式，单次隐藏 Word 会话完成写入、原生 PDF 导出与**确定性自动分页清理**（自动拉齐悬空表题、图文拆页与实验末尾不足 140 字的稀疏孤页）。 |
| **模板写了“此处应有流程图/表格”** | 自动识别模板里的图表提示，不用反复叮嘱——按需生成流程图、架构图、UML、统计图与学术三线表，配齐图题表题并写入对应章节。 |
| **代码贴进 Word 又丑又乱** | 先对照真实脚本核对逻辑并脱敏凭据，再放入**无“表x-x”编号的 1×1 Word 表格外框**，按 **VS Code Light+ 配色语法高亮**（覆盖 Python、SQL、C/Java/JS、PowerShell 及 VBScript/QTP 等），并按列宽硬拦超长折行。 |
| **公式和终端运行图难搞** | 数学公式生成原生可编辑 **Word OMML 公式**（自动右对齐编号）；需要命令行运行证据时调用真实终端自动截屏，不拿纯文本糊弄。 |
| **AI 写出来一股“机翻/套话/自证清白味”** | 写入 Word 前先过**独立审稿** + **构建前 0.2 秒自动静检**（`verify_report_qa.py --lint-plan`）：严守**朴素学生亲手实验口吻**，剔除 AI/企业套话、无谓破折号连用、防卫性自我辩解，以及 AI 协助、P 图修图和外部自动化脚本痕迹；严守证据边界，实验总结不少于 2 段写实写透，绝不编造数据。 |
| **满屏黑点 `▪`、空行、编号错乱、跨页断行** | 禁用全角空格 `U+3000` 和无谓的段落黑点标记（`keepLines`/`keepNext`），自动校验图/表按章连续编号及与内嵌图片、数据表一一对应；导出 PDF 后生成逐页 PNG 和 **2×3 缩略图拼版**（`overview_*.png`），重点复核全分辨率封面与标黄异常页，消灭空白页和悬空表题。 |
| **每次换会话都得重报学号姓名** | 授权后将常用信息与你的修改偏好保存在本地，下次直接复用；遇到必填信息缺失会先停下来一次性问清，绝不瞎猜或留空交差。 |

---

## 越用越顺手，但隐私只留本地

你的姓名、学号、班级和写作偏好都存放在 **Skill 目录之外的本机笔记里**，分享或更新 Skill 时不会附带任何个人隐私，本仓库也不包含作者的个人档案。

想让助手长期记住你的习惯，直接告诉它：

> 我授权你把常用个人信息和我对 Word 报告的明确偏好记在本地，后续相关任务直接复用；只针对本次任务的要求不要当成长期习惯。

- **放心可控**：你可以随时修改、撤回授权或要求不记录；本次对话的新要求永远优先于旧习惯。
- **如实说明**：“越用越顺手”是通过后续任务读取本地笔记实现的，不涉及模型训练；但生成报告时，必要的个人字段仍会随对话发给你配置的模型接口，因此本地记录不等于完全离线。

---

## 进阶说明：环境要求、手动部署与开发验证

普通同学看到这里已经可以直接开用了。如果你想了解底层依赖、切换 PowerShell 运行时或参与二次开发，点开下方折叠项即可：

<details>
<summary><strong>📦 运行环境与能力边界</strong></summary>

| 模块 | 依赖与职责 |
| --- | --- |
| **Word 自动化核心** | **Windows + Microsoft Word**；优先使用 PowerShell 7+（`pwsh`），未安装时自动以 Windows PowerShell 5.1 兼容模式运行。通用单报告由 `scripts/word_report.ps1` 读取实际格式并批量写入；多实验课程报告可走 `scripts/run_report_pipeline.ps1` + `scripts/build_multi_lab_report.ps1` 单会话流水线，集成封面信息表对齐、实验表头克隆、确定性自动分页清理与原生 PDF 导出（并生成 `*.qa.json`）。 |
| **结构校验与自动 QA** | Python 辅助脚本：`extract_docx_contract.py` / `compare_docx_contracts.py` 校验 OOXML 结构、分节和模板约束；`scripts/verify_report_qa.py` 负责**构建前规划静检**（拦截禁词/防卫自辩/修图与自动化痕迹、`>84` 列代码行、缺图、浅薄总结与敏感凭据）及**构建后全量 QA**（OOXML 卫生、图/表连续编号与媒体数一致、零泄漏校验，输出 `*.qa_full.json`）。 |
| **低 Token 视觉验收** | 仓库不捆绑外部 `render_docx.py`，最终分页以 Word 导出的原生 PDF 为准；`scripts/verify_report_qa.py` 结合 `python-docx`、`pypdfium2` 与 `pillow`（本机有 `uv` 时由流水线自动按需拉起依赖）可将 PDF 渲染为逐页 `page_*.png` 及紧凑 **2×3 缩略图拼版**（`overview_*.png`），自动标记空白页、稀疏尾页与悬空表题页，便于优先核验封面与异常页。 |
| **命令行实跑截图** | Windows Terminal + PowerShell；`scripts/console_shot.ps1` 等命令执行成功后抓取真实窗口客户区，可选 Python + Pillow（`scripts/trim_console_shot.py`）自动裁边并保留原图。 |
| **图示与项目取证** | 按任务按需加载（含 `scripts/lint_drawio.py` 图示检查），不强行启用无关模块。 |

**适用边界**：
- 通用引擎 `word_report.ps1` 默认从指定锚点段落替换到文末（保留此前封面与分节）；多实验合并课程报告可直接走内置的 `run_report_pipeline.ps1` / `build_multi_lab_report.ps1` 一键流水线；任意局部书签改写或跨模板格式迁移仍需配合受限 COM/OOXML 适配。
- 模板只决定格式，不替代真实数据；缺少必要实验结果或源码时会明确指出，不会凭空编造。
- 仅支持纯网页聊天的界面无法操作本地文件和 Word，需使用具备本地工具权限的 AI 宿主。

</details>

<details>
<summary><strong>⚙️ 手动克隆、多实验流水线与 PowerShell 运行时切换</strong></summary>

```sh
git clone https://github.com/2258009564/project-to-template-report.git
```

导入 AI 工具时请保持 `SKILL.md`、`references/` 和 `scripts/` 的相对目录结构不变。

`word_report.ps1`、`build_multi_lab_report.ps1`、`run_report_pipeline.ps1` 与 `test_word_report.ps1` 均支持 `-Runtime Auto`（优先 PowerShell 7，缺省回退 5.1）、`-Runtime PowerShell7`（缺失直接报错，不静默降级）和 `-Runtime WindowsPowerShell`：

```powershell
# 显式使用 PowerShell 7 提取模板格式
pwsh -NoProfile -File scripts/word_report.ps1 -Runtime PowerShell7 -Mode inspect -Source template.docx -Out profile.json

# 显式使用系统自带 Windows PowerShell 5.1
powershell -NoProfile -File scripts/word_report.ps1 -Runtime WindowsPowerShell -Mode inspect -Source template.docx -Out profile.json

# 多实验报告一键低 Token 流水线（静检 -> Word COM 构建与自动分页 + PDF -> 契约/OOXML QA + 2×3 拼版）
pwsh -NoProfile -ExecutionPolicy Bypass -File scripts/run_report_pipeline.ps1 -Source template.doc -Plan report_plan.json -Out result.docx -TemplateContract template_contract.json

# 单独运行构建前规划静检 / 构建后 QA 与拼版渲染
python scripts/verify_report_qa.py --lint-plan report_plan.json
python scripts/verify_report_qa.py --docx result.docx --pdf result.pdf --template-contract template_contract.json --render-dir pages --qa-out qa_full.json
```

PowerShell 脚本保留 UTF-8 BOM 以兼容 5.1 解析中文，生成的 JSON 统一为无 BOM UTF-8。详情见 [运行时与编码说明](references/vbs-word-automation.md#runtime-selection-and-encoding)。

</details>

<details>
<summary><strong>🗂️ 本地记忆路径约定与自动化测试</strong></summary>

- **本地记忆目录**：默认位于 `$CODEX_HOME/memories/extensions/ad_hoc/notes/`（未设置变量时为 `~/.codex/memories/extensions/ad_hoc/notes/`），个人档案标记为 `word-report-profile-v1`，反馈记录标记为 `word-report-learning-v1`。二次分发前请务必确认未混入个人笔记或真实报告。
- **仓库自检与回归测试**（在仓库根目录执行）：

```powershell
python scripts/check_package.py
./scripts/test_word_runtime.ps1 -WorkDir "$env:TEMP/word-report-runtime-test"
./scripts/test_word_report.ps1 -WorkDir "$env:TEMP/word-report-synthetic-test"
```

依次校验包文件与隐私规则、PowerShell 7/5.1 进程切换，以及 Word COM 格式提取、缓存复用、目录生成、VS Code Light+ 语法高亮代码框、原生 OMML 公式、学术三线表、特殊空格拦截与原文件防篡改。

</details>

---

## 继续阅读与开源协议

- 完整规则入口：[SKILL.md](SKILL.md) · 文案审稿：[content-review.md](references/content-review.md) · 自动化与规划 Schema：[vbs-word-automation.md](references/vbs-word-automation.md) · 本地记忆：[local-learning.md](references/local-learning.md) · 版式核验：[verification-and-delivery.md](references/verification-and-delivery.md)
- 兄弟 Skill：如果你还需要把课程资料或知识点整理成中文教学讲义与期末复习 PDF，可以看看 [teaching-handout](https://github.com/2258009564/teaching-handout)。
- 本项目基于 [MIT License](LICENSE) 开源。欢迎带着真实模板、使用反馈或可复现的问题提 Issue / PR（提交前请先脱敏个人信息）。
