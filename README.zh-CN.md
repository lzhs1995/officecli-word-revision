<div align="center">

<img src="assets/logo.svg" alt="OfficeCLI Academic Word" width="720">

# OfficeCLI Academic Word

**`wordrev` 命令行工具与 agent 技能，可复现地完成学术 DOCX 修订与学位论文排版：保留源稿、保护动态引用域，并如实记录检查了什么。**

[![Synthetic tests and packaging](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml)
[![License MIT](https://img.shields.io/badge/license-MIT-39744b)](LICENSE)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-356484)
![Native steps: macOS + Word](https://img.shields.io/badge/native_steps-macOS_%2B_Word-555)

[English](README.md) · 简体中文 · [繁體中文](README.zh-TW.md)

[观看演示](#demo) · [开始使用](#start) · [限制](#boundaries) · [更新日志](#更新日志) · [引用](#引用) · [Star 历史](#star-历史) · [自检](#check)

<img src="assets/hero.svg" alt="示意图：有 Word 时，wordrev 依次运行 init、audit（默认经 Word 渲染）、layout、build、verify；没有 Word 时，make_thesis_fixture.py 生成 synthetic-thesis.docx 与 contract.json，thesis_integrity.py 写出 check.json，检查器遇到失败的反例夹具以退出码 2 结束" width="960">

<sub>文档处理流程示意图，不含真实文稿。</sub>

</div>

`officecli-word-revision` 提供 `wordrev` 命令和 agent 可读的技能。保留源稿不变，另建候选稿，保护动态引用域，并如实报告检查了什么。目前是**开发预览版 `0.1.0.dev5`**，不是无需配置、适用于任意两份 DOCX 的通用比较服务。

<a id="demo"></a>

## 演示

<a href="https://www.youtube.com/watch?v=jhrOrnbdLlM"><img src="https://i.ytimg.com/vi/jhrOrnbdLlM/maxresdefault.jpg" alt="30 秒看懂 DOCX 结构检查" width="400"></a> <a href="https://www.youtube.com/watch?v=Y5JtJIIkwZU"><img src="https://i.ytimg.com/vi/Y5JtJIIkwZU/maxresdefault.jpg" alt="合成论文结构检查" width="400"></a>
<br><sub>30 秒看懂 DOCX 结构检查（0:30）· 合成论文结构检查（3:19）· 英文 / 繁体中文字幕 · 合成 DOCX</sub>

用合成学术 DOCX 演示只读结构检查、四个反例和 Word 只读画面；视频没有执行原生修订、原生排版或 Zotero 引用刷新。两支视频都是无声剪辑版，带繁中和英文硬字幕。

## 功能

![macOS 多窗口全景：Terminal 离线五案例结构检查、Microsoft Word 多节版式与活动 OOXML 域代码视图，以及 Preview 原生导出 PDF 逐页核验](assets/features.png)

*图 1. macOS Retina（`@2x`，纯合成 DOCX 夹具）多窗口全景：Terminal 离线五案例结构检查、Microsoft Word 多节版式与活动 OOXML 域代码视图，以及 Preview 原生导出 PDF 逐页核验。*

### 1. 离线验证结构正确的合成文档

无需启动 Word，把生成的 DOCX 与配套契约交给 `thesis_integrity.py`。正例输出 `status=PASS`（`rc=0`）、零错误，并统计 `TOC`、`REF`、`SEQ`、`PAGE`、`ZOTERO_ITEM` 与 `ZOTERO_BIBL` 域数量。

### 2. 拦截断链引用与裁切图片

反例夹具稳定返回退出码 `2`，便于脚本在交付前熔断：`missing-reference` 同时报告 `REFERENCE_TARGET_MISSING_OR_EMPTY` 与未被引用的题注 `figure11`；`clipped-image` 在固定行距裁切内联图片时报告 `IMAGE_EXACT_LINE_HEIGHT`。

### 3. 核查多节论文版式与连续页码

覆盖罗马数字 `I–V` 前置页（中英文摘要、主目录、图目录、表目录）、Word 标题导航窗格，以及正文至附录连续阿拉伯页码；当附录页码意外重编为 `1` 时，触发 `PAGE_NUMBER_RESTART`（`rc=2`，复现命令见下方“首检”）。

### 4. 保护 Word 与 Zotero 活动域代码

保留动态 `TOC` 目录域、双向绑定的 `REF` 交叉引用、`ADDIN ZOTERO_ITEM CSL_CITATION` 引文载荷、按章重编的 `SEQ` 图表题注以及结构化 `3×2` 表格，避免把活动域压平为死文本。

### 5. 原生 Word 导出 PDF 与每页重编脚注核验

经 Microsoft Word 导出渲染版 PDF 供版面 QA，结合缩略图轨核对分页流向，以及每页重新从 `1` 编号的页底脚注（第 1、2 页均独立显示脚注 `1`）。

### 6. 校验 `ADDIN ZOTERO_BIBL` 参考文献顺序与段落

核对参考文献活动域边界、条目段落数及语种排序规则（如英文条目在前、中文条目在后），对错序或合段问题返回 `BIBLIOGRAPHY_VISIBLE_ORDER_OR_CONTENT` 与 `BIBLIOGRAPHY_ENTRY_PARAGRAPHS`（`rc=2`）。

## 架构

![离线 DOCX 检查、作业流水线、外部 Word 与 Zotero、PDF 页面渲染，以及已保存的域快照](assets/architecture.png)

*图 2. 实线表示调用，虚线表示文件读取或返回结果。*

- **检查合成文档。** `make_thesis_fixture.py` 生成 DOCX 和配套契约；`thesis_integrity.py` 读取两者，把结构检查结果写入 `check.json`。此路径无需 Word。
- **准备并执行原生作业。** `wordrev init` 写出作业文件供审阅。执行已审阅的作业时，流水线调用适配器，并通过 OfficeCLI 操作文档。`audit` 默认通过 Word 渲染源文件。需要刷新活动引文域的作业会调用 Word 插件和 Zotero，随后核对已保存的文档。
- **核验输出。** Word 导出 PDF，流水线调用 Poppler 的 `pdftoppm` 生成页图供目检。另可用 `word_field_snapshot.py` 比较已保存副本中的域快照及传入的页数。[原生执行与限制](#boundaries)

## 为什么用

| 没有它 | 有了 `wordrev` |
| --- | --- |
| 直接在原稿上修订，没有另外留下改动记录。 | 源稿保持不变。`manuscript_revision` 另建候选稿，生成原生修订、接受稿、拒绝核验稿和 QA。 |
| 分节、页码、题注和参考文献只能靠肉眼检查。 | `thesis_integrity.py` 按与文档绑定的契约只读检查这些项目，检查失败时退出码为 `2`。 |
| 工具说完成了，你却不知道实际检查了什么。 | 结构检查、原生排版、Zotero 刷新、视觉审阅和学术有效性分开报告。 |

## 功能范围

| 工作流程 | 支持范围 | 必需输入 |
|---|---|---|
| `manuscript_revision` | 原生修订、接受稿／拒绝稿、版面与 QA | 以原稿为格式母版、已接受的内容和项目适配器；私人适配器不在本仓库 |
| `thesis_format` | 单章、章节批处理或已合并论文的样式、分节、页码、题注与参考文献格式 | 带版本的学校规范配置及明确的样式／分节映射；不自动合并章节 |
| 结构完整性检查 | 只读核对绑定的内容块、分节、域、脚注、题注与参考文献 | DOCX 及与之匹配的检查契约 |

各阶段的指纹和缓存支持恢复。冻结的统计产物通过清单读取；本项目不运行模型，也不调用 NotebookLM。结构检查、原生排版、Zotero 刷新、视觉审阅和学术有效性需分别验收。

<a id="start"></a>

## 开始使用

**交给 agent**

> 请读我的 officecli-word-revision 工作副本里的 AGENTS.md 和 docs/agent-quickstart.md，先用合成文档跑一遍不需要 Word 的首检，再告诉我：在任何原生 Word 步骤之前，我的论文作业需要准备哪些配置。

从 [AGENTS.md](AGENTS.md) 和 [快速开始](docs/agent-quickstart.md) 读起；场景规则在 [技能入口](skills/officecli-word-revision/SKILL.md)。`audit` 可能触发原生操作：它会检查工具，默认通过 Word 渲染。

**安装 CLI**（Python 3.10 及以上，CI 测试 3.11；POSIX shell；以下命令不会启动 Word）

```sh
git clone https://github.com/lzhs1995/officecli-word-revision.git && cd officecli-word-revision
python3 -m venv .venv && .venv/bin/python -m pip install .
.venv/bin/wordrev --version
.venv/bin/wordrev --help
```

`wordrev --version` 输出 `wordrev 0.1.0.dev5`。[pyproject.toml](pyproject.toml) 声明了 `wordrev` 入口。以上命令安装当前的 `main`，也就是 CI 测试的源码。若要改用固定的开发运行时，请在安装前执行 `git checkout --detach 47f9d43be54f9320c14d32a39d4f0ce073bb4320`；该提交不含 #11 的原生收尾改动（见[原生执行与限制](#boundaries)）。正式作业应固定到已审阅的提交或版本；已有安装和执行中的作业沿用原版本，明确交接后才切换。

原生生产另需单独安装 Microsoft Word、OfficeCLI 和 Poppler（`pdfinfo`、`pdftoppm`、`pdftotext`、`pdfimages`）。插入或刷新引用还需要 Zotero 桌面端及其 Word 插件。本包不会静默安装应用、授予权限或配置文献库。

## 首检：不需要 Word

在仓库根目录执行，使用尚不存在的输出目录：

```sh
.venv/bin/python skills/officecli-word-revision/scripts/make_thesis_fixture.py   --out-dir ./example-run
.venv/bin/python skills/officecli-word-revision/scripts/thesis_integrity.py   --docx ./example-run/synthetic-thesis.docx   --contract ./example-run/contract.json   --output ./example-run/check.json
```

生成器写出合成文件；检查器读取 DOCX 并写出 JSON 报告，不改动文档。通过只说明契约声明的结构范围。真实文档必须使用与其绑定的契约，不能套用合成契约。

反例有 `missing-reference`、`appendix-restart`、`bibliography-order` 和 `clipped-image`，用 `--case` 选择，例如 `--case appendix-restart --out-dir ./bad-restart`。生成器会核实预期结果；对反例单独运行检查器，退出码为 `2`。详见[整稿契约](skills/officecli-word-revision/references/thesis-integrity.md)。

## 处理真实文档

先读[场景规则](skills/officecli-word-revision/SKILL.md)并查看 `wordrev init --help`，明确设置源稿、适配器／规范配置、输出和映射。`manuscript-revision` 初始化需要已接受的内容来源和项目适配器；论文排版初始化需要指定范围。内置的人大配置是根据用户提供的规范快照建立的示例 profile，不保证符合学校当前要求。其他学校要自建合适的 profile，逐条核对规范来源，不自动套用人大默认值。

作业配置已审阅、原生环境就绪后：

```sh
.venv/bin/wordrev audit --job /absolute/path/job.json --resume
.venv/bin/wordrev layout --job /absolute/path/job.json --resume
.venv/bin/wordrev build --job /absolute/path/job.json --resume
.venv/bin/wordrev verify --job /absolute/path/job.json   --run-dir /absolute/path/run --resume
```

**`audit` 不是纯离线命令。** 它检查工具链，默认通过 Word 渲染源稿；`layout` 也会先调用审计。运行这两条命令前先协调原生资源，审阅审计结果后再进行写入。保持 `notebooklm` 关闭、`statistics.allow_execution` 为 false。输出与源稿及已有终稿分开。

<a id="boundaries"></a>

## 原生执行与限制

- **同一个 Word／Zotero 集成实例只能有一个原生写入者。** 共用实例的 agent 必须使用同一套协调机制和系统锁；换输出目录或换工具名都不构成并行写入的授权。对已冻结文件的独立读取和 QA 可以并行。
- 超时或关闭结果不明时保留恢复证据，先读回原操作；不要只为得到干净状态就清除 pending、结束别人的程序或重跑作业。
- 原生路径已在 **macOS + Microsoft Word** 上实测，验收范围以各次实际作业为准。有界的 Windows Word-only PDF worker 另外完成过一次合成的原生导出／关闭／退出周期和独立的 PDF QA。**Windows 完整生产流程、双 worker 性能和 Windows Zotero 插件路径尚未验收**。Linux 适合静态和合成检查，不提供原生 Word 渲染。
- 动态 Zotero 引用和参考文献域必须走 Word 插件路径。OfficeCLI、文献库 API 和截图都不能代替原生的域插入或刷新；宏返回也不代表刷新已完成；Refresh 也不能从无到有创建参考文献。
- 已知某条原生 AutoFit 路径遇到过 Word 错误 `-10006`；这次文档更新不代表它已修复。请核对你所用版本和环境的原生证据。
- CI 在 Ubuntu 和 macOS 上运行合成测试与打包检查，另在 Windows 上运行一项已准备导出文件的身份测试；不运行需要授权的 Word／Zotero，也不认证研究结论。人大配置不是校方背书。

PDF 服务把原生收尾和离线 QA 分开。`--native-only` 保留冻结的 PDF 并报告 `NATIVE_CLOSED_AWAITING_QA`，不声称完整验收，也不代表外部资源已释放。已登记的 worker 别名共用现有的原生锁和 pending 标记。Windows 通过 `Window.Hwnd` 绑定所属文档，请求正常 Quit，并在 PowerShell 宿主结束后另做一次只读的退出观察。详见 [macOS 原生阶段](skills/officecli-word-revision/references/mac-word-pdf.md) 和 [Windows worker 证据](skills/officecli-word-revision/references/windows-word-pdf.md)。这些功能随 [#11](https://github.com/lzhs1995/officecli-word-revision/pull/11) 加入；固定开发运行时 `47f9d43` 不包含它们。

## 版本范围

以下依 GitHub 仓库记录于 **2026-12-05**：

| 渠道 | 标识 | 含义 |
|---|---|---|
| `main` | `0.1.0.dev5`／`a627a71`（2026-11-30） | 安装命令使用、CI 测试的源码；在固定运行时之后合并了 #10–#14，包括 #11 的原生收尾改动；尚未发布 |
| 固定开发运行时 | `0.1.0.dev5`／`47f9d43be54f9320c14d32a39d4f0ce073bb4320` | 上文可选的固定版本；属开发预览，不承诺稳定生产 |
| 最新 release | [`v0.1.0.dev5`](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev5)／`9ef3f11`（2026-10-24） | 比上面两行都旧，虽然包版本相同 |

包版本和 Git 提交标识的是不同东西；不要以为同一包版本的旧 tag 指向这个提交。

## 三个项目的分工

| 项目 | 职责 | 边界 |
|---|---|---|
| [Multi-Agent Collaboration（MAC）](https://github.com/lzhs1995/multi-agent-collaboration) | 协作、交接、归属与恢复协议 | 不会让共用的 Word 实例变得可以安全并行写入 |
| [thesis-refiner](https://github.com/lzhs1995/thesis-refiner) | 论文审阅、证据评估与作者决定 | 科学验收与文档 QA 分开 |
| **OfficeCLI Academic Word** | DOCX 生产、域、格式及原生 Word／PDF 核验 | 读取已批准的内容和结果，不估计模型、不运行 NotebookLM |

这是互补的职责，不是自动安装依赖，也不授予权限。统计工具在上游；详见 [RStudio 衔接](docs/rstudio-integration.md)。

## 给 agent 使用

从 [AGENTS.md](AGENTS.md) 和 [快速开始](docs/agent-quickstart.md) 读起。Claude 和 Gemini 的入口文件指向同一份规则。各客户端对文件名发现、技能安装和导入方式的支持不同，**这些文件的存在不能证明会自动加载或所有客户端都支持**。客户端没有自动发现时，明确让 agent 先读这些文件再动手。

CLI 和技能应来自同一提交。只按客户端文档规定的方式注册或复制 `skills/officecli-word-revision`，先检查已有目标；不会自动重配 MCP，也不会自动迁移执行中的作业。

## 文档与开发

- [期刊修订](skills/officecli-word-revision/references/manuscript-revision.md)、[学位论文排版](skills/officecli-word-revision/references/thesis-format.md)
- [全文统稿指南](skills/officecli-word-revision/references/full-thesis-formatting.md)、[规则来源](skills/officecli-word-revision/references/ruc-rule-sources.json)、[电子附录](skills/officecli-word-revision/references/electronic-appendices.md)
- [原生收尾](skills/officecli-word-revision/references/native-closeout-evidence.md)、[渲染与交付证据](skills/officecli-word-revision/references/rendering-and-handoff-evidence.md)
- [维护说明](docs/MAINTENANCE-NOTES.md)、[变更记录](CHANGELOG.md)、[发布检查表](docs/release.md)；带日期的报告保留其历史范围。维护说明完整保留了此前的简体中文指南，包括已知限制清单和 RStudio 一节。

<a id="check"></a>

## 自检

```sh
.venv/bin/python -m unittest discover   -s skills/officecli-word-revision/scripts -p 'test_*.py' -v
.venv/bin/python -m pip wheel . --no-deps --wheel-dir dist
```

这是 `Synthetic tests and packaging` workflow 的最后两步，在 Ubuntu 和 macOS 上用 Python 3.11 运行。在此之前，CI 会安装包、运行 `wordrev --version`，并对有效样例和四个反例运行检查器，预期退出码分别为 `0` 和 `2`。`a627a71` 的 CI 运行中，Ubuntu 任务的单元测试结尾如下：

```text
Ran 228 tests in 25.474s

OK (skipped=1)
```

安全问题的报告方式见 [SECURITY.md](SECURITY.md)。公开内容只限通用代码、规则和合成样例。真实论文、数据集、私人适配器、凭据和执行日志不进入公开变更。代码采用 MIT 许可；外部软件和字体遵循各自许可。本项目不是 Microsoft、OfficeCLI、Zotero 或中国人民大学的官方产品。

## 更新日志

| 版本 | 改动 | 发布日期 |
| --- | --- | --- |
| [0.1.0.dev5](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev5) | 源绑定稿件角色会比较完整运行属性和限定属性，并采用保守的参考文献与格式检查。 | 2026-10-24 |
| [0.1.0.dev4](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev4)（预发布） | 支持源绑定的摘要、关键词和参考文献格式，并加入角色侧车校验。 | 2026-10-24 |
| [0.1.0.dev3](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0.dev3)（预发布） | 保留 RUC 配置和原生 Word 格式，同时整合 Word 校验与有限跨工具指引。 | 2026-09-27 |
| [0.1.0-dev.1](https://github.com/lzhs1995/officecli-word-revision/releases/tag/v0.1.0-dev.1)（预发布） | 首个公开 OfficeCLI Academic Word 开发预览，包含合成测试与打包。 | 2026-09-10 |

完整记录见 [CHANGELOG.md](CHANGELOG.md) 与 [Releases](https://github.com/lzhs1995/officecli-word-revision/releases)。

## 相关项目

![图 3. 修订流程调用 OfficeCLI 处理文档，其他仓库分别承担不同的研究任务。](assets/related-projects.png)

以下 GitHub 数据核查于台北时间 2026-12-08 21:34。各仓库默认分支均为 `main`。GitHub 将本项目及表中的仓库均标为非 fork。

### 外部依赖

| 仓库 | 分工与源码 | 星标 | SPDX | 最近提交（UTC） |
| --- | --- | ---: | --- | --- |
| [iOfficeAI/OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) | 文档操作。上游 Word 处理器可在 DOCX 中添加元素；本仓流程调用其可执行程序并核验结果文件。 [源码](https://github.com/iOfficeAI/OfficeCLI/blob/95b66e3392a33ec6150cbb2a18b2efaa99cabf76/src/officecli/Handlers/Word/WordHandler.Add.cs#L18-L21) | 33,843 | Apache-2.0 | [2026-12-08 08:24:06](https://github.com/iOfficeAI/OfficeCLI/commit/95b66e3392a33ec6150cbb2a18b2efaa99cabf76) |

此次文档更新未复制 OfficeCLI 的代码。 [本仓调用位置](https://github.com/lzhs1995/officecli-word-revision/blob/f088992eb269832fccaae68dbb24725b792fbb43/skills/officecli-word-revision/scripts/word_revision_pipeline.py#L274-L279)

### 相关研究仓库

| 仓库 | 分工与源码 | 星标 | SPDX | 最近提交（UTC） |
| --- | --- | ---: | --- | --- |
| [thesis-refiner](https://github.com/lzhs1995/thesis-refiner) | 评阅稿件，盘点 DOCX 并追溯论断的证据。 [源码](https://github.com/lzhs1995/thesis-refiner/blob/05f33acfdb57a33f9c8a3b50ce755863c404270e/scripts/workflow.py#L56-L63) | 0 | MIT | [2026-12-05 21:26:00](https://github.com/lzhs1995/thesis-refiner/commit/05f33acfdb57a33f9c8a3b50ce755863c404270e) |
| [clauder-rstudio-workbench](https://github.com/lzhs1995/clauder-rstudio-workbench) | 在具名 RStudio 会话中做统计分析。[RStudio 集成指南](docs/rstudio-integration.md)说明如何把分析结果用于文档。 [源码](https://github.com/lzhs1995/clauder-rstudio-workbench/blob/8a2d0fa52af780abd1bfaf31c369987571ec84fa/skills/clauder-rstudio-workbench/clauder_workbench/mcp_client.py#L219-L227) | 0 | MIT | [2026-12-08 13:16:36](https://github.com/lzhs1995/clauder-rstudio-workbench/commit/8a2d0fa52af780abd1bfaf31c369987571ec84fa) |
| [yang-ppt-framework](https://github.com/lzhs1995/yang-ppt-framework) | 制作可编辑的 PowerPoint 研究框架图。 [源码](https://github.com/lzhs1995/yang-ppt-framework/blob/846a6066fd2a16fb9430bddd2380185bdfe72bbf/SKILL.md#L21-L25) | 0 | MIT | [2026-12-05 21:26:24](https://github.com/lzhs1995/yang-ppt-framework/commit/846a6066fd2a16fb9430bddd2380185bdfe72bbf) |
| [academic-llm-wiki](https://github.com/lzhs1995/academic-llm-wiki) | 维护研究笔记，核查引文与链接。 [源码](https://github.com/lzhs1995/academic-llm-wiki/blob/9cd70c99f152b0c6147514bccfe22908988cc458/tools/wiki-lint.py#L138-L143) | 0 | MIT | [2026-12-05 21:26:45](https://github.com/lzhs1995/academic-llm-wiki/commit/9cd70c99f152b0c6147514bccfe22908988cc458) |
| [RUC-thesisdown](https://github.com/lzhs1995/RUC-thesisdown) | 规划中的 bookdown 模板，目前只发布了状态页。 [状态](https://github.com/lzhs1995/RUC-thesisdown/blob/57a5044b67afbd7beacd10046369e50d559bc7dc/README.md#L5-L11) | 0 | 未标明 | [2026-12-05 20:51:11](https://github.com/lzhs1995/RUC-thesisdown/commit/57a5044b67afbd7beacd10046369e50d559bc7dc) |
| [multi-agent-collaboration](https://github.com/lzhs1995/multi-agent-collaboration) | 协调多个 agent 的任务分工与交接。 [源码](https://github.com/lzhs1995/multi-agent-collaboration/blob/992b4482785d07379706237338619053c01349d7/scripts/collaboration_profile.py#L40-L48) | 0 | MIT | [2026-12-08 12:59:46](https://github.com/lzhs1995/multi-agent-collaboration/commit/992b4482785d07379706237338619053c01349d7) |

## 引用

如果 OfficeCLI Academic Word 对已发表的研究有帮助，请引用：

```text
Lu, R. (2026). OfficeCLI Academic Word (Version 0.1.0.dev5) [Computer software]. https://github.com/lzhs1995/officecli-word-revision
```

```bibtex
@software{Lu_OfficeCLI_Academic_Word_2026,
author = {Lu, Ruipeng},
license = {MIT},
month = oct,
title = {{OfficeCLI Academic Word}},
url = {https://github.com/lzhs1995/officecli-word-revision},
version = {0.1.0.dev5},
year = {2026}
}
```

GitHub 仓库侧栏的「Cite this repository」按钮会根据 [CITATION.cff](CITATION.cff) 给出相同的 APA 与 BibTeX 条目。

## Star 历史

[![Star History Chart](https://api.star-history.com/svg?repos=lzhs1995/officecli-word-revision&type=Date)](https://star-history.com/#lzhs1995/officecli-word-revision&Date)

[MIT 许可](LICENSE) · © 2026 lzhs1995
