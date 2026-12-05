<div align="center">

<img src="assets/logo.svg" alt="OfficeCLI Academic Word" width="720">

# OfficeCLI Academic Word

**`wordrev` 命令行工具与 agent 技能，可复现地完成学术 DOCX 修订与学位论文排版：保留源稿、保护动态引用域，并如实记录检查了什么。**

[![Synthetic tests and packaging](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/lzhs1995/officecli-word-revision/actions/workflows/tests.yml)
[![License MIT](https://img.shields.io/badge/license-MIT-39744b)](LICENSE)
![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-356484)
![Native steps: macOS + Word](https://img.shields.io/badge/native_steps-macOS_%2B_Word-555)

[English](README.md) · 简体中文 · [繁體中文](README.zh-TW.md)

[观看演示](#demo) · [开始使用](#start) · [限制](#boundaries) · [自检](#check)

<img src="assets/hero.svg" alt="示意图：有 Word 时，wordrev 依次运行 init、audit（默认经 Word 渲染）、layout、build、verify；没有 Word 时，make_thesis_fixture.py 生成 synthetic-thesis.docx 与 contract.json，thesis_integrity.py 写出 check.json，检查器遇到失败的反例夹具以退出码 2 结束" width="960">

<sub>文档处理流程示意图，不含真实文稿。</sub>

</div>

`officecli-word-revision` 提供 `wordrev` 命令和 agent 可读的技能。保留源稿不变，另建候选稿，保护动态引用域，并如实报告检查了什么。目前是**开发预览版 `0.1.0.dev5`**，不是无需配置、适用于任意两份 DOCX 的通用比较服务。

<a id="demo"></a>

## 演示

<a href="https://www.youtube.com/watch?v=jhrOrnbdLlM"><img src="https://i.ytimg.com/vi/jhrOrnbdLlM/maxresdefault.jpg" alt="30 秒看懂 DOCX 结构检查" width="400"></a> <a href="https://www.youtube.com/watch?v=Y5JtJIIkwZU"><img src="https://i.ytimg.com/vi/Y5JtJIIkwZU/maxresdefault.jpg" alt="合成论文结构检查" width="400"></a>
<br><sub>30 秒看懂 DOCX 结构检查（0:30）· 合成论文结构检查（3:19）· 英文 / 繁体中文字幕 · 合成 DOCX</sub>

用合成学术 DOCX 演示只读结构检查、四个反例和 Word 只读画面；视频没有执行原生修订、原生排版或 Zotero 引用刷新。两支视频都是无声剪辑版，带繁中和英文硬字幕。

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

## 相关项目

- [thesis-refiner](https://github.com/lzhs1995/thesis-refiner)：以证据追溯精炼论文，用 NotebookLM 审阅冻结的 PDF，并在本地核验。
- [clauder-rstudio-workbench](https://github.com/lzhs1995/clauder-rstudio-workbench)：在 RStudio 中运行 R 和 compareGroups，是 [RStudio 衔接](docs/rstudio-integration.md)所述统计结果的来源。
- [Yang PPT Framework](https://github.com/lzhs1995/yang-ppt-framework)：学术框架图与原生 PowerPoint 方框连线排版的 agent 技能。
- [Academic LLM Wiki](https://github.com/lzhs1995/academic-llm-wiki)：多个 agent 共用的 Obsidian 研究知识库，附引用与链接校验器。
- [RUC-thesisdown](https://github.com/lzhs1995/RUC-thesisdown)：规划中的人大 bookdown 论文模板，尚无模板源码。

[MIT 许可](LICENSE) · © 2026 lzhs1995
